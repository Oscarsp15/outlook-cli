"""Los tests del filtro DASL, que es la parte con riesgo real.

El grupo importante es `TestInyeccion`: comprueba que un término con comillas no
puede alterar la consulta que se le manda a Outlook.
"""
from __future__ import annotations

from datetime import datetime

import pytest

from buzon.consulta import (
    Campo,
    Consulta,
    coincide,
    construir_filtro,
    necesita_cuerpo,
)
from buzon.errores import ConsultaInvalida


class TestValidacion:
    def test_el_limite_tiene_que_ser_positivo(self) -> None:
        with pytest.raises(ConsultaInvalida, match="1 o más"):
            Consulta(limite=0)

    def test_el_texto_no_puede_estar_vacio(self) -> None:
        with pytest.raises(ConsultaInvalida, match="vacío"):
            Consulta(texto="   ")

    def test_el_texto_tiene_tope(self) -> None:
        with pytest.raises(ConsultaInvalida, match="200"):
            Consulta(texto="x" * 201)

    def test_el_rango_no_puede_ir_al_reves(self) -> None:
        with pytest.raises(ConsultaInvalida, match="al revés"):
            Consulta(desde=datetime(2026, 8, 20), hasta=datetime(2026, 8, 1))

    def test_una_consulta_vacia_es_valida(self) -> None:
        assert Consulta().limite == 25


class TestFiltro:
    def test_sin_criterios_no_hay_filtro(self) -> None:
        assert construir_filtro(Consulta()) is None

    def test_el_texto_va_contra_las_propiedades_del_campo(self) -> None:
        filtro = construir_filtro(Consulta(texto="pase", campo=Campo.ASUNTO))
        assert filtro is not None
        assert filtro.startswith("@SQL=")
        assert "urn:schemas:httpmail:subject" in filtro
        assert "'%pase%'" in filtro
        assert "textdescription" not in filtro

    def test_buscar_en_todo_mira_las_cuatro_propiedades(self) -> None:
        filtro = construir_filtro(Consulta(texto="pase", campo=Campo.TODO))
        assert filtro is not None
        for prop in ("subject", "fromemail", "fromname", "textdescription"):
            assert prop in filtro

    def test_las_fechas_usan_un_formato_independiente_del_idioma(self) -> None:
        filtro = construir_filtro(
            Consulta(desde=datetime(2026, 8, 1, 9, 30), hasta=datetime(2026, 8, 31))
        )
        assert filtro is not None
        assert "'2026-08-01 09:30'" in filtro
        assert "'2026-08-31 00:00'" in filtro
        assert ">=" in filtro and "<=" in filtro

    def test_no_leidos(self) -> None:
        filtro = construir_filtro(Consulta(solo_no_leidos=True))
        assert filtro is not None
        assert '"urn:schemas:httpmail:read" = 0' in filtro

    def test_los_criterios_se_juntan_con_and(self) -> None:
        filtro = construir_filtro(
            Consulta(texto="pase", desde=datetime(2026, 8, 1), solo_no_leidos=True)
        )
        assert filtro is not None
        assert filtro.count(" AND ") >= 2


class TestInyeccion:
    """Un término con comillas no puede cambiar la consulta que se envía.

    DASL delimita los textos con comilla simple y no ofrece forma de escaparla,
    así que la defensa es no dejar que llegue ninguna.
    """

    @pytest.mark.parametrize(
        "malicioso",
        [
            "' OR '1'='1",
            "x' AND \"urn:schemas:httpmail:read\" = 1 AND '",
            "no'importa",
            "50%",
            "guion_bajo",
            "corchete[abc]",
        ],
    )
    def test_ninguna_comilla_llega_al_filtro(self, malicioso: str) -> None:
        filtro = construir_filtro(Consulta(texto=malicioso, campo=Campo.ASUNTO))
        if filtro is None:
            return  # se filtra entero en Python, que también es seguro
        # Las únicas comillas que puede haber son las que delimitan los literales
        # que construimos: siempre en pares alrededor de un %...%
        import re

        literales = re.findall(r"'[^']*'", filtro)
        for literal in literales:
            assert literal.startswith("'%") and literal.endswith("%'")
        # y no queda ninguna comilla suelta fuera de esos literales
        assert filtro.count("'") == len(literales) * 2

    def test_un_termino_de_solo_comillas_no_rompe(self) -> None:
        # No se puede filtrar en el almacén: se devuelve None y se filtra después.
        assert construir_filtro(Consulta(texto="'''", campo=Campo.ASUNTO)) is None

    def test_pero_el_resultado_sigue_siendo_exacto(self) -> None:
        # El filtro del almacén es amplio; la exactitud la pone `coincide`.
        consulta = Consulta(texto="O'Brien", campo=Campo.ASUNTO)
        assert coincide(consulta, "Reunión con O'Brien", "", "", None)
        assert not coincide(consulta, "Reunión con OBrien", "", "", None)


class TestCoincide:
    def test_sin_texto_todo_coincide(self) -> None:
        assert coincide(Consulta(), "lo que sea", "", "", None)

    def test_no_distingue_mayusculas(self) -> None:
        consulta = Consulta(texto="PASE", campo=Campo.ASUNTO)
        assert coincide(consulta, "solicitud de pase", "", "", None)

    def test_el_campo_acota_donde_mira(self) -> None:
        consulta = Consulta(texto="diego", campo=Campo.ASUNTO)
        assert not coincide(consulta, "Sin nada", "diego@contoso.com.pe", "Diego", None)

    def test_remitente_mira_direccion_y_nombre(self) -> None:
        consulta = Consulta(texto="diego", campo=Campo.REMITENTE)
        assert coincide(consulta, "", "diego.herrera@contoso.com.pe", "", None)
        assert coincide(consulta, "", "otro@contoso.com.pe", "Diego Herrera", None)

    def test_un_cuerpo_ausente_no_revienta(self) -> None:
        consulta = Consulta(texto="algo", campo=Campo.CUERPO)
        assert not coincide(consulta, "", "", "", None)


class TestNecesitaCuerpo:
    @pytest.mark.parametrize(
        "campo,esperado",
        [
            (Campo.CUERPO, True),
            (Campo.TODO, True),
            (Campo.ASUNTO, False),
            (Campo.REMITENTE, False),
        ],
    )
    def test_solo_cuando_hace_falta(self, campo: Campo, esperado: bool) -> None:
        assert necesita_cuerpo(Consulta(texto="x", campo=campo)) is esperado

    def test_sin_texto_nunca_hace_falta(self) -> None:
        assert necesita_cuerpo(Consulta(campo=Campo.TODO)) is False
