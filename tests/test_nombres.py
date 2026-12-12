"""El ajuste de nombres al límite de ruta de Windows.

Este archivo nació de un fallo real: exportar un correo con adjuntos a una
carpeta honda falló con

    com_error: ... 'No se pueden guardar los datos adjuntos. La ruta de acceso
    no existe.'

La carpeta sí existía. Lo que pasaba es que la ruta completa medía 263
caracteres y Windows corta en 260 — y la interfaz COM de Outlook usa la API
antigua, que no admite rutas largas ni con la opción del registro activada.

El saneado de nombres en sí está en `test_seguridad.py`; aquí solo el largo.
"""
from __future__ import annotations

from pathlib import Path

import pytest

from buzon.errores import RutaDemasiadoLarga
from buzon.nombres import LIMITE_RUTA, ajustar_a_la_ruta


class TestAjusteAlLimite:
    def test_un_nombre_que_cabe_no_se_toca(self) -> None:
        destino = Path(r"C:\correos")
        assert ajustar_a_la_ruta(destino, "informe.pdf") == "informe.pdf"

    def test_se_recorta_hasta_que_cabe(self) -> None:
        destino = Path("C:/" + "x" * 180)
        ajustado = ajustar_a_la_ruta(destino, "y" * 200 + ".pdf")
        assert len(str(destino)) + 1 + len(ajustado) <= LIMITE_RUTA

    def test_se_conserva_la_extension(self) -> None:
        # Es lo que decide con qué programa se abre: recortarla sería peor que
        # recortar el nombre.
        destino = Path("C:/" + "x" * 200)
        assert ajustar_a_la_ruta(destino, "y" * 100 + ".xlsx").endswith(".xlsx")

    def test_sin_extension_tambien_funciona(self) -> None:
        destino = Path("C:/" + "x" * 200)
        ajustado = ajustar_a_la_ruta(destino, "z" * 100)
        assert len(str(destino)) + 1 + len(ajustado) <= LIMITE_RUTA

    def test_no_deja_el_nombre_terminando_en_espacio_ni_punto(self) -> None:
        # Windows no admite archivos que acaben en espacio o punto: el recorte
        # podría dejar uno justo en el corte.
        destino = Path("C:/" + "x" * 200)
        ajustado = ajustar_a_la_ruta(destino, "hola mundo " + "y" * 100 + ".pdf")
        assert not ajustado.replace(".pdf", "").endswith((" ", "."))

    def test_si_ni_recortando_cabe_lo_dice_claro(self) -> None:
        # El problema entonces no es el nombre, es la carpeta de destino.
        destino = Path("C:/" + "x" * (LIMITE_RUTA - 5))
        with pytest.raises(RutaDemasiadoLarga, match="demasiado honda"):
            ajustar_a_la_ruta(destino, "informe.pdf")

    def test_y_sugiere_qué_hacer(self) -> None:
        destino = Path("C:/" + "x" * (LIMITE_RUTA - 5))
        with pytest.raises(RutaDemasiadoLarga) as excepcion:
            ajustar_a_la_ruta(destino, "informe.pdf")
        assert excepcion.value.sugerencia
        assert "raíz" in excepcion.value.sugerencia


class TestElCasoQueFallo:
    """El caso exacto que reventó, para que no vuelva."""

    def test_el_correo_de_distribucion_de_bases(self) -> None:
        from datetime import datetime

        from buzon.markdown import nombre_de_carpeta_de_adjuntos
        from buzon.modelos import Correo

        asunto = (
            "RE: CIERRE DE INVENTARIO: AGO '26 | CARGA SEMANAL "
            "SHAREPOINT (SP) | CORTE:  AGO '26    REV: JUL '26 | Act. Semanal 30.Ago"
        )
        correo = Correo(
            "A" * 44, asunto, "a@b.pe", "A", (), datetime(2026, 8, 30),
            True, "Bandeja de entrada", False,
        )
        base = Path(
            r"C:\Users\usuario\AppData\Local\Temp\claude"
            r"\C--Users-usuario-Desktop-proyecto-de-ejemplo"
            r"\d3964f66-2375-429a-88d7-a5cf977a1dcc\scratchpad\notas"
        )
        destino = base / nombre_de_carpeta_de_adjuntos(correo)
        nombre = ajustar_a_la_ruta(destino, "Outlook-j3e5tx3i.png")
        assert len(str(destino / nombre)) <= LIMITE_RUTA


class TestTextoLibreComoNombre:
    """Un asunto no es una ruta, y tratarlo como tal cuesta media frase.

    Nació de un fallo real: el correo con asunto

        T.4521 - NUEVO ESQUEMA DE FORMATO (R08) — Reporte 106 Ventas: precio/cantidad vacíos

    se exportó a un archivo llamado ``cantidad vací.md``. La barra de "precio/cantidad"
    se leyó como separador de ruta y se tiró todo lo de delante.
    """

    def test_la_barra_no_se_come_lo_de_delante(self) -> None:
        from buzon.nombres import texto_a_nombre

        salida = texto_a_nombre("Ventas: precio/cantidad vacíos.md", "respaldo")
        assert "Ventas" in salida
        assert "precio" in salida
        assert "/" not in salida

    def test_la_barra_invertida_tampoco(self) -> None:
        from buzon.nombres import texto_a_nombre

        salida = texto_a_nombre(r"informe C:\ruta\rara.md", "respaldo")
        assert "informe" in salida
        assert "\\" not in salida

    def test_sigue_siendo_un_nombre_valido(self) -> None:
        from buzon.nombres import texto_a_nombre

        salida = texto_a_nombre('a/b<c>d|e"f?g*h.md', "respaldo")
        assert not set(salida) & set(r'<>:"/\|?*')

    def test_para_adjuntos_se_sigue_cortando(self) -> None:
        # `nombre_seguro` conserva su comportamiento: ahí la ruta SÍ puede ser
        # un intento de escribir fuera de la carpeta.
        from buzon.nombres import nombre_seguro

        assert nombre_seguro(r"..\..\Windows\evil.dll", "x") == "evil.dll"

    def test_el_asunto_completo_llega_al_nombre(self) -> None:
        from datetime import datetime

        from buzon.markdown import nombre_de_archivo
        from buzon.modelos import Correo

        asunto = ("T.4521 - NUEVO ESQUEMA DE FORMATO (R08) — "
                  "Reporte 106 Ventas: precio/cantidad vacíos")
        correo = Correo("A" * 44, asunto, "a@b.pe", "A", (), datetime(2026, 8, 23),
                        True, "Elementos enviados", False)
        nombre = nombre_de_archivo(correo)
        assert nombre.startswith("2026-08-23 T.4521")
        assert "FORMATO" in nombre
