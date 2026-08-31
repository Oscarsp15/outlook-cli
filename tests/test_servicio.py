"""Los casos de uso, contra el buzón de mentira."""
from __future__ import annotations

from datetime import datetime

import pytest

from buzon.consulta import Campo, Consulta
from buzon.errores import CorreoNoEncontrado
from buzon.modelos import Correo
from buzon.servicio import Servicio


class TestBuscar:
    def test_devuelve_del_mas_nuevo_al_mas_viejo(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta())
        fechas = [c.recibido for c in correos]
        assert fechas == sorted(fechas, reverse=True)

    def test_respeta_el_limite(self, servicio: Servicio) -> None:
        assert len(servicio.buscar(Consulta(limite=2))) == 2

    def test_filtra_por_texto(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta(texto="pase", campo=Campo.ASUNTO))
        assert len(correos) == 1
        assert "S.31287" in correos[0].asunto

    def test_filtra_por_no_leidos(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta(solo_no_leidos=True))
        assert len(correos) == 1
        assert not correos[0].leido

    def test_filtra_por_fecha(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta(desde=datetime(2026, 8, 15)))
        assert len(correos) == 2

    def test_busca_en_el_cuerpo(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta(texto="2800", campo=Campo.CUERPO))
        assert len(correos) == 1
        assert "base 102" in correos[0].asunto

    def test_sin_resultados_devuelve_lista_vacia(self, servicio: Servicio) -> None:
        assert servicio.buscar(Consulta(texto="no existe nada así")) == []


class TestIdentificadoresCortos:
    def test_se_puede_abrir_por_el_corto_tras_buscar(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta())
        corto = correos[0].id_corto
        assert servicio.obtener(corto).id == correos[0].id

    def test_tambien_por_un_prefijo_del_corto(self, servicio: Servicio) -> None:
        correos = servicio.buscar(Consulta())
        corto = correos[0].id_corto
        assert servicio.obtener(corto[:5]).id == correos[0].id

    def test_un_corto_desconocido_da_un_error_util(self, servicio: Servicio) -> None:
        servicio.buscar(Consulta())
        with pytest.raises(CorreoNoEncontrado, match="última búsqueda"):
            servicio.obtener("zzzz")

    def test_un_prefijo_ambiguo_lo_dice(self, tmp_path) -> None:
        # Dos correos cuyos identificadores cortos empiezan igual.
        from buzon.adaptadores.memoria import BuzonEnMemoria

        # El identificador corto son los ULTIMOS 8 caracteres, que es donde
        # los EntryID de verdad se diferencian: comparten el prefijo del almacén.
        base = "D" * 36
        gemelos = [
            Correo(base + "ab010001", "uno", "a@contoso.com.pe", "A", (), datetime(2026, 8, 1),
                   True, "Bandeja de entrada", False),
            Correo(base + "ab020002", "dos", "b@contoso.com.pe", "B", (), datetime(2026, 8, 2),
                   True, "Bandeja de entrada", False),
        ]
        servicio = Servicio(BuzonEnMemoria(gemelos), recordatorio=tmp_path / "r.json")
        servicio.buscar(Consulta())
        with pytest.raises(CorreoNoEncontrado, match="coincide con 2"):
            servicio.obtener("ab")

    def test_el_identificador_largo_no_necesita_recordatorio(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        # Sin haber buscado antes: el largo tiene que funcionar igual.
        assert servicio.obtener(correos[0].id).id == correos[0].id

    def test_si_no_se_puede_escribir_el_recordatorio_la_busqueda_sigue(
        self, buzon, tmp_path
    ) -> None:
        # Una ruta imposible de crear: la búsqueda no debe fallar por eso.
        imposible = tmp_path / "archivo.txt" / "no" / "puede" / "ser.json"
        imposible.parent.parent.parent.write_text("soy un archivo", encoding="utf-8")
        servicio = Servicio(buzon, recordatorio=imposible)
        assert len(servicio.buscar(Consulta())) == 3


class TestAdjuntos:
    def test_los_guarda_en_el_destino(self, servicio: Servicio, tmp_path) -> None:
        correos = servicio.buscar(Consulta(texto="Actividades", campo=Campo.ASUNTO))
        destino = tmp_path / "salida"
        guardados = servicio.guardar_adjuntos(correos[0].id_corto, destino)
        assert len(guardados) == 1
        assert guardados[0].name == "Actividades_AGOSTO_2026.xlsx"
        assert guardados[0].exists()

    def test_sin_adjuntos_devuelve_lista_vacia(
        self, servicio: Servicio, correos: list[Correo], tmp_path
    ) -> None:
        assert servicio.guardar_adjuntos(correos[0].id, tmp_path) == []


class TestFlujo:
    def test_no_acumula_en_memoria(self, servicio: Servicio) -> None:
        flujo = servicio.flujo(Consulta())
        assert not isinstance(flujo, list)
        assert len(list(flujo)) == 3
