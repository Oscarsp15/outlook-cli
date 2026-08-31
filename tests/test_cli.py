"""La CLI, con el adaptador de Outlook sustituido por el de mentira.

`monkeypatch` sobre `_servicio` es todo lo que hace falta para probar los
comandos de punta a punta sin Outlook. Que eso baste es la prueba de que la
costura del `protocolo` está bien puesta.
"""
from __future__ import annotations

import json

import pytest
from typer.testing import CliRunner

from buzon import cli
from buzon.servicio import Servicio

runner = CliRunner()


@pytest.fixture(autouse=True)
def sin_outlook(monkeypatch, buzon, tmp_path):
    monkeypatch.setattr(
        cli, "_servicio", lambda: Servicio(buzon, recordatorio=tmp_path / "r.json")
    )


class TestComandos:
    def test_cuentas(self) -> None:
        r = runner.invoke(cli.app, ["cuentas"])
        assert r.exit_code == 0
        assert "pruebas@ejemplo.pe" in r.output

    def test_listar(self) -> None:
        r = runner.invoke(cli.app, ["listar"])
        assert r.exit_code == 0
        # Se comprueba el principio del asunto, no el final: la tabla lo recorta
        # al ancho de la terminal, y el ancho no es cosa de este test.
        assert "Solicitud de pase" in r.output

    def test_listar_en_json_es_json_valido(self) -> None:
        r = runner.invoke(cli.app, ["listar", "--json"])
        assert r.exit_code == 0
        datos = json.loads(r.output)
        assert len(datos) == 3
        assert datos[0]["asunto"].startswith("Solicitud de pase")

    def test_buscar_acota(self) -> None:
        r = runner.invoke(cli.app, ["buscar", "pase", "--en", "asunto", "--json"])
        assert r.exit_code == 0
        assert len(json.loads(r.output)) == 1

    def test_no_leidos(self) -> None:
        r = runner.invoke(cli.app, ["listar", "--no-leidos", "--json"])
        assert r.exit_code == 0
        datos = json.loads(r.output)
        assert len(datos) == 1 and datos[0]["leido"] is False

    def test_ver_por_identificador_corto(self) -> None:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        corto = listado[0]["id"][-8:]
        r = runner.invoke(cli.app, ["ver", corto])
        assert r.exit_code == 0
        assert "Solicitud de pase" in r.output

    def test_limite(self) -> None:
        r = runner.invoke(cli.app, ["listar", "-n", "2", "--json"])
        assert len(json.loads(r.output)) == 2

    def test_exportar_saca_una_linea_por_correo(self) -> None:
        r = runner.invoke(cli.app, ["exportar"])
        assert r.exit_code == 0
        lineas = [x for x in r.stdout.strip().splitlines() if x.startswith("{")]
        assert len(lineas) == 3
        for linea in lineas:
            json.loads(linea)  # cada una es JSON por sí sola


class TestErrores:
    def test_un_identificador_que_no_existe_sale_con_1(self) -> None:
        r = runner.invoke(cli.app, ["ver", "zzzzzzzz"])
        assert r.exit_code == 1
        assert "Error" in r.output

    def test_y_muestra_la_sugerencia(self) -> None:
        r = runner.invoke(cli.app, ["ver", "zzzzzzzz"])
        assert "última búsqueda" in r.output

    def test_un_limite_invalido_sale_con_1(self) -> None:
        r = runner.invoke(cli.app, ["listar", "-n", "0"])
        assert r.exit_code == 1

    def test_una_fecha_ilegible_se_explica(self) -> None:
        r = runner.invoke(cli.app, ["listar", "--desde", "el martes pasado"])
        assert r.exit_code != 0
        assert "No entiendo" in r.output


class TestFechas:
    @pytest.mark.parametrize(
        "texto", ["2026-08-01", "01/08/2026", "2026-08-01 09:30", "7d", "2s", "3m"]
    )
    def test_formatos_admitidos(self, texto: str) -> None:
        assert cli._fecha(texto, "--desde") is not None

    def test_vacio_es_none(self) -> None:
        assert cli._fecha(None, "--desde") is None

    def test_la_antiguedad_es_hacia_atras(self) -> None:
        from datetime import datetime

        assert cli._fecha("7d", "--desde") < datetime.now()


class TestAyuda:
    def test_sin_argumentos_muestra_la_ayuda(self) -> None:
        assert "buscar" in runner.invoke(cli.app, []).output

    def test_cada_comando_tiene_ayuda(self) -> None:
        for comando in ("cuentas", "carpetas", "listar", "buscar", "ver",
                        "adjuntos", "exportar"):
            r = runner.invoke(cli.app, [comando, "--help"])
            assert r.exit_code == 0, f"{comando} --help falla"
