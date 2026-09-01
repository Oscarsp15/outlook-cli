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
def sin_outlook(monkeypatch, buzon, redactor, tmp_path):
    # `con_redaccion` se acepta y se ignora: aquí el redactor de mentira está
    # siempre puesto, y lo que se prueba es el comando, no qué módulo se importa.
    monkeypatch.setattr(
        cli,
        "_servicio",
        lambda con_redaccion=False: Servicio(
            buzon, recordatorio=tmp_path / "r.json", redactor=redactor
        ),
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
                        "adjuntos", "exportar", "redactar", "responder"):
            r = runner.invoke(cli.app, [comando, "--help"])
            assert r.exit_code == 0, f"{comando} --help falla"


class TestMarkdown:
    def test_a_la_salida_estandar(self) -> None:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        r = runner.invoke(cli.app, ["md", listado[0]["id"][-8:]])
        assert r.exit_code == 0
        assert r.output.startswith("---\n")
        assert "# Solicitud de pase" in r.output

    def test_a_un_archivo(self, tmp_path) -> None:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        destino = tmp_path / "pase.md"
        r = runner.invoke(cli.app, ["md", listado[0]["id"][-8:], "-o", str(destino)])
        assert r.exit_code == 0
        assert destino.read_text(encoding="utf-8").startswith("---\n")

    def test_a_una_carpeta_le_pone_nombre_solo(self, tmp_path) -> None:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        r = runner.invoke(cli.app, ["md", listado[0]["id"][-8:], "-o", str(tmp_path)])
        assert r.exit_code == 0
        escritos = list(tmp_path.glob("*.md"))
        assert len(escritos) == 1
        # La fecha delante: es lo que hace que se ordenen solos.
        assert escritos[0].name.startswith("2026-08-")

    def test_con_adjuntos_sin_carpeta_es_un_error_claro(self) -> None:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        r = runner.invoke(cli.app, ["md", listado[0]["id"][-8:], "--con-adjuntos"])
        assert r.exit_code != 0
        assert "guardar-en" in r.output

    def test_con_adjuntos_los_guarda_al_lado(self, tmp_path) -> None:
        # El tercer correo del fixture es el que trae un adjunto.
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        con_adjunto = next(c for c in listado if c["tiene_adjuntos"])
        r = runner.invoke(
            cli.app,
            ["md", con_adjunto["id"][-8:], "-o", str(tmp_path), "--con-adjuntos"],
        )
        assert r.exit_code == 0
        carpetas = [d for d in tmp_path.iterdir() if d.is_dir()]
        assert len(carpetas) == 1
        assert (carpetas[0] / "Actividades_AGOSTO_2026.xlsx").exists()
        # Y el .md tiene que enlazarlo con el nombre que quedó en disco.
        texto = next(tmp_path.glob("*.md")).read_text(encoding="utf-8")
        assert "Actividades_AGOSTO_2026.xlsx](<" in texto

    def test_un_identificador_que_no_existe_sale_con_1(self) -> None:
        r = runner.invoke(cli.app, ["md", "zzzzzzzz"])
        assert r.exit_code == 1


class TestRedactar:
    """El comando que escribe. Lo que se comprueba es que nada se manda."""

    def test_deja_un_borrador_y_lo_dice(self, redactor) -> None:
        r = runner.invoke(
            cli.app,
            ["redactar", "-p", "ana@contoso.com.pe", "-s", "Pase S.31287", "-b", "Listo."],
        )
        assert r.exit_code == 0
        assert "borrador guardado" in r.output
        assert len(redactor.borradores) == 1
        assert redactor.borradores[0].asunto == "Pase S.31287"

    def test_la_confirmacion_lleva_un_identificador_que_sirve(self, redactor) -> None:
        # El corto que sale tiene que valer en el comando siguiente.
        r = runner.invoke(
            cli.app, ["redactar", "-p", "ana@contoso.com.pe", "-b", "Listo."]
        )
        corto = redactor.borradores[0].id_corto
        assert corto in r.output
        assert runner.invoke(cli.app, ["ver", corto]).exit_code == 0

    def test_los_destinatarios_se_repiten_o_se_separan_por_comas(self, redactor) -> None:
        runner.invoke(
            cli.app,
            ["redactar", "-p", "ana@contoso.com.pe,luis@contoso.com.pe", "-p", "eva@contoso.com.pe",
             "-b", "hola"],
        )
        assert redactor.borradores[0].destinatarios == (
            "ana@contoso.com.pe", "luis@contoso.com.pe", "eva@contoso.com.pe",
        )

    def test_copia_y_copia_oculta(self, redactor) -> None:
        runner.invoke(
            cli.app,
            ["redactar", "-p", "a@contoso.com.pe", "--cc", "b@contoso.com.pe", "--bcc", "c@contoso.com.pe",
             "-b", "hola"],
        )
        borrador = redactor.borradores[0]
        assert borrador.copia == ("b@contoso.com.pe",) and borrador.copia_oculta == ("c@contoso.com.pe",)

    def test_el_cuerpo_puede_venir_de_un_archivo(self, redactor, tmp_path) -> None:
        nota = tmp_path / "nota.txt"
        nota.write_text("Lo del pase quedó hecho.\n", encoding="utf-8")
        r = runner.invoke(
            cli.app, ["redactar", "-p", "a@contoso.com.pe", "-F", str(nota)]
        )
        assert r.exit_code == 0
        cuerpo = redactor.cuerpos[redactor.borradores[0].id]
        assert "Lo del pase quedó hecho." in cuerpo

    def test_o_de_una_tuberia(self, redactor) -> None:
        r = runner.invoke(
            cli.app, ["redactar", "-p", "a@contoso.com.pe"], input="lo de la tubería\n"
        )
        assert r.exit_code == 0
        assert "lo de la tubería" in redactor.cuerpos[redactor.borradores[0].id]

    def test_sin_cuerpo_por_ninguna_via_es_un_error_claro(self) -> None:
        r = runner.invoke(cli.app, ["redactar", "-p", "a@contoso.com.pe"])
        assert r.exit_code == 2
        assert "cuerpo" in r.output

    def test_el_cuerpo_y_el_archivo_a_la_vez_no(self, tmp_path) -> None:
        nota = tmp_path / "n.txt"
        nota.write_text("x", encoding="utf-8")
        r = runner.invoke(
            cli.app, ["redactar", "-p", "a@contoso.com.pe", "-b", "x", "-F", str(nota)]
        )
        assert r.exit_code == 2

    def test_un_archivo_que_no_existe_se_explica(self) -> None:
        r = runner.invoke(
            cli.app, ["redactar", "-p", "a@contoso.com.pe", "-F", "no-existe.txt"]
        )
        assert r.exit_code != 0

    def test_sin_destinatarios_sale_con_1(self) -> None:
        r = runner.invoke(cli.app, ["redactar", "-b", "hola"])
        assert r.exit_code == 1
        assert "a quién" in r.output

    def test_un_adjunto_que_no_existe_sale_con_1(self) -> None:
        r = runner.invoke(
            cli.app,
            ["redactar", "-p", "a@contoso.com.pe", "-b", "hola", "-a", "fantasma.pdf"],
        )
        assert r.exit_code == 1
        assert "No existe" in r.output

    def test_los_adjuntos_se_pueden_repetir(self, redactor, tmp_path) -> None:
        uno, dos = tmp_path / "a.pdf", tmp_path / "b.xlsx"
        uno.write_bytes(b"x")
        dos.write_bytes(b"y")
        runner.invoke(
            cli.app,
            ["redactar", "-p", "a@contoso.com.pe", "-b", "hola",
             "-a", str(uno), "-a", str(dos)],
        )
        assert redactor.borradores[0].adjuntos == ("a.pdf", "b.xlsx")

    def test_en_json(self) -> None:
        r = runner.invoke(
            cli.app, ["redactar", "-p", "a@contoso.com.pe", "-b", "hola", "--json"]
        )
        assert r.exit_code == 0
        datos = json.loads(r.output)
        assert datos["destinatarios"] == ["a@contoso.com.pe"]
        assert datos["carpeta"] == "Borradores"


class TestResponder:
    def _un_correo(self) -> str:
        listado = json.loads(runner.invoke(cli.app, ["listar", "--json"]).output)
        return listado[0]["id"][-8:]

    def test_responde_por_identificador_corto(self, redactor) -> None:
        r = runner.invoke(cli.app, ["responder", self._un_correo(), "-b", "Conforme."])
        assert r.exit_code == 0
        assert "borrador guardado" in r.output
        assert redactor.borradores[0].responde_a

    def test_el_texto_queda_encima_de_la_cita(self, redactor) -> None:
        runner.invoke(cli.app, ["responder", self._un_correo(), "-b", "Conforme."])
        cuerpo = redactor.cuerpos[redactor.borradores[0].id]
        assert cuerpo.startswith("Conforme.")
        assert "Mensaje original" in cuerpo

    def test_a_todos(self, redactor) -> None:
        runner.invoke(cli.app, ["responder", self._un_correo(), "-t", "-b", "ok"])
        assert len(redactor.borradores[0].destinatarios) > 1

    def test_reenviar_necesita_para(self) -> None:
        r = runner.invoke(cli.app, ["responder", self._un_correo(), "-r", "-b", "ok"])
        assert r.exit_code == 2
        assert "--para" in r.output

    def test_reenviar_con_para(self, redactor) -> None:
        r = runner.invoke(
            cli.app,
            ["responder", self._un_correo(), "-r", "-p", "nuevo@contoso.com.pe", "-b", "ok"],
        )
        assert r.exit_code == 0
        assert redactor.borradores[0].destinatarios == ("nuevo@contoso.com.pe",)

    def test_reenviar_y_a_todos_juntos_no(self) -> None:
        r = runner.invoke(
            cli.app,
            ["responder", self._un_correo(), "-r", "-t", "-p", "a@contoso.com.pe", "-b", "ok"],
        )
        assert r.exit_code == 2

    def test_a_un_correo_que_no_existe_sale_con_1(self) -> None:
        r = runner.invoke(cli.app, ["responder", "zzzzzzzz", "-b", "ok"])
        assert r.exit_code == 1
        assert "Error" in r.output

    def test_en_json(self) -> None:
        r = runner.invoke(
            cli.app, ["responder", self._un_correo(), "-b", "ok", "--json"]
        )
        assert r.exit_code == 0
        assert json.loads(r.output)["carpeta"] == "Borradores"


class TestNadaSeManda:
    """La CLI no ofrece ninguna forma de enviar, y eso también se comprueba."""

    def test_no_hay_ningun_comando_que_envie(self) -> None:
        salida = runner.invoke(cli.app, ["--help"]).output.lower()
        for verbo in ("enviar", "mandar", "borrar", "eliminar"):
            assert verbo not in salida

    def test_redactar_y_responder_lo_dicen_en_su_ayuda(self) -> None:
        for comando in ("redactar", "responder"):
            ayuda = runner.invoke(cli.app, [comando, "--help"]).output
            assert "manda" in ayuda.lower(), f"{comando} no avisa de que no envía"
