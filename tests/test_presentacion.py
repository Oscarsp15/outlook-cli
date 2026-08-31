"""Que pintar la salida no reviente con lo que traen los correos de verdad.

Estos tests nacieron de un fallo real: la primera vez que el programa se ejecutó
contra un buzón de verdad se cayó con `UnicodeEncodeError` al escribir el ``●``
que marca los correos sin leer, porque la consola de Windows viene en cp1252.

Un correo lo escribe cualquiera, en cualquier idioma, con emoji en el asunto. La
capa de presentación tiene que aguantar todo eso sin perder el resultado.
"""
from __future__ import annotations

from dataclasses import replace
from datetime import datetime
from typing import ClassVar

import pytest

from buzon import presentacion as vista
from buzon.modelos import Adjunto, Correo


def hacer(asunto: str = "asunto", nombre: str = "Quien Sea",
          leido: bool = False) -> Correo:
    return Correo(
        id="E" * 40 + "0001",
        asunto=asunto,
        remitente="quien@ejemplo.pe",
        remitente_nombre=nombre,
        destinatarios=("yo@ejemplo.pe",),
        recibido=datetime(2026, 8, 20, 9, 0),
        leido=leido,
        carpeta="Bandeja de entrada",
        tiene_adjuntos=False,
    )


# Lo que de verdad llega en un buzón: emoji de campañas, símbolos de moneda,
# caracteres de otros alfabetos y los guiones tipográficos de Word.
RAROS = [
    "Tu viaje 🚗 ha terminado",
    "Промо — скидка 50%",
    "日本語の件名",
    "Presupuesto: 1 500 € — «urgente»",
    "Reunión ✓ confirmada",
    "● marcador de sin leer en el asunto",
]


class TestCaracteresRaros:
    @pytest.mark.parametrize("asunto", RAROS)
    def test_la_tabla_no_revienta(self, asunto: str, capsys) -> None:
        vista.tabla_de_correos([hacer(asunto=asunto)])
        assert capsys.readouterr().out  # algo salió

    @pytest.mark.parametrize("asunto", RAROS)
    def test_el_detalle_no_revienta(self, asunto: str, capsys) -> None:
        vista.detalle_del_correo(hacer(asunto=asunto))
        assert capsys.readouterr().out

    def test_un_remitente_raro_tampoco(self, capsys) -> None:
        vista.tabla_de_correos([hacer(nombre="Ángel Muñoz 🏢")])
        assert capsys.readouterr().out


class TestMarcadoDeRich:
    """Un asunto con corchetes no debe interpretarse como formato de `rich`.

    `rich` lee ``[bold]`` como una orden de estilo. Un asunto como
    ``[URGENTE] revisar`` reventaría, o peor, se comería el texto.
    """

    CON_CORCHETES: ClassVar[list[str]] = [
        "[URGENTE] revisar el pase",
        "[bold]esto no es formato[/bold]",
        "[/]",  # este tumbaba el detalle: cierra una etiqueta que nadie abrió
        "Reporte [2026] y [borrador]",
        "[red]alarma[/red]",
    ]

    @pytest.mark.parametrize("asunto", CON_CORCHETES)
    def test_en_la_tabla(self, asunto: str, capsys) -> None:
        vista.tabla_de_correos([hacer(asunto=asunto)])
        assert capsys.readouterr().out

    @pytest.mark.parametrize("asunto", CON_CORCHETES)
    def test_en_el_detalle(self, asunto: str, capsys) -> None:
        # Regresión: `detalle_del_correo` metía el asunto dentro de una cadena
        # de marcado, así que "[/]" reventaba con MarkupError.
        vista.detalle_del_correo(hacer(asunto=asunto))
        assert capsys.readouterr().out

    def test_el_texto_no_se_pierde_como_formato(self, capsys) -> None:
        vista.detalle_del_correo(hacer(asunto="[bold]visible[/bold]"))
        salida = capsys.readouterr().out
        # Si `rich` lo hubiera interpretado, "bold" habría desaparecido del texto.
        assert "bold" in salida and "visible" in salida

    def test_un_cuerpo_con_corchetes_tampoco(self, capsys) -> None:
        # `replace` y no `__dict__`: los modelos son frozen y con slots.
        correo = replace(hacer(asunto="normal"), cuerpo="El total es [50%] [/] listo")
        vista.detalle_del_correo(correo)
        assert "50%" in capsys.readouterr().out

    def test_un_remitente_con_corchetes_tampoco(self, capsys) -> None:
        vista.detalle_del_correo(hacer(nombre="Soporte [TI]"))
        assert "TI" in capsys.readouterr().out


class TestJson:
    def test_es_json_valido_aunque_el_asunto_sea_raro(self, capsys) -> None:
        import json

        vista.como_json([hacer(asunto="Tu viaje 🚗 — 1 500 €")])
        datos = json.loads(capsys.readouterr().out)
        assert datos[0]["asunto"] == "Tu viaje 🚗 — 1 500 €"

    def test_las_fechas_salen_en_iso(self, capsys) -> None:
        import json

        vista.como_json(hacer())
        assert json.loads(capsys.readouterr().out)["recibido"] == "2026-08-20T09:00:00"

    def test_jsonl_una_linea_por_correo(self, capsys) -> None:
        import json

        total = vista.como_jsonl([hacer(asunto="uno"), hacer(asunto="dos")])
        lineas = capsys.readouterr().out.strip().splitlines()
        assert total == 2 and len(lineas) == 2
        assert [json.loads(x)["asunto"] for x in lineas] == ["uno", "dos"]


class TestListasVacias:
    def test_sin_correos_lo_dice_y_no_falla(self, capsys) -> None:
        vista.tabla_de_correos([])
        assert "Ningún correo" in capsys.readouterr().out


class TestFormatoDeFecha:
    def test_sin_fecha_pone_una_raya(self) -> None:
        assert vista._cuando(None) == "—"

    def test_hoy_se_dice_hoy(self) -> None:
        ahora = datetime.now().replace(hour=9, minute=30)
        assert vista._cuando(ahora).startswith("hoy")

    def test_otro_anio_lleva_el_anio(self) -> None:
        assert "2019" in vista._cuando(datetime(2019, 3, 4, 10, 0))


class TestAcortar:
    def test_no_toca_lo_que_cabe(self) -> None:
        assert vista._acortar("corto", 20) == "corto"

    def test_recorta_con_puntos_suspensivos(self) -> None:
        salida = vista._acortar("x" * 50, 10)
        assert len(salida) == 10 and salida.endswith("…")

    def test_junta_los_espacios_y_saltos(self) -> None:
        # Los asuntos de correo traen saltos de línea que romperían la tabla.
        assert vista._acortar("hola\n\n  mundo\t", 40) == "hola mundo"


class TestAdjuntosEnElDetalle:
    def test_se_listan_con_su_indice(self, capsys) -> None:
        correo = Correo(
            id="F" * 40,
            asunto="con adjunto",
            remitente="a@b.pe",
            remitente_nombre="A",
            destinatarios=(),
            recibido=datetime(2026, 8, 1),
            leido=True,
            carpeta="Bandeja de entrada",
            tiene_adjuntos=True,
            adjuntos=(Adjunto("informe.pdf", 2048, 1),),
        )
        vista.detalle_del_correo(correo)
        salida = capsys.readouterr().out
        assert "informe.pdf" in salida and "[1]" in salida
