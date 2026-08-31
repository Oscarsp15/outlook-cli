"""Cómo se ve la salida. Nada de aquí decide nada.

Están separadas la vista para leer —tablas de `rich`— y la vista para encadenar
con otros programas —JSON—, porque son públicos distintos: una persona mirando
la terminal y un script.
"""
from __future__ import annotations

import contextlib
import json
import sys
from collections.abc import Iterable
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.table import Table
from rich.text import Text

from .modelos import Carpeta, Correo, Cuenta


def _asegurar_utf8() -> None:
    """Pone la salida en UTF-8 antes de escribir nada.

    La consola de Windows viene en cp1252, que no sabe representar ni el ``●``
    de "sin leer" ni buena parte de lo que llega en un asunto de correo. Sin
    esto, un solo carácter raro tumba el listado entero con `UnicodeEncodeError`.

    `errors="replace"` es la red de seguridad: si algo sigue sin poder
    escribirse, sale un ``?`` en su sitio. Un carácter feo es siempre mejor que
    perder el resultado de una búsqueda que ya costó recorrer el buzón.
    """
    for flujo in (sys.stdout, sys.stderr):
        reconfigurar = getattr(flujo, "reconfigure", None)
        if reconfigurar is None:  # stdout sustituido (tests, tuberías raras)
            continue
        # Si la consola no admite el cambio se sigue igual: peor salida, pero
        # nunca un fallo por no poder configurar la codificación.
        with contextlib.suppress(ValueError, OSError):
            reconfigurar(encoding="utf-8", errors="replace")


_asegurar_utf8()

consola = Console()
error = Console(stderr=True)


def _cuando(momento: datetime | None) -> str:
    if momento is None:
        return "—"
    ahora = datetime.now()
    if momento.date() == ahora.date():
        return momento.strftime("hoy %H:%M")
    if momento.year == ahora.year:
        return momento.strftime("%d %b %H:%M")
    return momento.strftime("%d %b %Y")


def _limpiar(texto: str) -> str:
    """Deja el texto en una sola línea.

    Los asuntos traen saltos de línea y tabuladores más a menudo de lo que
    parece —los mete cualquier gestor de campañas— y romperían la tabla.
    """
    return " ".join(texto.split())


def _acortar(texto: str, ancho: int) -> str:
    texto = _limpiar(texto)
    return texto if len(texto) <= ancho else texto[: ancho - 1] + "…"


def tabla_de_cuentas(cuentas: list[Cuenta]) -> None:
    tabla = Table(title="Cuentas configuradas en Outlook", title_justify="left")
    tabla.add_column("Correo", style="cyan")
    tabla.add_column("Nombre", style="dim")
    for cuenta in cuentas:
        tabla.add_row(cuenta.correo or "—", cuenta.nombre)
    consola.print(tabla)


def tabla_de_carpetas(carpetas: list[Carpeta]) -> None:
    tabla = Table(title="Carpetas", title_justify="left")
    tabla.add_column("Ruta", style="cyan")
    tabla.add_column("Correos", justify="right")
    tabla.add_column("Sin leer", justify="right", style="yellow")
    for carpeta in carpetas:
        hondura = carpeta.ruta.count("/")
        sangria = "  " * hondura
        tabla.add_row(
            f"{sangria}{carpeta.nombre}",
            f"{carpeta.total:,}".replace(",", " "),
            f"{carpeta.no_leidos:,}".replace(",", " ") if carpeta.no_leidos else "",
        )
    consola.print(tabla)


def tabla_de_correos(correos: list[Correo]) -> None:
    if not correos:
        consola.print("[dim]Ningún correo cumple lo que pediste.[/dim]")
        return
    # Una fila por correo: un listado se ojea de arriba abajo, y si cada correo
    # ocupa cuatro líneas deja de servir para eso. `overflow="ellipsis"` recorta
    # al ancho que tenga la terminal en vez de partir el asunto en varias líneas.
    # `expand` hace que la tabla ocupe el ancho de la terminal, y el `ratio`
    # del asunto se queda con lo que sobre tras las columnas de ancho fijo.
    # Sin `expand`, el `ratio` reparte mal y aplasta las demás columnas.
    tabla = Table(box=None, pad_edge=False, expand=True)
    tabla.add_column("id", style="dim", width=8, no_wrap=True)
    tabla.add_column("fecha", style="dim", width=13, no_wrap=True)
    tabla.add_column("de", style="cyan", width=22, no_wrap=True, overflow="ellipsis")
    tabla.add_column("asunto", no_wrap=True, overflow="ellipsis", ratio=1)
    tabla.add_column("", width=3, no_wrap=True)  # marcas: sin leer, adjuntos

    for correo in correos:
        marcas = Text()
        if not correo.leido:
            marcas.append("●", style="bold yellow")
        if correo.tiene_adjuntos:
            marcas.append(" @", style="dim")
        # `Text` y no una cadena con marcado: el asunto lo escribió otra persona
        # y puede traer corchetes, que `rich` leería como órdenes de estilo.
        asunto = Text(_limpiar(correo.asunto or "(sin asunto)"))
        if not correo.leido:
            asunto.stylize("bold")
        tabla.add_row(
            correo.id_corto,
            _cuando(correo.recibido),
            Text(_limpiar(correo.remitente_nombre or correo.remitente)),
            asunto,
            marcas,
        )
    consola.print(tabla)
    consola.print(
        f"\n[dim]{len(correos)} correo(s). "
        f"Para leer uno: [/dim]buzon ver {correos[0].id_corto}"
    )


def _campo(etiqueta: str, valor: str) -> Text:
    """Una línea "Etiqueta: valor" donde el valor es dato, no formato.

    `rich` interpreta ``[bold]`` como una orden de estilo, así que meter el
    asunto de un correo dentro de una cadena de marcado es el mismo error que
    meter texto de fuera en una consulta: un asunto que contenga ``[/]`` tumba
    la salida, y uno con ``[bold]`` se traga su propio texto. Construir el
    `Text` a trozos evita las dos cosas.
    """
    linea = Text(etiqueta, style="dim")
    linea.append(" ")
    linea.append(valor)
    return linea


def detalle_del_correo(correo: Correo) -> None:
    consola.print(Text(correo.asunto or "(sin asunto)", style="bold"))

    de = Text("De:", style="dim")
    de.append(f" {correo.remitente_nombre} ")
    de.append(f"<{correo.remitente}>", style="dim")
    consola.print(de)

    if correo.destinatarios:
        consola.print(_campo("Para:", "; ".join(correo.destinatarios)))
    consola.print(_campo("Fecha:", _cuando(correo.recibido)))
    consola.print(_campo("Carpeta:", correo.carpeta))

    if correo.adjuntos:
        consola.print(Text("Adjuntos:", style="dim"))
        for adjunto in correo.adjuntos:
            linea = Text(f"  [{adjunto.indice}] ")
            linea.append(adjunto.nombre)
            linea.append(f" ({adjunto.tamano / 1024:,.0f} KB)", style="dim")
            consola.print(linea)

    if correo.cuerpo is not None:
        consola.print()
        cuerpo = correo.cuerpo.strip()
        # El cuerpo es lo más hostil de todo: lo escribió otra persona entera.
        consola.print(Text(cuerpo) if cuerpo else Text("(cuerpo vacío)", style="dim"))


def guardados_en(rutas: list[Path], destino: Path) -> None:
    """Los adjuntos guardados: el nombre de cada uno y la carpeta una sola vez.

    Repetir la ruta completa en cada línea la parte en dos o tres renglones y no
    deja ver qué se guardó, que es lo único que interesa mirar.
    """
    for ruta in rutas:
        linea = Text("  ")
        linea.append(ruta.name)
        with contextlib.suppress(OSError):
            linea.append(f"  ({ruta.stat().st_size / 1024:,.0f} KB)", style="dim")
        consola.print(linea)
    consola.print(
        Text(f"\n{len(rutas)} adjunto(s) en ", style="dim").append(
            str(destino.resolve()), style="none"
        )
    )


def _serializable(valor: Any) -> Any:
    if isinstance(valor, datetime):
        return valor.isoformat()
    raise TypeError(f"No sé convertir {type(valor).__name__} a JSON")


def como_json(objeto: Any) -> None:
    """JSON a la salida estándar, listo para encadenar con `jq` u otro programa."""
    datos: list[dict[str, Any]] | dict[str, Any]
    if isinstance(objeto, (list, tuple)):
        datos = [asdict(o) for o in objeto]
    else:
        datos = asdict(objeto)
    # `ensure_ascii=False` para que las tildes y las eñes salgan legibles en el
    # archivo. La codificación ya la garantizó `_asegurar_utf8`.
    texto = json.dumps(datos, indent=2, ensure_ascii=False, default=_serializable)
    # Escritura de texto y no `sys.stdout.buffer`: `rich` escribe por la capa de
    # texto, y mezclar las dos hace que la salida salga desordenada.
    sys.stdout.write(texto + "\n")


def como_jsonl(correos: Iterable[Correo]) -> int:
    """Una línea de JSON por correo. Para exportar sin llenar la memoria."""
    total = 0
    for correo in correos:
        linea = json.dumps(
            asdict(correo), ensure_ascii=False, default=_serializable
        )
        sys.stdout.write(linea + "\n")
        total += 1
    return total
