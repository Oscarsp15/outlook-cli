"""La línea de comandos: traduce argumentos a llamadas al servicio y pinta.

Esta capa no sabe nada de Outlook ni de COM. Su único trabajo es entender lo que
se escribió, pedírselo al servicio y elegir cómo mostrarlo.

Códigos de salida, para poder encadenar en un script:

* ``0`` todo bien
* ``1`` un error que sabemos explicar (cuenta que no existe, filtro mal escrito…)
* ``2`` argumentos mal escritos (lo pone Typer)
"""
from __future__ import annotations

import logging
import re
from collections.abc import Callable
from datetime import datetime, timedelta
from pathlib import Path
from typing import ParamSpec, TypeVar

import typer

from . import presentacion as vista
from .config import Config, cargar
from .consulta import Campo, Consulta
from .errores import ErrorDeBuzon
from .servicio import Servicio

P = ParamSpec("P")
T = TypeVar("T")

app = typer.Typer(
    name="buzon",
    help="Lee el correo de Outlook desde la terminal. Solo lectura.",
    no_args_is_help=True,
    add_completion=False,
)

# Opciones que comparten varios comandos.
OPT_CUENTA = typer.Option(None, "--cuenta", "-c", help="Correo o nombre de la cuenta.")
OPT_CARPETA = typer.Option(
    None, "--carpeta", "-f", help="Ruta de carpeta, p. ej. 'Bandeja de entrada/Pases'."
)
OPT_CONFIG = typer.Option(None, "--config", help="Archivo buzon.toml a usar.")
OPT_JSON = typer.Option(False, "--json", help="Saca JSON en vez de una tabla.")
OPT_LIMITE = typer.Option(None, "--limite", "-n", help="Cuántos correos como mucho.")
OPT_DESDE = typer.Option(None, "--desde", help="Fecha (2026-08-01) o antigüedad (7d, 2s, 1m).")
OPT_HASTA = typer.Option(None, "--hasta", help="Fecha o antigüedad, como --desde.")
OPT_NO_LEIDOS = typer.Option(False, "--no-leidos", help="Solo los que están sin leer.")

_RELATIVA = re.compile(r"^(\d+)\s*([dsmDSM])$")
_UNIDADES = {"d": 1, "s": 7, "m": 30}


def _fecha(texto: str | None, etiqueta: str) -> datetime | None:
    """Entiende ``2026-08-01`` y también ``7d``, ``2s``, ``3m``."""
    if not texto:
        return None
    texto = texto.strip()
    relativa = _RELATIVA.match(texto)
    if relativa:
        cantidad, unidad = int(relativa.group(1)), relativa.group(2).lower()
        return datetime.now() - timedelta(days=cantidad * _UNIDADES[unidad])
    for formato in ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto, formato)
        except ValueError:
            continue
    raise typer.BadParameter(
        f"No entiendo {texto!r} como fecha para {etiqueta}. "
        "Usa 2026-08-01, 01/08/2026, o una antigüedad como 7d / 2s / 1m."
    )


def _servicio() -> Servicio:
    """Arma el servicio con el adaptador de Outlook.

    El import va aquí dentro a propósito: así ``buzon --help`` funciona en una
    máquina sin Outlook, y los tests no arrastran COM.
    """
    from .adaptadores.outlook_com import OutlookCOM

    return Servicio(OutlookCOM())


@app.callback()
def principal(
    verboso: bool = typer.Option(False, "--verboso", "-v", help="Muestra el detalle interno."),
) -> None:
    logging.basicConfig(
        level=logging.DEBUG if verboso else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )


def _ejecutar(fn: Callable[P, T], *args: P.args, **kwargs: P.kwargs) -> T:
    """Convierte los errores conocidos en un mensaje corto y salida 1.

    `ParamSpec` conserva la firma de lo que se envuelve, así que quien llame a
    `_ejecutar(Consulta, limite=...)` sigue teniendo los tipos comprobados.
    """
    try:
        return fn(*args, **kwargs)
    except ErrorDeBuzon as exc:
        vista.error.print(f"[bold red]Error:[/bold red] {exc}")
        if exc.sugerencia:
            vista.error.print(f"[dim]{exc.sugerencia}[/dim]")
        raise typer.Exit(1) from exc
    except KeyboardInterrupt:
        vista.error.print("[dim]Cancelado.[/dim]")
        raise typer.Exit(130) from None


@app.command("cuentas")
def cmd_cuentas(json_: bool = OPT_JSON) -> None:
    """Lista las cuentas que Outlook tiene configuradas."""
    cuentas = _ejecutar(lambda: _servicio().cuentas())
    vista.como_json(cuentas) if json_ else vista.tabla_de_cuentas(cuentas)


@app.command("carpetas")
def cmd_carpetas(
    cuenta: str | None = OPT_CUENTA,
    config: Path | None = OPT_CONFIG,
    json_: bool = OPT_JSON,
) -> None:
    """Muestra el árbol de carpetas de una cuenta."""
    ajustes: Config = _ejecutar(cargar, config)
    carpetas = _ejecutar(lambda: _servicio().carpetas(cuenta or ajustes.cuenta))
    vista.como_json(carpetas) if json_ else vista.tabla_de_carpetas(carpetas)


def _buscar(
    texto: str | None,
    campo: Campo,
    cuenta: str | None,
    carpeta: str | None,
    config: Path | None,
    limite: int | None,
    desde: str | None,
    hasta: str | None,
    no_leidos: bool,
    json_: bool,
) -> None:
    ajustes: Config = _ejecutar(cargar, config)
    consulta = _ejecutar(
        Consulta,
        texto=texto,
        campo=campo,
        desde=_fecha(desde, "--desde"),
        hasta=_fecha(hasta, "--hasta"),
        solo_no_leidos=no_leidos,
        # `or` no vale aquí: 0 es falsy y se colaría como el valor por
        # omisión en vez de ser rechazado por `Consulta`.
        limite=ajustes.limite if limite is None else limite,
    )
    correos = _ejecutar(
        lambda: _servicio().buscar(
            consulta, cuenta or ajustes.cuenta, carpeta or ajustes.carpeta
        )
    )
    vista.como_json(correos) if json_ else vista.tabla_de_correos(correos)


@app.command("listar")
def cmd_listar(
    cuenta: str | None = OPT_CUENTA,
    carpeta: str | None = OPT_CARPETA,
    config: Path | None = OPT_CONFIG,
    limite: int | None = OPT_LIMITE,
    desde: str | None = OPT_DESDE,
    hasta: str | None = OPT_HASTA,
    no_leidos: bool = OPT_NO_LEIDOS,
    json_: bool = OPT_JSON,
) -> None:
    """Los correos más recientes de una carpeta."""
    _buscar(None, Campo.TODO, cuenta, carpeta, config, limite, desde, hasta,
            no_leidos, json_)


@app.command("buscar")
def cmd_buscar(
    texto: str = typer.Argument(..., help="Lo que se busca."),
    campo: Campo = typer.Option(Campo.TODO, "--en", help="Dónde buscarlo."),
    cuenta: str | None = OPT_CUENTA,
    carpeta: str | None = OPT_CARPETA,
    config: Path | None = OPT_CONFIG,
    limite: int | None = OPT_LIMITE,
    desde: str | None = OPT_DESDE,
    hasta: str | None = OPT_HASTA,
    no_leidos: bool = OPT_NO_LEIDOS,
    json_: bool = OPT_JSON,
) -> None:
    """Busca un texto en el asunto, el remitente o el cuerpo.

    Buscar en el cuerpo obliga a traerlo de cada correo, así que es bastante más
    lento. Si sabes que está en el asunto, acota con --en asunto.
    """
    _buscar(texto, campo, cuenta, carpeta, config, limite, desde, hasta,
            no_leidos, json_)


@app.command("ver")
def cmd_ver(
    correo: str = typer.Argument(..., help="Identificador corto o largo."),
    sin_cuerpo: bool = typer.Option(False, "--sin-cuerpo", help="Solo la cabecera."),
    json_: bool = OPT_JSON,
) -> None:
    """Abre un correo. No lo marca como leído."""
    item = _ejecutar(lambda: _servicio().obtener(correo, con_cuerpo=not sin_cuerpo))
    vista.como_json(item) if json_ else vista.detalle_del_correo(item)


@app.command("adjuntos")
def cmd_adjuntos(
    correo: str = typer.Argument(..., help="Identificador corto o largo."),
    destino: Path = typer.Option(
        Path("."), "--guardar-en", "-o", help="Carpeta donde dejarlos."
    ),
    solo: str | None = typer.Option(
        None, "--solo", help="Índices separados por coma, p. ej. 1,3"
    ),
) -> None:
    """Guarda los adjuntos de un correo en una carpeta."""
    indices: tuple[int, ...] | None = None
    if solo:
        try:
            indices = tuple(int(x) for x in solo.split(",") if x.strip())
        except ValueError as exc:
            raise typer.BadParameter("--solo lleva números separados por coma.") from exc

    guardados = _ejecutar(
        lambda: _servicio().guardar_adjuntos(correo, destino, indices)
    )
    if not guardados:
        vista.consola.print("[dim]Ese correo no tiene adjuntos.[/dim]")
        return
    vista.guardados_en(guardados, destino)


@app.command("exportar")
def cmd_exportar(
    cuenta: str | None = OPT_CUENTA,
    carpeta: str | None = OPT_CARPETA,
    config: Path | None = OPT_CONFIG,
    limite: int | None = OPT_LIMITE,
    desde: str | None = OPT_DESDE,
    hasta: str | None = OPT_HASTA,
    texto: str | None = typer.Option(None, "--texto", help="Filtra por texto."),
) -> None:
    """Vuelca correos como JSON, uno por línea, a la salida estándar.

    Pensado para redirigir a un archivo o encadenar. No carga todo en memoria,
    así que sirve para volúmenes grandes:

        buzon exportar --desde 1m > correos.jsonl
    """
    ajustes: Config = _ejecutar(cargar, config)
    consulta = _ejecutar(
        Consulta,
        texto=texto,
        campo=Campo.TODO,
        desde=_fecha(desde, "--desde"),
        hasta=_fecha(hasta, "--hasta"),
        limite=10_000 if limite is None else limite,
    )
    total = _ejecutar(
        lambda: vista.como_jsonl(
            _servicio().flujo(
                consulta, cuenta or ajustes.cuenta, carpeta or ajustes.carpeta
            )
        )
    )
    vista.error.print(f"[dim]{total} correo(s) exportado(s).[/dim]")


if __name__ == "__main__":  # pragma: no cover
    app()
