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
import sys
from collections.abc import Callable
from datetime import datetime, timedelta
from pathlib import Path
from typing import ParamSpec, TypeVar

import typer
from rich.text import Text

from . import markdown
from . import presentacion as vista
from .config import Config, cargar
from .consulta import Campo, Consulta
from .errores import ErrorDeBuzon
from .modelos import Adjunto, Borrador, Modo, Redaccion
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

# Las que comparten `redactar` y `responder`. Se llaman igual en los dos a
# propósito: quien aprendió uno no debería tener que volver a abrir la ayuda
# para usar el otro.
OPT_CUERPO = typer.Option(None, "--cuerpo", "-b", help="El texto del mensaje.")
OPT_ARCHIVO = typer.Option(
    None, "--archivo", "-F", help="Archivo del que sacar el cuerpo."
)
OPT_HTML = typer.Option(
    False, "--html", help="El cuerpo ya viene en HTML: se pasa tal cual."
)
OPT_ADJUNTAR = typer.Option(
    [], "--adjuntar", "-a", help="Ruta de un archivo a adjuntar. Repetible."
)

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


def _direcciones(valores: list[str]) -> tuple[str, ...]:
    """Junta los destinatarios escritos de las dos formas en que la gente escribe.

    ``-p ana@contoso.com.pe -p luis@contoso.com.pe`` sale de escribirlo a mano;
    ``-p "ana@contoso.com.pe, luis@contoso.com.pe"`` sale de copiar y pegar de
    otro sitio. Admitir solo una de las dos habría convertido la segunda en un
    destinatario llamado "ana@contoso.com.pe, luis@contoso.com.pe" que Outlook
    no resuelve y que solo se descubre al abrir el borrador.

    Se admite también el punto y coma porque es lo que devuelve Outlook al
    copiar una lista de destinatarios desde el propio correo. Y se quitan los
    repetidos conservando el orden: la misma dirección dos veces en el "Para"
    queda mal y no añade nada.
    """
    vistas: dict[str, None] = {}
    for valor in valores:
        for trozo in re.split(r"[,;]", valor):
            direccion = trozo.strip()
            if direccion:
                vistas.setdefault(direccion, None)
    return tuple(vistas)


def _de_la_tuberia() -> str:
    """Lo que venga por la entrada estándar, si es que viene algo.

    `isatty()` es lo que distingue ``echo hola | buzon redactar…`` de alguien
    escribiendo en una terminal. Sin esa comprobación, un `redactar` sin cuerpo
    se quedaría esperando en silencio a que se escribiera algo — la peor forma
    de fallar que hay, porque parece que se colgó.

    Una tubería con algo que no es texto se trata como si no hubiera cuerpo: el
    mensaje de "no hay cuerpo" dice qué hacer, y un `UnicodeDecodeError` no.
    """
    try:
        if sys.stdin is None or sys.stdin.isatty():
            return ""
        return sys.stdin.read()
    except (OSError, ValueError, UnicodeDecodeError):
        return ""


def _cuerpo_pedido(cuerpo: str | None, archivo: Path | None) -> str:
    """De dónde sale el cuerpo: de --cuerpo, de --archivo o de la tubería.

    Los tres caminos existen porque los tres se usan: una línea corta se escribe
    a mano, un mensaje largo se prepara en un archivo, y lo que sale de otro
    programa se encadena. Pedir dos a la vez no se adivina —¿cuál manda?—, así
    que se rechaza.
    """
    if cuerpo is not None and archivo is not None:
        raise typer.BadParameter(
            "--cuerpo y --archivo dicen las dos cosas a la vez. Elige uno."
        )
    if archivo is not None:
        try:
            texto = archivo.read_text(encoding="utf-8")
        except UnicodeDecodeError as exc:
            raise typer.BadParameter(
                f"{archivo} no es texto en UTF-8. Guárdalo en UTF-8 y repite."
            ) from exc
        except OSError as exc:
            raise typer.BadParameter(f"No se pudo leer {archivo}: {exc}") from exc
    else:
        texto = cuerpo if cuerpo is not None else _de_la_tuberia()

    if not texto.strip():
        raise typer.BadParameter(
            "El mensaje no tiene cuerpo. Escríbelo con --cuerpo, sácalo de un "
            'archivo con --archivo, o pásaselo por una tubería: echo "hola" | ...'
        )
    return texto


def _mostrar_borrador(borrador: Borrador) -> None:
    """La confirmación: qué quedó, dónde, y cómo volver a ello.

    Mismo patrón que el listado, que termina en "Para leer uno: buzon ver …".
    El identificador corto que sale aquí funciona en el comando siguiente
    porque el servicio lo apunta al crearlo.

    Va como `Text` y no como cadena con marcado porque el asunto lo escribió el
    usuario y el nombre de la carpeta lo escribió Outlook: un corchete en
    cualquiera de los dos lo leería `rich` como una orden de estilo.
    """
    linea = Text("borrador guardado ", style="green")
    linea.append(borrador.id_corto, style="bold")
    linea.append(" en ", style="dim")
    linea.append(borrador.carpeta or "Borradores")
    vista.consola.print(linea)
    if borrador.destinatarios:
        vista.consola.print(
            Text("Para: ", style="dim").append("; ".join(borrador.destinatarios))
        )
    vista.consola.print(
        Text("Para verlo: ", style="dim").append(f"buzon ver {borrador.id_corto}")
    )


def _servicio(con_redaccion: bool = False) -> Servicio:
    """Arma el servicio con el adaptador de Outlook.

    El import va aquí dentro a propósito: así ``buzon --help`` funciona en una
    máquina sin Outlook, y los tests no arrastran COM.

    El redactor se pide aparte y no siempre: los comandos que solo leen ni
    siquiera cargan el módulo que sabe llamar a `Save`. No es una precaución
    simbólica —el módulo no se ejecuta solo— pero sí deja la costura donde debe
    estar: escribir es una capacidad que se añade, no algo que venga puesto.
    """
    from .adaptadores.outlook_com import OutlookCOM

    if not con_redaccion:
        return Servicio(OutlookCOM())

    from .adaptadores.outlook_borradores import RedactorOutlook

    return Servicio(OutlookCOM(), redactor=RedactorOutlook())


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


@app.command("md")
def cmd_md(
    correo: str = typer.Argument(..., help="Identificador corto o largo."),
    salida: Path | None = typer.Option(
        None, "--guardar-en", "-o",
        help="Archivo .md, o una carpeta para que se le ponga nombre solo.",
    ),
    sin_hilo: bool = typer.Option(
        False, "--sin-hilo", help="Quita la cadena de respuestas de abajo."
    ),
    con_adjuntos: bool = typer.Option(
        False, "--con-adjuntos", help="Guarda también los adjuntos, al lado."
    ),
    texto_plano: bool = typer.Option(
        False, "--texto-plano",
        help="Usa el cuerpo de texto en vez del HTML (sale peor).",
    ),
    sin_imagenes: bool = typer.Option(
        False, "--sin-imagenes",
        help="No mete las imágenes dentro del archivo (queda más ligero).",
    ),
    max_imagen: int = typer.Option(
        2048, "--max-imagen",
        help="Tope por imagen en KB. Las más grandes no se embeben.",
    ),
) -> None:
    """Exporta un correo a Markdown, con cabecera YAML.

    Sin --guardar-en lo escribe en la salida estándar, así que se puede redirigir
    o encadenar. Con una carpeta, le pone de nombre la fecha y el asunto, que es
    lo que hace que se ordenen solos.

        buzon md C70C0000
        buzon md C70C0000 -o notas/
        buzon md C70C0000 -o pase.md --sin-hilo --con-adjuntos

    El cuerpo sale del HTML del correo, que conserva negritas, listas y enlaces.
    La cabecera lleva el identificador, así que el archivo se puede rastrear
    hasta el correo original.
    """
    item = _ejecutar(
        lambda: _servicio().obtener(correo, con_cuerpo=True, con_html=not texto_plano)
    )

    if con_adjuntos and salida is None:
        raise typer.BadParameter(
            "--con-adjuntos necesita --guardar-en: hay que saber dónde dejarlos."
        )

    # Los adjuntos se guardan ANTES de armar el Markdown, y no después, porque
    # en disco pueden acabar con otro nombre: cuatro adjuntos "image.png" se
    # guardan como "image.png", "image (2).png"… Enlazar el nombre que traía el
    # correo dejaría tres de cada cuatro enlaces rotos.
    guardados: list[Path] = []
    destino_adjuntos: Path | None = None
    carpeta_relativa: str | None = None
    if con_adjuntos and item.adjuntos and salida is not None:
        base = salida.parent if salida.suffix.lower() == ".md" else salida
        # El nombre va corto a propósito: la carpeta cuelga del destino, y luego
        # dentro va el nombre del adjunto. Entre las tres cosas es fácil pasarse
        # de los 260 caracteres que admite Windows.
        carpeta_relativa = markdown.nombre_de_carpeta_de_adjuntos(item)
        destino_adjuntos = base / carpeta_relativa
        guardados = _ejecutar(
            lambda: _servicio().guardar_adjuntos(correo, destino_adjuntos)
        )

    # Las imágenes pegadas en el cuerpo se meten dentro del archivo, en su sitio,
    # en vez de enlazarlas: así el .md se puede mover o mandar y sigue entero.
    imagenes: list[tuple[Adjunto, bytes]] = []
    if not sin_imagenes and not texto_plano and item.adjuntos:
        cuales = tuple(a.indice for a in item.adjuntos if a.es_imagen and a.incrustada)
        if cuales:
            imagenes = _ejecutar(
                lambda: _servicio().leer_adjuntos(
                    correo, solo=cuales, max_bytes=max_imagen * 1024
                )
            )

    texto = markdown.a_markdown(
        item,
        html=item.cuerpo_html,
        sin_hilo=sin_hilo,
        adjuntos_en=carpeta_relativa,
        nombres_guardados=[r.name for r in guardados] or None,
        imagenes=imagenes or None,
    )

    if salida is None:
        sys.stdout.write(texto)
        return

    ruta = (
        salida
        if salida.suffix.lower() == ".md"
        else salida / markdown.nombre_de_archivo(item)
    )
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(texto, encoding="utf-8")
    vista.consola.print(f"[green]escrito[/green] {ruta}")
    if destino_adjuntos is not None and guardados:
        vista.guardados_en(guardados, destino_adjuntos)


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


@app.command("redactar")
def cmd_redactar(
    para: list[str] = typer.Option(
        [], "--para", "-p", help="A quién va. Repetible o separado por comas."
    ),
    copia: list[str] = typer.Option([], "--copia", "--cc", help="Quién va en copia."),
    cco: list[str] = typer.Option(
        [], "--cco", "--bcc", help="Copia oculta: no la ven los demás."
    ),
    asunto: str = typer.Option("", "--asunto", "-s", help="El asunto."),
    cuerpo: str | None = OPT_CUERPO,
    archivo: Path | None = OPT_ARCHIVO,
    html: bool = OPT_HTML,
    adjuntar: list[Path] = OPT_ADJUNTAR,
    cuenta: str | None = OPT_CUENTA,
    config: Path | None = OPT_CONFIG,
    json_: bool = OPT_JSON,
) -> None:
    """Escribe un correo nuevo y lo deja en Borradores. No lo manda.

        buzon redactar -p ana@contoso.com.pe -s "Pase T.4521" -b "Ya está desplegado."
        buzon redactar -p ana@contoso.com.pe -p luis@contoso.com.pe -s "Reporte 102" -F nota.txt
        buzon redactar -p ana@contoso.com.pe -s "Cierre" -a informe.xlsx -a anexo.pdf
        git log --oneline -5 | buzon redactar -p ana@contoso.com.pe -s "Lo de hoy"

    El cuerpo sale de --cuerpo, de --archivo o de la tubería. Sin --html se
    escribe como texto plano, que es lo que se teclea en una terminal.

    El borrador se queda en Outlook: este programa no sabe enviar, y sigue sin
    saber. Lo abres, lo repasas y lo mandas tú.
    """
    ajustes: Config = _ejecutar(cargar, config)
    redaccion = Redaccion(
        cuerpo=_cuerpo_pedido(cuerpo, archivo),
        es_html=html,
        asunto=asunto,
        para=_direcciones(para),
        copia=_direcciones(copia),
        copia_oculta=_direcciones(cco),
        adjuntos=tuple(adjuntar),
    )
    borrador = _ejecutar(
        lambda: _servicio(con_redaccion=True).redactar(
            redaccion, cuenta or ajustes.cuenta
        )
    )
    vista.como_json(borrador) if json_ else _mostrar_borrador(borrador)


@app.command("responder")
def cmd_responder(
    correo: str = typer.Argument(..., help="Identificador corto o largo."),
    a_todos: bool = typer.Option(
        False, "--a-todos", "-t", help="Responde a todo el hilo, copia incluida."
    ),
    reenviar: bool = typer.Option(
        False, "--reenviar", "-r", help="Reenvía en vez de responder. Pide --para."
    ),
    para: list[str] = typer.Option(
        [], "--para", "-p",
        help="Destinatarios que se añaden a los que ya pone Outlook.",
    ),
    cuerpo: str | None = OPT_CUERPO,
    archivo: Path | None = OPT_ARCHIVO,
    html: bool = OPT_HTML,
    adjuntar: list[Path] = OPT_ADJUNTAR,
    json_: bool = OPT_JSON,
) -> None:
    """Responde a un correo y deja la respuesta en Borradores. No la manda.

        buzon responder C70C0000 -b "Conforme, adelante."
        buzon responder C70C0000 --a-todos -b "Lo revisamos el lunes."
        buzon responder C70C0000 --reenviar -p ana@contoso.com.pe -b "Te paso esto."

    La cita del mensaje original y los destinatarios los pone Outlook, igual que
    si dieras a Responder en su ventana: tu texto va encima, no en su lugar. El
    correo original no se toca — se crea uno nuevo.

    --reenviar se lleva los adjuntos del original y deja el "Para" vacío, así
    que ahí --para es obligatorio.
    """
    if reenviar and a_todos:
        raise typer.BadParameter(
            "--reenviar y --a-todos piden cosas distintas: reenviar es a quien "
            "tú digas, responder a todos es al hilo entero. Elige uno."
        )
    destinos = _direcciones(para)
    if reenviar and not destinos:
        raise typer.BadParameter(
            "--reenviar necesita --para: al reenviar, Outlook deja el "
            "destinatario en blanco y hay que decir a quién va."
        )
    modo = (
        Modo.REENVIAR if reenviar else Modo.A_TODOS if a_todos else Modo.RESPONDER
    )
    redaccion = Redaccion(
        cuerpo=_cuerpo_pedido(cuerpo, archivo),
        es_html=html,
        para=destinos,
        adjuntos=tuple(adjuntar),
    )
    borrador = _ejecutar(
        lambda: _servicio(con_redaccion=True).responder(correo, redaccion, modo)
    )
    vista.como_json(borrador) if json_ else _mostrar_borrador(borrador)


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
