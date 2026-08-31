"""Pasar un correo a Markdown, para archivarlo o meterlo en unos `docs/`.

## Por qué el HTML da mejor resultado que el texto plano

Un correo trae el cuerpo de dos formas. La de texto plano parece la fácil, pero
viene con los saltos de línea metidos a mano cada 76 caracteres: al pasarla a
Markdown, cada línea queda como un párrafo suelto y el resultado es ilegible.

La de HTML conserva la estructura —negritas, listas, enlaces, tablas— y hay
conversores hechos que la pasan a Markdown decente. Por eso se prefiere, y solo
se cae al texto plano si no hay HTML o si falta la biblioteca.

## La cabecera

El archivo lleva delante un bloque YAML con quién lo mandó, cuándo y **el
identificador del correo**. Ese identificador es lo que convierte el archivo en
algo rastreable: dentro de un año se puede volver al original en el buzón.
"""
from __future__ import annotations

import re
from datetime import datetime

from .modelos import Correo

SEPARADOR_HILO = re.compile(
    r"^\s*(?:-{3,}\s*)?(?:De|From|Enviado el|Sent):\s",
    re.MULTILINE,
)


def _yaml(valor: str) -> str:
    """Escapa un valor para que quepa en el bloque YAML de la cabecera.

    Un asunto con dos puntos —``RE: pase | corte``— rompería el YAML si se
    escribiera suelto. Se entrecomilla siempre y se escapan las comillas.
    """
    return '"' + valor.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _enlace(texto: str, destino: str) -> str:
    """Un enlace de Markdown con un destino que puede traer de todo.

    Es la tercera vez que aparece el mismo problema en este programa —después
    del filtro de Outlook y del formato de la terminal—: **texto que viene de
    fuera y acaba interpretándose como sintaxis**. Aquí un adjunto llamado
    ``image (2).png`` rompe el enlace, porque el ``)`` lo cierra antes de
    tiempo; y los espacios tampoco valen sueltos.

    La forma correcta en CommonMark es envolver el destino entre ``<`` y ``>``.
    El texto visible se escapa aparte, que es otro sitio distinto.
    """
    visible = texto.replace("[", r"\[").replace("]", r"\]")
    destino = destino.replace("<", "%3C").replace(">", "%3E")
    return f"[{visible}](<{destino}>)"


def _de_html(html: str) -> str | None:
    """Convierte el HTML del correo a Markdown, si hay con qué.

    `html2text` es opcional: sin él se usa el texto plano, que sale peor pero
    sale. No se quiere que la herramienta entera dependa de una biblioteca que
    solo hace falta para un comando.
    """
    try:
        import html2text
    except ImportError:
        return None

    conversor = html2text.HTML2Text()
    conversor.body_width = 0          # sin recortar líneas: lo hará quien lo lea
    conversor.ignore_images = True    # píxeles de rastreo y logos de firma
    conversor.ignore_emphasis = False
    conversor.protect_links = True
    conversor.unicode_snob = True     # conservar tildes y comillas tipográficas
    salida = conversor.handle(html)
    # `html2text` deja líneas con solo espacios donde el correo tenía <br>: se
    # quedan como renglones fantasma en el archivo.
    salida = re.sub(r"^[ \t]+$", "", salida, flags=re.MULTILINE)
    return re.sub(r"\n{3,}", "\n\n", salida).strip()


def _de_texto(texto: str) -> str:
    """Arregla lo peor del texto plano de un correo.

    El corte de línea a los ~76 caracteres es lo que más molesta: convierte cada
    párrafo en un montón de líneas sueltas. Se vuelven a juntar las líneas que
    claramente pertenecen al mismo párrafo, y se respetan las listas y las citas.
    """
    parrafos: list[str] = []
    actual: list[str] = []

    for linea in texto.replace("\r\n", "\n").split("\n"):
        pelada = linea.strip()
        estructural = pelada.startswith((">", "-", "*", "•", "#", "|")) or re.match(
            r"^\d+[.)]\s", pelada
        )
        if not pelada or estructural:
            if actual:
                parrafos.append(" ".join(actual))
                actual = []
            parrafos.append(pelada)
        else:
            actual.append(pelada)
    if actual:
        parrafos.append(" ".join(actual))

    # Deja como mucho una línea en blanco seguida.
    salida = "\n".join(parrafos)
    return re.sub(r"\n{3,}", "\n\n", salida).strip()


def cuerpo_a_markdown(correo: Correo, html: str | None = None) -> str:
    """El cuerpo del correo como Markdown. Prefiere el HTML si lo hay."""
    if html:
        convertido = _de_html(html)
        if convertido:
            return convertido
    return _de_texto(correo.cuerpo or "")


def cortar_el_hilo(cuerpo: str) -> str:
    """Se queda solo con el mensaje de arriba, sin la cadena de respuestas.

    Es una heurística: busca la primera cabecera de mensaje citado (``De:``,
    ``From:``…). No acierta siempre, y por eso hay que pedirla a propósito.
    """
    encontrado = SEPARADOR_HILO.search(cuerpo)
    if not encontrado or encontrado.start() == 0:
        return cuerpo
    return cuerpo[: encontrado.start()].rstrip()


def a_markdown(
    correo: Correo,
    html: str | None = None,
    sin_hilo: bool = False,
    adjuntos_en: str | None = None,
    nombres_guardados: list[str] | None = None,
) -> str:
    """El correo entero como un documento Markdown con cabecera YAML."""
    cuerpo = cuerpo_a_markdown(correo, html)
    if sin_hilo:
        cuerpo = cortar_el_hilo(cuerpo)

    cabecera = [
        "---",
        f"asunto: {_yaml(correo.asunto or '(sin asunto)')}",
        f"de: {_yaml(correo.remitente_nombre or correo.remitente)}",
        f"correo_de: {_yaml(correo.remitente)}",
    ]
    if correo.destinatarios:
        destinos = ", ".join(_yaml(d) for d in correo.destinatarios)
        cabecera.append(f"para: [{destinos}]")
    if correo.recibido:
        cabecera.append(f"fecha: {correo.recibido.isoformat(timespec='seconds')}")
    cabecera.append(f"carpeta: {_yaml(correo.carpeta)}")
    if correo.adjuntos:
        nombres = ", ".join(_yaml(a.nombre) for a in correo.adjuntos)
        cabecera.append(f"adjuntos: [{nombres}]")
    # El identificador va al final porque es largo y no se lee: está para poder
    # volver al correo original en el buzón dentro de un año.
    cabecera.append(f"id: {correo.id}")
    cabecera.append(f"exportado: {datetime.now().isoformat(timespec='seconds')}")
    cabecera.append("---")

    partes = ["\n".join(cabecera), "", f"# {correo.asunto or '(sin asunto)'}", ""]

    if correo.adjuntos:
        partes.append("## Adjuntos")
        partes.append("")
        for i, adjunto in enumerate(correo.adjuntos):
            kb = f"{adjunto.tamano / 1024:,.0f} KB"
            # En disco puede llamarse distinto: cuatro adjuntos "image.png" se
            # guardan como "image.png", "image (2).png"... Si se enlazara el
            # nombre del correo, tres de los cuatro enlaces estarían rotos.
            if adjuntos_en and nombres_guardados and i < len(nombres_guardados):
                real = nombres_guardados[i]
                partes.append(f"- {_enlace(real, f'{adjuntos_en}/{real}')} — {kb}")
            elif adjuntos_en:
                destino = f"{adjuntos_en}/{adjunto.nombre}"
                partes.append(f"- {_enlace(adjunto.nombre, destino)} — {kb}")
            else:
                partes.append(f"- {adjunto.nombre} — {kb}")
        partes.append("")

    partes.append(cuerpo)
    return "\n".join(partes).rstrip() + "\n"


def _fecha_y_asunto(correo: Correo, largo_asunto: int) -> tuple[str, str]:
    fecha = correo.recibido.strftime("%Y-%m-%d") if correo.recibido else "sin-fecha"
    asunto = correo.asunto or "sin asunto"
    # Se quitan los prefijos de respuesta: no aportan y estorban al ordenar.
    asunto = re.sub(r"^\s*((RE|RV|FW|FWD|Fwd|Res)\s*:\s*)+", "", asunto, flags=re.I)
    return fecha, " ".join(asunto.split())[:largo_asunto]


def nombre_de_archivo(correo: Correo) -> str:
    """Un nombre de archivo para el correo: fecha delante y asunto detrás.

    La fecha delante hace que una carpeta de correos exportados se ordene sola
    por orden cronológico, que es como se quiere leer.
    """
    from .nombres import nombre_seguro

    fecha, asunto = _fecha_y_asunto(correo, 80)
    return nombre_seguro(f"{fecha} {asunto}.md", f"{fecha} correo.md")


def nombre_de_carpeta_de_adjuntos(correo: Correo) -> str:
    """La carpeta donde van los adjuntos del correo, al lado del `.md`.

    Va **mucho más corta** que el nombre del `.md` a propósito: por debajo cuelga
    todavía el nombre de cada adjunto, y en Windows la ruta completa no puede
    pasar de 260 caracteres. Con el asunto entero es fácil pasarse, y entonces
    Outlook se niega a guardar con un error que no explica nada.
    """
    from .nombres import nombre_seguro

    fecha, asunto = _fecha_y_asunto(correo, 30)
    return nombre_seguro(f"{fecha} {asunto} adjuntos", f"{fecha} adjuntos")
