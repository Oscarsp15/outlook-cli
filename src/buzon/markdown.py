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

from .modelos import Adjunto, Correo

SEPARADOR_HILO = re.compile(
    r"^\s*(?:-{3,}\s*)?(?:De|From|Enviado el|Sent):\s",
    re.MULTILINE,
)


# Espacios que no se ven pero ocupan: los mete Word al pegar en un correo, y sin
# quitarlos el Markdown sale lleno de sangrías fantasma y líneas que parecen
# vacías y no lo están.
NBSP = chr(0xA0)
"""El espacio duro. Se escribe por su código y no literal: en el archivo se
vería igual que un espacio normal y nadie entendería la línea."""

ANCHO_CERO = dict.fromkeys(
    [0x200B, 0x200C, 0x200D, 0x2060, 0xFEFF],  # zwsp, zwnj, zwj, word-joiner, bom
    None,
)


def limpiar_html(html: str) -> str:
    """Quita del HTML lo que ensucia la conversión, antes de convertirlo.

    Dos cosas, y las dos vienen de que el correo se escribió en Word o en Outlook:

    **Los espacios duros.** Un correo normal trae cientos de ``&nbsp;``. El
    conversor los respeta al pie de la letra, y el resultado son párrafos
    sangrados a lo loco y líneas que parecen en blanco pero llevan un espacio.

    **Las tablas de maquetación.** Una tabla de una sola columna no son datos:
    es una caja con borde. Convertirla a tabla de Markdown produce un ``|  |``
    que no dice nada, así que se deshace y su contenido queda como texto normal.
    Las tablas de verdad, con varias columnas, se dejan en paz.
    """
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        # Sin bs4 se limpian igual los espacios, que es la mitad del problema.
        return html.replace("&nbsp;", " ").replace(NBSP, " ").translate(ANCHO_CERO)

    sopa = BeautifulSoup(html, "lxml")
    for tabla in sopa.find_all("table"):
        anchos = {len(fila.find_all(["td", "th"])) for fila in tabla.find_all("tr")}
        if not anchos or max(anchos) <= 1:
            for etiqueta in tabla.find_all(["table", "tbody", "thead", "tr", "td", "th"]):
                etiqueta.unwrap()
            tabla.unwrap()

    texto = str(sopa)
    texto = texto.replace("&nbsp;", " ").replace(NBSP, " ")
    return texto.translate(ANCHO_CERO)


def _tipo_de_imagen(nombre: str) -> str:
    import mimetypes

    tipo, _ = mimetypes.guess_type(nombre)
    return tipo or "image/png"


def embeber_imagenes(html: str, adjuntos: list[tuple[Adjunto, bytes]]) -> str:
    """Mete las imágenes dentro del propio HTML, como ``data:`` en base64.

    El cuerpo referencia las imágenes pegadas con ``src="cid:algo"``, que solo
    significa algo dentro del correo. Al sustituirlas por su contenido, el
    Markdown **queda entero**: se puede mover de carpeta, mandar por otro lado o
    guardar en un repositorio, y las imágenes siguen ahí.

    El precio es el tamaño: base64 ocupa un tercio más que el archivo original.
    Por eso quien llama decide el tope.
    """
    import base64

    for adjunto, datos in adjuntos:
        if not adjunto.es_imagen or not adjunto.content_id:
            continue
        codificada = base64.b64encode(datos).decode("ascii")
        uri = f"data:{_tipo_de_imagen(adjunto.nombre)};base64,{codificada}"
        # El `cid:` puede venir con o sin los <> que lleva en la cabecera MIME.
        cid = adjunto.content_id.strip("<>")
        for forma in (f"cid:{cid}", f"cid:&lt;{cid}&gt;"):
            html = html.replace(forma, uri)
    return html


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


def _de_html(html: str, con_imagenes: bool = False) -> str | None:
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
    # Solo se conservan si se embebieron: si no, quedarían enlaces `cid:` que
    # no apuntan a ninguna parte, más los píxeles de rastreo y los logos de
    # firma, que son ruido.
    conversor.ignore_images = not con_imagenes
    conversor.ignore_emphasis = False
    conversor.protect_links = True
    conversor.unicode_snob = True     # conservar tildes y comillas tipográficas
    salida = conversor.handle(html)
    # `html2text` deja líneas con solo espacios donde el correo tenía <br>: se
    # quedan como renglones fantasma en el archivo.
    salida = re.sub(r"^[ \t]+$", "", salida, flags=re.MULTILINE)
    salida = re.sub(r"[ \t]{2,}", " ", salida)
    salida = arreglar_enfasis(salida)
    return re.sub(r"\n{3,}", "\n\n", salida).strip()


# `**texto  **` NO sale en negrita: CommonMark pide que el `**` de cierre venga
# pegado a algo que no sea un espacio.
#
# Hay una regla por marcador, y no una sola con alternativas, por un motivo
# concreto: con una sola, en `a ** ** b` el motor emparejaba el `*` suelto de
# cada lado y tomaba `* *` como si fuera el texto. Cada regla exige ahora que el
# contenido **no lleve dentro su propio marcador**, y eso lo cierra.
#
# Las miradas de alrededor tampoco son adorno: sin ellas, en `**a** y **b**` el
# cierre de la primera negrita se toma como apertura de la siguiente y el
# resultado sale peor que la entrada.
_ENFASIS = [
    # Los dobles van primero: si no, el `**` se leeria como dos sueltos.
    re.compile(
        r"(?<![\w*])(\*\*)([ \t]*)([^\s*][^\n]*?[^\s*]|[^\s*])([ \t]*)\*\*(?![\w*])"
    ),
    re.compile(
        r"(?<![\w_])(__)([ \t]*)([^\s_][^\n]*?[^\s_]|[^\s_])([ \t]*)__(?![\w_])"
    ),
    re.compile(
        r"(?<![\w*])(\*)([ \t]*)([^\s*][^\n*]*?[^\s*]|[^\s*])([ \t]*)\*(?![\w*])"
    ),
    re.compile(
        r"(?<![\w_])(_)([ \t]*)([^\s_][^\n_]*?[^\s_]|[^\s_])([ \t]*)_(?![\w_])"
    ),
]

# Un `<b> </b>` del correo acaba como `** **`: ni sale en negrita ni dice nada.
#
# Solo los dobles, y esto costó un fallo: con `\*` entre las alternativas, el
# `**` de cierre de una negrita buena se leía como `*` + `*` con nada en medio,
# y se lo llevaba por delante. `**Gustavo P.**` acababa en `**Gustavo P.`.
_ENFASIS_VACIO = re.compile(r"(?<![\w*_])(\*\*|__)[ \t]+\1(?![\w*_])")


def arreglar_enfasis(texto: str) -> str:
    """Saca fuera los espacios que quedan dentro de una negrita o cursiva.

    Un correo escrito en Word deja a menudo el espacio dentro del `<b>`, y al
    convertirlo sale ``**Gustavo Palacios V.  **``. Eso **no se ve en negrita**:
    el `**` de cierre tiene que ir pegado a un carácter que no sea espacio. Se
    mueve el espacio afuera, que es donde no estorba:

        **Gustavo Palacios V.  **   ->   **Gustavo Palacios V.**

    Es el mismo tipo de problema que los enlaces con paréntesis: algo que se
    escribió pensando en cómo se ve, no en cómo se interpreta.
    """
    for regla in _ENFASIS:
        texto = regla.sub(
            lambda m: f"{m.group(2)}{m.group(1)}{m.group(3)}{m.group(1)}{m.group(4)}",
            texto,
        )
    # Y se tiran las negritas sin nada dentro: un `<b> </b>` del correo original
    # acaba como `** **`, que no se ve en negrita ni dice nada.
    return _ENFASIS_VACIO.sub(" ", texto)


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


def cuerpo_a_markdown(
    correo: Correo,
    html: str | None = None,
    imagenes: list[tuple[Adjunto, bytes]] | None = None,
) -> str:
    """El cuerpo del correo como Markdown. Prefiere el HTML si lo hay.

    Si se le pasan `imagenes`, las que el cuerpo referencia con ``cid:`` se
    sustituyen por su contenido y quedan dentro del archivo.
    """
    if html:
        limpio = limpiar_html(html)
        if imagenes:
            limpio = embeber_imagenes(limpio, imagenes)
        convertido = _de_html(limpio, con_imagenes=bool(imagenes))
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
    imagenes: list[tuple[Adjunto, bytes]] | None = None,
) -> str:
    """El correo entero como un documento Markdown con cabecera YAML."""
    cuerpo = cuerpo_a_markdown(correo, html, imagenes)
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
    if correo.copia:
        copiados = ", ".join(_yaml(d) for d in correo.copia)
        cabecera.append(f"copia: [{copiados}]")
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

    incrustadas = {a.nombre for a, _ in (imagenes or []) if a.content_id}
    sueltos = [a for a in correo.adjuntos if a.nombre not in incrustadas]
    if sueltos:
        partes.append("## Adjuntos")
        partes.append("")
        for i, adjunto in enumerate(sueltos):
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
    from .nombres import texto_a_nombre

    fecha, asunto = _fecha_y_asunto(correo, 80)
    # `texto_a_nombre` y no `nombre_seguro`: un asunto con "tasa/plazo" no
    # lleva una ruta dentro, y cortarlo por la barra se comía media frase.
    return texto_a_nombre(f"{fecha} {asunto}.md", f"{fecha} correo.md")


def nombre_de_carpeta_de_adjuntos(correo: Correo) -> str:
    """La carpeta donde van los adjuntos del correo, al lado del `.md`.

    Va **mucho más corta** que el nombre del `.md` a propósito: por debajo cuelga
    todavía el nombre de cada adjunto, y en Windows la ruta completa no puede
    pasar de 260 caracteres. Con el asunto entero es fácil pasarse, y entonces
    Outlook se niega a guardar con un error que no explica nada.
    """
    from .nombres import texto_a_nombre

    fecha, asunto = _fecha_y_asunto(correo, 30)
    return texto_a_nombre(f"{fecha} {asunto} adjuntos", f"{fecha} adjuntos")
