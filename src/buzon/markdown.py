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

## Las bibliotecas de terceros son opcionales a propósito

Aquí se usan `bs4`, `lxml` y `html2text`, y **ninguna de las tres está entre las
dependencias obligatorias**: se importan dentro de las funciones y, si no están,
la exportación sale igual —peor, pero entera—. No se quiere que quien solo lista
correos cargue con un árbol de dependencias que solo hace falta para `buzon md`.

Eso deja **tres niveles de calidad de salida**, y conviene tenerlos delante
porque la diferencia entre el primero y el último es grande:

1. **Con las tres.** El HTML se limpia (tablas de maquetación, Wingdings, los
   inventos de Word) y se convierte con `html2text`: negritas, listas, enlaces,
   tablas y las imágenes embebidas. Es para lo que está pensado el comando.
2. **Sin `html2text`** (pero con `bs4`). Ya no hay conversor, así que se cae al
   **texto plano** del correo: se pierden negritas, listas, enlaces, tablas e
   imágenes, y queda el texto recompuesto lo mejor que se puede.
3. **Sin `bs4`.** Ni siquiera se puede limpiar el HTML: lo único que se hace es
   sustituir los espacios duros y los caracteres de ancho cero. Como sin `bs4`
   tampoco hay a quién darle ese HTML medio limpio, en la práctica se acaba
   también en el texto plano.

`lxml` es aparte: es solo el analizador rápido. Si falta, `bs4` trabaja con
`html.parser` de la biblioteca estándar y el resultado es el mismo nivel 1, así
que no se avisa de su ausencia —avisar de algo que no cambia el resultado es
enseñar al usuario a ignorar los avisos—.

Lo que sí se quiere es que el usuario **se entere**. Antes, faltando una de
ellas, el archivo salía notablemente peor sin decir nada y no había forma de
saber que faltaba algo. Ahora se avisa, y el aviso tiene tres decisiones detrás:

- **Por `sys.stderr`, nunca por la salida estándar.** En `buzon md ID > pase.md`
  la salida estándar *es* el archivo: un aviso ahí acabaría dentro del Markdown.
- **Una sola vez por biblioteca**, con la bandera de módulo `_AVISOS_DADOS`.
  Exportar una carpeta entera repetiría el mismo aviso por cada correo, y eso ya
  no es un aviso, es ruido. `olvidar_avisos()` la limpia, que es lo que
  necesitan los tests.
- **Escrito desde aquí y no por `warnings`.** El destinatario es una persona
  mirando la terminal, no un programa: `warnings` sale con el formato
  ``archivo:línea: Categoría``, que no le dice nada a quien solo quiere saber
  qué instalar. Emitirlo desde este módulo tiene además la ventaja de que la CLI
  no necesita enterarse de nada: quien degrada es quien avisa.
"""
from __future__ import annotations

import re
import sys
from datetime import datetime
from typing import Any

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

# Wingdings y Symbol no son alfabetos: son dibujos con forma de letra. Cuando
# alguien escribe una flecha en Outlook, lo que queda guardado es la letra `à`
# con la fuente Wingdings encima. Al quitar la fuente —que es lo que hace
# cualquier conversión a texto— la flecha se convierte en una `à` suelta:
#
#     Fecha Límite de conformidad ➔ Jueves 20    (lo que se ve en Outlook)
#     Fecha Límite de conformidad à Jueves 20    (lo que sale sin traducir)
#
# Solo están los que de verdad se usan en un correo de trabajo. Lo que no esté
# en la tabla se deja como venga: inventar equivalencias haría más daño.
WINGDINGS = {
    "J": "☺", "K": "😐", "L": "☹",
    "l": "●", "n": "■", "o": "□", "p": "❑", "u": "◆", "v": "❖",
    "§": "▪", "¨": "▫",
    "à": "➔",
    "ü": "✔", "û": "✗", "þ": "☑",
}

SYMBOL = {
    "®": "→", "¬": "←", "­": "↑", "¯": "↓",
    "Þ": "⇒", "Ü": "⇐",
    "·": "•",
}

FUENTES_DE_SIMBOLOS = {"wingdings": WINGDINGS, "symbol": SYMBOL}

AREA_DECORATIVA = 50_000
"""Por debajo de estos píxeles cuadrados, una imagen se considera adorno.

Medido sobre correos de verdad: los logos de firma rondan los 245x85 y 193x86
—unos 20.000— mientras que una captura de pantalla pegada en el cuerpo anda por
918x469, casi medio millón. Entre medias no hay casi nada, así que el corte
separa bien el logo de la firma del contenido de verdad.
"""


_AVISOS_DADOS: set[str] = set()
"""Bibliotecas por las que ya se avisó en esta ejecución. Ver la cabecera."""

COMO_INSTALAR = 'pip install "buzon[md]"'
"""La orden exacta que sube el nivel de salida. Un aviso sin esto es un lamento."""


def olvidar_avisos() -> None:
    """Vuelve a permitir los avisos que ya se dieron.

    En uso normal no hace falta llamarla: cada aviso se da una vez por ejecución
    y ahí acaba. Existe para los tests, que necesitan comprobar el mismo aviso
    varias veces dentro del mismo proceso.
    """
    _AVISOS_DADOS.clear()


def _avisar_de_lo_que_falta(biblioteca: str, se_pierde: str) -> None:
    """Dice por `stderr` qué falta, en qué nivel deja la salida y cómo subirlo.

    Va por el flujo de error y no por el de salida porque `buzon md ID > pase.md`
    es un uso previsto: ahí la salida estándar **es el archivo**, y un aviso
    escrito en ella acabaría dentro del Markdown, encima del bloque YAML.
    """
    if biblioteca in _AVISOS_DADOS:
        return
    _AVISOS_DADOS.add(biblioteca)
    print(
        f"aviso: falta «{biblioteca}»: {se_pierde}.\n"
        f"       se instala con  {COMO_INSTALAR}",
        file=sys.stderr,
    )


_parser_elegido: str | None = None
"""El analizador que se decidió usar, negociado una sola vez por proceso."""


def _mejor_parser() -> str:
    """El mejor analizador de HTML que haya instalado.

    `lxml` es el bueno —rápido y tolerante con el HTML roto que manda Outlook—,
    pero es una dependencia opcional, y estar `bs4` no significa estar `lxml`.

    Cuando falta, `BeautifulSoup(html, "lxml")` lanza `bs4.FeatureNotFound`, que
    **hereda de `ValueError`, no de `ImportError`**: por eso el ``except
    ImportError`` que envuelve al ``from bs4 import ...`` no la veía y el
    comando `md` se caía con un rastro de pila. Se prueba aquí, una sola vez, y
    se cae a `html.parser` de la biblioteca estándar, que siempre está.

    Se cae al analizador de la estándar y no al camino sin `bs4` porque no hay
    comparación: `html.parser` construye el mismo árbol y deja intacta toda la
    limpieza —tablas, Wingdings, párrafos de margen cero—, mientras que sin
    `bs4` no queda más que sustituir espacios duros. La diferencia entre los dos
    analizadores es la velocidad y la tolerancia al HTML mal cerrado; la
    diferencia entre limpiar y no limpiar es el archivo entero.

    La decisión se guarda: renegociarla en cada llamada sería repetir trabajo y,
    peor, dejaría abierto que dos llamadas de la misma exportación usaran
    analizadores distintos.
    """
    global _parser_elegido
    if _parser_elegido is not None:
        return _parser_elegido
    from bs4 import BeautifulSoup

    try:
        BeautifulSoup("", "lxml")
    except ValueError:
        # `bs4.FeatureNotFound` es lo que se está capturando. Se nombra a su
        # padre y no a ella para no depender de dónde la expone cada versión de
        # bs4 —en la 4.13 se mudó a `bs4.exceptions`, reexportada— y para no
        # tener que importar un nombre que quizá no exista solo para el except.
        _parser_elegido = "html.parser"
    else:
        _parser_elegido = "lxml"
    return _parser_elegido


def hacer_sopa(html: str) -> Any:
    """Una sopa de `bs4` con el mejor analizador disponible.

    Es el único sitio del módulo donde se construye un `BeautifulSoup`. Estaba
    repetido en tres funciones, y repetido significaba que arreglar el fallo del
    analizador que falta había que acordarse de arreglarlo tres veces.

    Lanza `ImportError` si no hay `bs4`; de eso se ocupa quien llama, que es
    quien sabe a qué degradar.
    """
    from bs4 import BeautifulSoup

    return BeautifulSoup(html, _mejor_parser())


def _traducir_simbolos(sopa: object) -> None:
    """Devuelve su significado a los caracteres escritos en Wingdings o Symbol.

    Se mira el `style` de cada elemento en busca de esas fuentes y se traduce el
    texto que tenga debajo. Sin esto, una flecha se archiva como una `à` suelta
    y la frase deja de querer decir lo que decía.
    """
    from bs4 import NavigableString

    for etiqueta in sopa.find_all(style=True):  # type: ignore[attr-defined]
        estilo = str(etiqueta.get("style", "")).lower()
        tabla = next(
            (t for nombre, t in FUENTES_DE_SIMBOLOS.items() if nombre in estilo), None
        )
        if tabla is None:
            continue
        for hijo in list(etiqueta.descendants):
            if isinstance(hijo, NavigableString):
                traducido = "".join(tabla.get(c, c) for c in str(hijo))
                if traducido != str(hijo):
                    hijo.replace_with(traducido)


ENFATIZADORAS = ["b", "strong", "i", "em", "u"]


def _sacar_espacios_de_enfasis(sopa: object) -> None:
    """Mueve fuera de ``<b>`` el espacio que quede pegado a sus bordes.

    Hay que hacerlo **aquí, sobre el HTML**, y no después sobre el Markdown, y
    esto costó rastrearlo: `html2text` tira ese espacio él mismo —porque
    ``**texto **`` no sería Markdown válido— y para cuando el texto llega a
    nuestras manos ya no está. Lo que llega es:

        <b>Fecha Límite de conformidad </b><b>➔ Jueves</b>
        →  **Fecha Límite de conformidad****➔ Jueves**     (el espacio, perdido)

    Sacándolo antes, `html2text` ve dos negritas separadas por un espacio de
    verdad, y no hay ni espacio perdido ni ``****`` que juntar:

        <b>Fecha Límite de conformidad</b> <b>➔ Jueves</b>
        →  **Fecha Límite de conformidad** **➔ Jueves**
    """
    from bs4 import NavigableString

    espacios = (" ", "\t", "\n", NBSP)
    for etiqueta in sopa.find_all(ENFATIZADORAS):  # type: ignore[attr-defined]
        textos = etiqueta.find_all(string=True)
        if not textos:
            continue
        if str(textos[-1]).endswith(espacios):
            textos[-1].replace_with(str(textos[-1]).rstrip("".join(espacios)))
            etiqueta.insert_after(NavigableString(" "))
        textos = etiqueta.find_all(string=True)  # cambió: hay que releerlos
        if textos and str(textos[0]).startswith(espacios):
            textos[0].replace_with(str(textos[0]).lstrip("".join(espacios)))
            etiqueta.insert_before(NavigableString(" "))


def _quitar_adornos(sopa: object) -> None:
    """Saca del cuerpo las imágenes que no son contenido.

    Los logos de firma, los iconos de redes sociales y los píxeles de rastreo no
    aportan nada al archivar un correo, y en cambio ensucian: aparecen pegados
    al nombre de quien firma y parten la línea.

    Se distinguen por el tamaño que el propio correo declara (ver
    `AREA_DECORATIVA`). Las que no declaran tamaño se dejan pasar: mejor una de
    más que perderse una captura.
    """
    for imagen in sopa.find_all("img"):  # type: ignore[attr-defined]
        try:
            ancho = int(str(imagen.get("width", "")).strip() or 0)
            alto = int(str(imagen.get("height", "")).strip() or 0)
        except ValueError:
            continue
        if ancho and alto and ancho * alto < AREA_DECORATIVA:
            imagen.decompose()

    # Quitar la imagen puede dejar el `<b>` que la envolvía sin nada dentro, y
    # eso sale como un `**` suelto al principio de la línea siguiente.
    for etiqueta in sopa.find_all(ENFATIZADORAS):  # type: ignore[attr-defined]
        if not etiqueta.get_text(strip=True) and not etiqueta.find("img"):
            etiqueta.decompose()


def _quitar_inventos_de_word(sopa: object) -> None:
    """Tira las etiquetas ``<o:p>`` que mete Word y no significan nada.

    Word las usa para marcar dónde acaba un párrafo suyo, y llegan a docenas por
    correo, casi siempre con un espacio duro dentro. El conversor las trata como
    párrafos de verdad, así que cada una añade una línea en blanco: el archivo
    acaba con el doble de saltos que el correo original.
    """
    for etiqueta in sopa.find_all(re.compile(r"^o:")):  # type: ignore[attr-defined]
        etiqueta.decompose()


_MEDIDA = re.compile(r"^-?([\d.]+)\s*[a-z%]*$")


def _es_cero(medida: str) -> bool:
    """Si una medida de CSS es cero a efectos prácticos.

    Word escribe cosas como ``0.0001pt``, que es cero con otro nombre.
    """
    encontrado = _MEDIDA.match(medida.strip())
    if not encontrado:
        return False
    try:
        return float(encontrado.group(1)) < 0.01
    except ValueError:
        return False


def _margenes_verticales(estilo: str) -> tuple[str, str] | None:
    """Saca el margen de arriba y el de abajo de un `style`, o `None` si no hay."""
    partes = {
        t.split(":", 1)[0].strip().lower(): t.split(":", 1)[1].strip()
        for t in estilo.split(";")
        if ":" in t
    }
    arriba = abajo = None

    if "margin" in partes:
        # La abreviatura de CSS: 1 valor es todo; 2, arriba/abajo y los lados;
        # 3, arriba, lados y abajo; 4, en el sentido de las agujas del reloj.
        valores = partes["margin"].split()
        if len(valores) == 1 or len(valores) == 2:
            arriba = abajo = valores[0]
        elif len(valores) == 3 or len(valores) >= 4:
            arriba, abajo = valores[0], valores[2]

    arriba = partes.get("margin-top", arriba)
    abajo = partes.get("margin-bottom", abajo)
    if arriba is None or abajo is None:
        return None
    return arriba, abajo


def _parrafos_pegados_a_lineas(sopa: object) -> None:
    """Convierte en líneas los párrafos que en Outlook no dejan hueco.

    Word y Outlook escriben **cada línea como un ``<p>`` propio**, con el margen
    a cero. En pantalla eso se ve como líneas seguidas; pero un conversor los
    trata como párrafos de verdad y mete una línea en blanco entre cada uno.

    El resultado era que una consulta SQL pegada en un correo salía así:

        select
        <línea en blanco>
        feccorte,feccortercc,
        <línea en blanco>
        count(*) as total,

    Imposible de copiar y pegar, y sobre todo: **no es lo que pone el correo**.
    Lo mismo le pasaba a las firmas y a las direcciones.

    Un párrafo con margen arriba y abajo a cero pasa a ser una línea con su
    salto. Los que sí tienen margen se quedan como párrafos, y los párrafos
    vacíos siguen dando la línea en blanco que les toca.
    """
    fabrica = hacer_sopa("")
    for parrafo in sopa.find_all("p"):  # type: ignore[attr-defined]
        margenes = _margenes_verticales(str(parrafo.get("style", "")))
        if margenes is None or not all(_es_cero(m) for m in margenes):
            continue
        parrafo.append(fabrica.new_tag("br"))
        parrafo.unwrap()


def _cuadrar_tabla(tabla: object) -> None:
    """Deja todas las filas con el mismo número de celdas.

    Markdown **no tiene celdas combinadas**. Si una fila declara menos columnas
    que las demás —porque la de arriba lleva un ``colspan``— la tabla sale mal
    formada y el visor **descarta las columnas de más**: en un correo de verdad,
    eso hacía desaparecer la columna "Ahora" entera.

    Se deshace el ``colspan`` en celdas vacías y se rellenan las filas cortas,
    que es lo más parecido a lo que se ve en Outlook.
    """
    vacia = hacer_sopa("<td></td>")

    for fila in tabla.find_all("tr"):  # type: ignore[attr-defined]
        for celda in fila.find_all(["td", "th"]):
            try:
                cuantas = int(str(celda.get("colspan", 1)))
            except ValueError:
                cuantas = 1
            if cuantas > 1:
                del celda["colspan"]
                for _ in range(cuantas - 1):
                    celda.insert_after(vacia.new_tag("td"))

    filas = tabla.find_all("tr")  # type: ignore[attr-defined]
    if not filas:
        return
    ancho = max(len(f.find_all(["td", "th"])) for f in filas)
    for fila in filas:
        faltan = ancho - len(fila.find_all(["td", "th"]))
        for _ in range(faltan):
            fila.append(vacia.new_tag("td"))


def _es_de_maquetacion(tabla: object) -> bool:
    """Distingue una tabla que ordena datos de una que solo coloca cosas.

    Dos señales, y las dos salieron de mirar correos de verdad:

    **Una sola columna** no es una tabla: es una caja con borde alrededor de un
    párrafo.

    **Sin bordes** tampoco. Una firma se maqueta con una tabla invisible —el
    logo en una celda, el nombre y el teléfono en otra— y convertirla a tabla de
    Markdown la deja ilegible, todo apelotonado en una fila. Las tablas de datos
    que escribe la gente en Outlook llevan borde, porque para eso las hacen.
    """
    # **Una celda de Markdown solo admite contenido de línea.** Ni tablas, ni
    # listas, ni varios párrafos: eso es una limitación del formato, no una
    # manía. `html2text` lo intenta igual y saca el separador `---|---` en mitad
    # de una línea, con columnas vacías por todas partes y la lista suelta
    # debajo. Deshacer la tabla deja el contenido entero y legible, que es lo
    # que se quería ver.
    for celda in tabla.find_all(["td", "th"]):  # type: ignore[attr-defined]
        if celda.find(["table", "ul", "ol"]):
            return True
        if len(celda.find_all(["p", "div"])) > 1:
            return True

    filas = tabla.find_all("tr")  # type: ignore[attr-defined]
    anchos = [len(f.find_all(["td", "th"])) for f in filas]
    if not anchos or max(anchos) <= 1:
        return True

    # Filas de anchos muy dispares tampoco son una tabla: es maquetación con
    # celdas combinadas por todos lados. Cuadrarlas a la más ancha llenaría el
    # archivo de columnas vacías.
    if max(anchos) > 2 * (sorted(anchos)[len(anchos) // 2] or 1):
        return True
    anchos = list(set(anchos))

    con_borde = str(tabla.get("border", "0")).strip() not in ("", "0") or any(  # type: ignore[attr-defined]
        "solid" in str(celda.get("style", "")).lower()
        for celda in tabla.find_all(["td", "th"])  # type: ignore[attr-defined]
    )
    if con_borde:
        return False

    # Sin bordes y con una imagen dentro: es una firma. Es la señal más fiable,
    # porque una tabla de datos no lleva el logo de la empresa en una celda.
    # Sin ella, una tabla sencilla de 2x2 sin estilos —que sí son datos— se
    # deshacía por parecerse; lo cazó su propio test.
    if tabla.find("img"):  # type: ignore[attr-defined]
        return True

    # Y el caso de la firma sin logo: pocas filas y muchas columnas es una fila
    # de datos de contacto, no una tabla. Una tabla de datos trae cabecera y
    # varias filas debajo.
    return len(filas) <= 2 and max(anchos) >= 4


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

    Sin `bs4` no hay árbol que recorrer y se cae al nivel 3 de la cabecera: se
    sustituyen los espacios y poco más. Se avisa, porque la diferencia se ve.
    """
    try:
        sopa = hacer_sopa(html)
    except ImportError:
        _avisar_de_lo_que_falta(
            "beautifulsoup4",
            "el HTML del correo se exporta sin limpiar, con las tablas de "
            "maquetación, los símbolos de Wingdings y los inventos de Word dentro",
        )
        # Sin bs4 se limpian igual los espacios, que es la mitad del problema.
        return html.replace("&nbsp;", " ").replace(NBSP, " ").translate(ANCHO_CERO)

    _quitar_inventos_de_word(sopa)
    _parrafos_pegados_a_lineas(sopa)
    _traducir_simbolos(sopa)
    _sacar_espacios_de_enfasis(sopa)

    # Las tablas se clasifican ANTES de quitar los logos: la presencia de una
    # imagen es justo lo que delata a la firma, y si se quita primero ya no hay
    # nada que mirar.
    for tabla in sopa.find_all("table"):
        # Deshacer una tabla se lleva por delante las que tenga dentro, así que
        # cuando el bucle llega a una anidada puede que ya no esté en el árbol.
        # Sin esta comprobación, `unwrap` lanza y se pierde el correo entero.
        if tabla.parent is None:
            continue
        if _es_de_maquetacion(tabla):
            for etiqueta in tabla.find_all(["table", "tbody", "thead", "tr", "td", "th"]):
                etiqueta.unwrap()
            tabla.unwrap()
        else:
            _cuadrar_tabla(tabla)

    _quitar_adornos(sopa)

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

    from .imagenes import dimensiones

    for adjunto, datos in adjuntos:
        if not adjunto.es_imagen or not adjunto.content_id:
            continue

        # Se mide la imagen de verdad, no la que declara la etiqueta. Muchos
        # correos traen las imágenes con un `max-width` y sin tamaño, y ahí no
        # hay forma de distinguir el logo de una firma de una captura: lo dicen
        # los bytes. Si no se reconoce el formato se deja pasar.
        medida = dimensiones(datos)
        if medida and medida[0] * medida[1] < AREA_DECORATIVA:
            continue

        codificada = base64.b64encode(datos).decode("ascii")
        uri = f"data:{_tipo_de_imagen(adjunto.nombre)};base64,{codificada}"
        # El `cid:` puede venir con o sin los <> que lleva en la cabecera MIME.
        cid = adjunto.content_id.strip("<>")
        for forma in (f"cid:{cid}", f"cid:&lt;{cid}&gt;"):
            html = html.replace(forma, uri)

    # Las que quedan apuntando a un `cid:` no se embebieron —son logos, o no se
    # pudieron leer— y ese identificador solo significa algo dentro de Outlook.
    # Dejarlas sería poner en el archivo un `![](cid:algo)` que nadie puede
    # abrir: mejor quitarlas.
    return _SIN_EMBEBER.sub("", html)


_SIN_EMBEBER = re.compile(r"<img[^>]*src\s*=\s*[\"']?cid:[^>]*>", re.IGNORECASE)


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

    Devolver `None` es lo que le dice a `cuerpo_a_markdown` que se caiga al
    texto plano —el nivel 2 de la cabecera—, y de eso se avisa: el usuario no
    tiene otra forma de saber por qué su archivo salió sin negritas ni tablas.
    """
    try:
        import html2text
    except ImportError:
        _avisar_de_lo_que_falta(
            "html2text",
            "el cuerpo se exporta desde el texto plano del correo y se pierden "
            "las negritas, las listas, los enlaces, las tablas y las imágenes",
        )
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
    texto = _ENFASIS_VACIO.sub(" ", texto)
    texto = _juntar_enfasis(texto)
    return _cerrar_enfasis_por_linea(texto)


def _cerrar_enfasis_por_linea(texto: str) -> str:
    """Cierra en su línea las negritas que se abren y cierran en líneas distintas.

    En HTML un ``<b>`` puede abarcar varios párrafos; en Markdown **no**: una
    negrita no cruza una línea en blanco. Lo que salía era:

        adjunto mi control de horas del **hasta el 24/08/2026
        <línea en blanco>
        ** Quedo atento a tus comentarios.

    Los asteriscos se veían literales en las dos líneas. Se cierra la negrita al
    acabar la línea y se tira el marcador huérfano que quedaba abajo.
    """
    salida: list[str] = []
    abierta = False
    for linea in texto.split("\n"):
        if abierta and "**" in linea:
            # El primer marcador de esta línea cerraba la negrita de arriba, que
            # ya se cerró en su sitio: sobra.
            linea = linea.replace("**", "", 1)
            abierta = False
        if linea.count("**") % 2:
            linea += "**"
            abierta = True
        salida.append(linea)
    return "\n".join(salida)


def _juntar_enfasis(texto: str) -> str:
    """Une dos negritas pegadas: ``**Resp****.****M****arco**`` → ``**Resp.Marco**``.

    Word parte una frase en negrita en varios `<span>` en cuanto cambia algo —el
    idioma, el resaltado, una corrección del corrector— y cada trozo sale con su
    propio par de marcadores. Al juntarlos queda ``****``, que en Markdown no es
    nada: ni cierra ni abre, y se queda escrito en medio del texto.

    Era lo que hacía leer ``Fecha Límite de conformidad****➔ Jueves 20``.
    """
    anterior = None
    # En bucle porque `******` todavía deja `**` tras la primera pasada.
    while texto != anterior:
        anterior = texto
        texto = texto.replace("****", "").replace("____", "")
    return texto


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
