"""Convertir texto de fuera en nombres de archivo que se puedan escribir.

Vive aparte del adaptador porque es lógica pura y la usan dos sitios: los
adjuntos —cuyo nombre lo eligió quien mandó el correo— y los archivos `.md`
—cuyo nombre sale del asunto—. En los dos casos el texto viene de fuera y hay
que tratarlo como hostil.

Lo que se defiende:

* **Travesía de rutas.** Un nombre como ``..\\..\\Windows\\System32\\algo.dll``
  escribiría fuera de la carpeta pedida.
* **Nombres de dispositivo.** En Windows, abrir ``CON`` o ``NUL`` no crea un
  archivo: habla con un dispositivo.
* **Caracteres que el sistema de archivos no admite**, incluidos los de control.
"""
from __future__ import annotations

import ntpath
import re
from pathlib import Path

MAX_NOMBRE = 200

LIMITE_RUTA = 255
"""Cuánto puede medir una ruta completa, en caracteres.

Windows corta en 260 desde siempre. Las versiones recientes admiten rutas largas
si se activa una opción del registro, pero **la interfaz COM de Outlook sigue
usando la API antigua**: `SaveAsFile` falla con "la ruta de acceso no existe"
aunque la carpeta esté ahí. Se deja algo de margen por debajo de 260 para el
sufijo que puede añadir `sin_repetir`.
"""

MIN_TRONCO = 12
"""Lo mínimo que se deja del nombre al recortarlo, para que siga diciendo algo."""

_INVALIDOS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVADOS = frozenset({
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
})


def nombre_seguro(nombre: str, respaldo: str) -> str:
    """Deja el nombre en algo que se pueda escribir dentro de una carpeta.

    Devuelve `respaldo` si de lo que llega no queda nada aprovechable.
    """
    nombre = ntpath.basename(nombre.replace("/", "\\")).strip()
    nombre = _INVALIDOS.sub("_", nombre)
    nombre = nombre.strip(". ")
    if not nombre or set(nombre) <= {"."}:
        return respaldo
    if nombre.split(".")[0].upper() in _RESERVADOS:
        nombre = "_" + nombre
    return nombre[:MAX_NOMBRE]


def texto_a_nombre(texto: str, respaldo: str) -> str:
    """Convierte texto libre —un asunto— en algo usable como nombre de archivo.

    **No es lo mismo que `nombre_seguro`, y confundirlos cuesta datos.** Ahí el
    texto puede ser una ruta entera que alguien mandó con mala idea, así que se
    corta y se conserva solo la última parte. Aquí el texto es prosa: las barras
    son parte de lo que se quiere decir.

    El fallo que llevó a separarlas: el asunto

        T.4521 - NUEVO ESQUEMA DE FORMATO (R08) — Reporte 106 Ventas: precio/cantidad vacíos

    acabó en un archivo llamado ``cantidad vací.md``. La barra de ``precio/cantidad`` se
    leyó como separador de ruta y se tiró todo lo de delante — justo la parte que
    identificaba el correo.
    """
    texto = texto.replace("/", "-").replace("\\", "-")
    return nombre_seguro(texto, respaldo)


def ajustar_a_la_ruta(destino: Path, nombre: str) -> str:
    """Recorta el nombre para que ``destino/nombre`` no pase del límite.

    Se conserva la extensión, que es lo que decide con qué programa se abre el
    archivo; lo que se recorta es el tronco. Un asunto largo dentro de una
    carpeta honda es lo normal, no un caso raro: sin esto, guardar un adjunto
    falla con un error de COM que no dice nada.

    Lanza `RutaDemasiadoLarga` si ni recortando cabe, porque entonces el
    problema es la carpeta de destino y hay que decirlo.
    """
    from .errores import RutaDemasiadoLarga

    disponible = LIMITE_RUTA - len(str(destino)) - 1  # el separador
    if len(nombre) <= disponible:
        return nombre

    tronco, punto, ext = nombre.rpartition(".")
    if not punto:
        tronco, ext = nombre, ""
    sufijo = f".{ext}" if ext else ""

    if disponible - len(sufijo) < MIN_TRONCO:
        raise RutaDemasiadoLarga(
            f"La carpeta de destino es demasiado honda: quedan {max(disponible, 0)} "
            f"caracteres para el nombre del archivo y hacen falta al menos "
            f"{MIN_TRONCO + len(sufijo)}.",
            sugerencia="Guarda en una carpeta más cerca de la raíz, p. ej. C:\\correos.",
        )
    return tronco[: disponible - len(sufijo)].rstrip(" .") + sufijo


def sin_repetir(destino: Path, nombre: str) -> Path:
    """Le busca un hueco al archivo si ya hay otro con ese nombre.

    Pasa a menudo: un correo con varias capturas pegadas trae tres adjuntos
    llamados ``image.png``. Sin esto, se pisarían y solo quedaría el último.
    """
    ruta = destino / nombre
    if not ruta.exists():
        return ruta
    tronco, punto, ext = nombre.rpartition(".")
    base, sufijo = (tronco, f".{ext}") if punto else (nombre, "")
    for n in range(2, 1000):
        candidata = destino / f"{base} ({n}){sufijo}"
        if not candidata.exists():
            return candidata
    raise OSError(f"Demasiados archivos llamados {nombre!r} en {destino}")


def dentro_de(ruta: Path, carpeta: Path) -> bool:
    """Comprueba que la ruta final no se salga de la carpeta.

    Es la segunda barrera: `nombre_seguro` ya quitó los componentes de ruta,
    pero esto lo verifica sobre el resultado, que es lo que de verdad se va a
    escribir.
    """
    try:
        return ruta.resolve().is_relative_to(carpeta.resolve())
    except (OSError, ValueError):
        return False
