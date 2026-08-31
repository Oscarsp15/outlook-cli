"""Medir una imagen sin abrirla con nada.

Existe porque **no se puede confiar en lo que declara el HTML**. Un correo trae
las imágenes de dos formas: unas con ``width`` y ``height`` en la etiqueta, y
otras solo con un ``max-width`` en el estilo, que no dice nada del tamaño real.
Con las segundas era imposible distinguir el logo de una firma de una captura de
pantalla, y el logo acababa metido en el archivo.

Los bytes sí lo dicen: los tres formatos que llegan por correo —PNG, GIF y
JPEG— llevan el tamaño en la cabecera. Leerlo es cuestión de unas pocas líneas y
evita depender de una biblioteca de imágenes para saber cuánto mide un archivo.
"""
from __future__ import annotations

import struct


def _png(datos: bytes) -> tuple[int, int] | None:
    if not datos.startswith(b"\x89PNG\r\n\x1a\n") or len(datos) < 24:
        return None
    ancho, alto = struct.unpack(">II", datos[16:24])
    return int(ancho), int(alto)


def _gif(datos: bytes) -> tuple[int, int] | None:
    if not datos.startswith((b"GIF87a", b"GIF89a")) or len(datos) < 10:
        return None
    ancho, alto = struct.unpack("<HH", datos[6:10])
    return int(ancho), int(alto)


def _jpeg(datos: bytes) -> tuple[int, int] | None:
    """El JPEG no lo dice al principio: hay que buscar el bloque que lo declara.

    El archivo es una ristra de bloques, cada uno con su marcador y su longitud.
    El tamaño está en los marcadores ``SOF`` —los que empiezan por ``0xC0``—,
    saltándose los tres que significan otra cosa.
    """
    if not datos.startswith(b"\xff\xd8"):
        return None
    i, total = 2, len(datos)
    while i + 9 < total:
        if datos[i] != 0xFF:
            i += 1
            continue
        marcador = datos[i + 1]
        if 0xC0 <= marcador <= 0xCF and marcador not in (0xC4, 0xC8, 0xCC):
            alto, ancho = struct.unpack(">HH", datos[i + 5:i + 9])
            return int(ancho), int(alto)
        if marcador in (0xD8, 0xD9) or 0xD0 <= marcador <= 0xD7:
            i += 2
            continue
        try:
            largo = struct.unpack(">H", datos[i + 2:i + 4])[0]
        except struct.error:
            return None
        if largo < 2:
            return None
        i += 2 + largo
    return None


def dimensiones(datos: bytes) -> tuple[int, int] | None:
    """El ancho y el alto de la imagen, o `None` si no se reconoce el formato.

    `None` significa "no se sabe", y quien llame debe tratarlo como tal: es
    mejor archivar una imagen de más que descartar una captura por no haber
    sabido medirla.
    """
    for leer in (_png, _gif, _jpeg):
        medida = leer(datos)
        if medida and all(medida):
            return medida
    return None
