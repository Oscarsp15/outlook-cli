"""Medir una imagen por sus bytes.

Hace falta porque **el HTML no siempre dice cuánto mide**: muchos correos traen
las imágenes con un `max-width` y sin `width`/`height`, y ahí no hay forma de
distinguir el logo de una firma de una captura de pantalla. Los bytes sí lo
dicen.
"""
from __future__ import annotations

import struct

from buzon.imagenes import dimensiones


def png(ancho: int, alto: int) -> bytes:
    return b"\x89PNG\r\n\x1a\n" + b"\x00" * 8 + struct.pack(">II", ancho, alto)


def gif(ancho: int, alto: int) -> bytes:
    return b"GIF89a" + struct.pack("<HH", ancho, alto) + b"\x00" * 4


def jpeg(ancho: int, alto: int) -> bytes:
    # SOI, un bloque cualquiera, y el SOF0 que lleva las medidas.
    relleno = b"\xff\xe0" + struct.pack(">H", 16) + b"\x00" * 14
    sof = b"\xff\xc0" + struct.pack(">H", 17) + b"\x08" + struct.pack(">HH", alto, ancho)
    return b"\xff\xd8" + relleno + sof + b"\x00" * 6


class TestFormatos:
    def test_png(self) -> None:
        assert dimensiones(png(918, 469)) == (918, 469)

    def test_gif(self) -> None:
        assert dimensiones(gif(245, 85)) == (245, 85)

    def test_jpeg(self) -> None:
        assert dimensiones(jpeg(193, 86)) == (193, 86)

    def test_el_logo_y_la_captura_se_distinguen(self) -> None:
        # Es para lo que existe esto: 245x85 es un logo, 918x469 una captura.
        logo = dimensiones(png(245, 85))
        captura = dimensiones(png(918, 469))
        assert logo and captura
        assert logo[0] * logo[1] < 50_000 < captura[0] * captura[1]


class TestLoQueNoSeReconoce:
    def test_un_formato_desconocido_devuelve_none(self) -> None:
        # `None` es "no se sabe", y quien llama debe archivar la imagen igual:
        # mejor una de más que perderse una captura.
        assert dimensiones(b"esto no es una imagen") is None

    def test_un_archivo_cortado_no_revienta(self) -> None:
        assert dimensiones(png(100, 100)[:12]) is None

    def test_vacio_tampoco(self) -> None:
        assert dimensiones(b"") is None

    def test_un_jpeg_sin_bloque_de_medidas(self) -> None:
        assert dimensiones(b"\xff\xd8" + b"\x00" * 40) is None

    def test_medidas_en_cero_se_tratan_como_desconocidas(self) -> None:
        assert dimensiones(png(0, 0)) is None
