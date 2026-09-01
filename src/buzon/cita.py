"""Poner lo que escribe el usuario encima de la cita del correo original.

Cuando se responde a un correo, la cita —"El 30/08/2026, Fulano escribió…" y el
mensaje entero debajo— **no la arma este programa**: la arma Outlook, en
`Reply()`, `ReplyAll()` y `Forward()`, y lo hace con el formato, el idioma y las
preferencias del usuario. Reproducir eso a mano sería inventar un formato peor
que el que la gente espera ver.

Así que lo único que hay que resolver es dónde cae el texto nuevo. Y la
respuesta es siempre arriba: en un hilo de correo lo último escrito va primero,
y quien lo lee no debería tener que bajar hasta el final para encontrarlo.

Esto vive fuera de los adaptadores porque es lógica pura —dos cadenas entran,
una sale— y así se prueba sin Outlook delante, que es el mismo criterio por el
que `consulta.py` está fuera de `outlook_com.py`.
"""
from __future__ import annotations

import re

_APERTURA_DEL_CUERPO = re.compile(r"<body\b[^>]*>", re.IGNORECASE)


def anteponer_texto(citado: str, escrito: str) -> str:
    """El texto nuevo, una línea en blanco, y debajo la cita de Outlook.

    Si no hay cita —un correo nuevo, o un original vacío— no se dejan saltos de
    línea sueltos al final: un borrador que empieza con dos renglones en blanco
    se nota, y mal.
    """
    if not citado.strip():
        return escrito
    return f"{escrito}\n\n{citado}"


def anteponer_html(citado: str, escrito: str) -> str:
    """Lo mismo, pero metiendo el fragmento **dentro** del documento HTML.

    `HTMLBody` no es un trozo de HTML: es un documento entero, con su `<html>`,
    su `<head>` lleno de estilos de Word y su `<body>`. Concatenar el texto
    nuevo por delante lo deja fuera del documento, y ahí Outlook lo ignora o lo
    reordena —el resultado es un borrador al que le falta justo lo que se
    escribió—. Por eso se busca la apertura de `<body>` y se inserta detrás.

    Si lo que llega no parece un documento —Outlook puede devolver el cuerpo
    vacío cuando el original era texto plano— se antepone tal cual, que es lo
    peor que puede pasar y sigue siendo correcto.
    """
    if not citado.strip():
        return escrito
    apertura = _APERTURA_DEL_CUERPO.search(citado)
    if apertura is None:
        return escrito + citado
    corte = apertura.end()
    return citado[:corte] + escrito + citado[corte:]
