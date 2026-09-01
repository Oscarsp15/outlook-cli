"""Los errores que este programa sabe explicar.

Todos heredan de `ErrorDeBuzon`, y la CLI los atrapa para mostrar el mensaje sin
volcar un `traceback` encima. Cualquier otra excepción **sí** sale entera: si no
la previmos, se quiere ver dónde reventó.
"""
from __future__ import annotations


class ErrorDeBuzon(Exception):
    """Base de todo lo que sabemos contar en una línea."""

    sugerencia: str | None = None

    def __init__(self, mensaje: str, sugerencia: str | None = None) -> None:
        super().__init__(mensaje)
        if sugerencia is not None:
            self.sugerencia = sugerencia


class OutlookNoDisponible(ErrorDeBuzon):
    sugerencia = (
        "Abre Outlook de escritorio una vez y vuelve a intentar. El Outlook "
        "nuevo de Windows (el de la Store) no sirve: hace falta el clásico."
    )


class CuentaNoEncontrada(ErrorDeBuzon):
    sugerencia = "Mira las cuentas disponibles con: buzon cuentas"


class CarpetaNoEncontrada(ErrorDeBuzon):
    sugerencia = "Mira el árbol de carpetas con: buzon carpetas"


class CorreoNoEncontrado(ErrorDeBuzon):
    sugerencia = (
        "Los identificadores cortos salen de la última búsqueda. Si listaste "
        "otra cosa desde entonces, vuelve a buscar."
    )


class ConsultaInvalida(ErrorDeBuzon):
    pass


class ErrorDeConfiguracion(ErrorDeBuzon):
    pass


class RedaccionNoDisponible(ErrorDeBuzon):
    """Se pidió un borrador a un `Servicio` que se armó solo para leer."""

    sugerencia = (
        "Es un fallo de montaje, no algo que puedas arreglar desde la línea de "
        "comandos: el servicio se construyó sin un RedactorDeBorradores."
    )


class BorradorInvalido(ErrorDeBuzon):
    """Lo que se pidió redactar no llega a ser un borrador."""


class AdjuntoNoValido(ErrorDeBuzon):
    """El archivo a adjuntar no sirve: no está, no es un archivo, o pesa demasiado."""

    sugerencia = "Comprueba la ruta con: dir <ruta>"


class BorradorNoGuardado(ErrorDeBuzon):
    """Outlook aceptó el borrador pero no pudo dejarlo guardado."""

    sugerencia = (
        "Comprueba que Outlook sigue abierto y que la cuenta tiene el buzón "
        "sincronizado. Si acabas de cerrarlo, ábrelo y repite el comando."
    )


class RutaDemasiadoLarga(ErrorDeBuzon):
    sugerencia = (
        "Windows corta las rutas en 260 caracteres y la interfaz de Outlook "
        "no admite más. Guarda en una carpeta más cerca de la raíz."
    )
