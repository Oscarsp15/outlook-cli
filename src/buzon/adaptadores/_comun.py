"""La fontanería de COM que comparten los dos adaptadores de Outlook.

Existe por un motivo concreto. Hay dos adaptadores —`outlook_com`, que solo
lee, y `outlook_borradores`, que solo redacta— y los dos necesitan exactamente
lo mismo antes de poder hacer nada: arrancar COM en este hilo, abrir la sesión
MAPI del Outlook que ya está instalado y encontrar la cuenta de la que habla el
usuario. Copiar esas ochenta líneas en el segundo adaptador habría sido la forma
más rápida de que las dos copias dejaran de decir lo mismo: un mensaje de error
mejorado aquí y no allí, un `CoUninitialize` que falta en uno de los dos, una
cuenta que se resuelve sin distinguir mayúsculas al leer y sí al escribir. Así
que vive en un solo sitio.

**Aquí no se toca el buzón.** Es la parte que comparte el módulo que prometió no
escribir, y si apareciera un `Save` o un `Send` esa promesa se rompería por la
puerta de atrás sin que el test de `outlook_com` se enterara. Por eso
`tests/test_seguridad.py` recorre también este archivo.

Lo que sí se decide aquí, y conviene tenerlo escrito:

* **Sin Outlook no se sigue.** Si falta `pywin32` o si `Dispatch` no encuentra
  un Outlook clásico, se lanza `OutlookNoDisponible` con la instrucción de qué
  instalar. Es un error explicado, no un `ImportError` a medio camino.
* **Una cuenta que no existe se dice con las que sí hay.** El usuario escribe
  el correo de memoria y se equivoca en el dominio; enseñarle la lista es la
  diferencia entre arreglarlo en cinco segundos o abrir Outlook a mirar.
"""
from __future__ import annotations

import logging
from collections.abc import Iterator
from contextlib import contextmanager
from typing import Any

from ..errores import CuentaNoEncontrada, OutlookNoDisponible
from ..modelos import Cuenta

log = logging.getLogger(__name__)


def texto(valor: Any) -> str:
    """COM devuelve `None` por cualquier propiedad vacía."""
    return "" if valor is None else str(valor)


@contextmanager
def sesion_com() -> Iterator[None]:
    """Arranca y apaga COM para este hilo.

    `pywin32` suele arrancarlo solo, pero dejarlo explícito evita sorpresas si
    algún día esto se llama desde un hilo que no es el principal.
    """
    import pythoncom

    pythoncom.CoInitialize()
    try:
        yield
    finally:
        pythoncom.CoUninitialize()


def conectar() -> Any:
    """Abre la sesión MAPI del Outlook de esta máquina y devuelve su `Namespace`.

    No pide credenciales ni abre ventanas: usa el perfil que ya está
    configurado. Si Outlook está cerrado, COM lo arranca en segundo plano.

    Los dos fallos posibles se traducen a `OutlookNoDisponible` porque son el
    mismo problema visto por el usuario —"esto no habla con mi correo"— y la
    respuesta útil no es la excepción original sino qué hacer a continuación.
    """
    try:
        import win32com.client
    except ImportError as exc:  # pragma: no cover - depende del entorno
        raise OutlookNoDisponible(
            "Falta pywin32, que es lo que permite hablar con Outlook.",
            sugerencia="Instálalo con: pip install pywin32",
        ) from exc
    try:
        aplicacion = win32com.client.Dispatch("Outlook.Application")
        return aplicacion.GetNamespace("MAPI")
    except Exception as exc:
        raise OutlookNoDisponible(f"No se pudo abrir Outlook: {exc}") from exc


def listar_cuentas(ns: Any) -> list[Cuenta]:
    """Las cuentas del perfil, en el orden en que las tiene Outlook."""
    salida = []
    for i in range(1, ns.Accounts.Count + 1):
        cuenta = ns.Accounts.Item(i)
        salida.append(
            Cuenta(
                nombre=texto(cuenta.DisplayName),
                correo=texto(cuenta.SmtpAddress),
            )
        )
    return salida


def buscar_cuenta(ns: Any, cuenta: str | None) -> Any:
    """Encuentra la cuenta por correo o por nombre, sin distinguir mayúsculas.

    Sin nombre devuelve la primera, que es la que Outlook considera la de
    entrega por omisión. La comparación es laxa a propósito: la gente escribe
    "trabajo" o "Alvaro.Sotelo@Contoso.com.pe" y las dos formas tienen que valer.
    """
    if ns.Accounts.Count == 0:
        raise CuentaNoEncontrada("Outlook no tiene ninguna cuenta configurada.")
    if cuenta is None:
        return ns.Accounts.Item(1)
    aguja = cuenta.strip().lower()
    for i in range(1, ns.Accounts.Count + 1):
        actual = ns.Accounts.Item(i)
        if aguja in (
            texto(actual.SmtpAddress).lower(),
            texto(actual.DisplayName).lower(),
        ):
            return actual
    disponibles = ", ".join(str(c) for c in listar_cuentas(ns))
    raise CuentaNoEncontrada(
        f"No hay ninguna cuenta que coincida con {cuenta!r}. "
        f"Hay estas: {disponibles}"
    )
