"""El único módulo que habla con Outlook.

Todo lo raro de COM está encerrado aquí. Fuera de este archivo solo circulan
`dataclasses` del dominio, y por eso el resto del programa se puede probar sin
Outlook delante.

## Las trampas que resuelve este archivo

**Una carpeta no solo tiene correos.** También hay convocatorias de reunión,
avisos de entrega y notificaciones del sistema. Pedirle el remitente a uno de
esos revienta. Se filtra por `Class == 43`.

**El remitente interno no es un correo electrónico.** En Exchange,
`SenderEmailAddress` devuelve algo como
``/O=EXCHANGELABS/OU=.../CN=RECIPIENTS/CN=a1b2c3``. La dirección de verdad hay
que sacarla de `PropertyAccessor` con `PR_SMTP_ADDRESS`. Sin esto, todo correo
de un compañero se ve como un galimatías.

**Cada propiedad que se lee es un viaje de ida y vuelta.** Leer
``item.Subject`` dos veces cuesta el doble. Aquí cada una se lee una sola vez y
se copia a un `dataclass`.

**El cuerpo es carísimo.** Solo se pide cuando de verdad hace falta.

**El nombre de un adjunto lo escribió quien mandó el correo.** Un adjunto
llamado ``..\\..\\Windows\\System32\\algo.dll`` escaparía de la carpeta de
destino. Ver `_nombre_seguro` y la comprobación de contención al guardar.

## Solo lectura

Este adaptador no llama a `Send`, `Delete`, `Save`, `Move`, `Copy` ni
`Display`. Leer las propiedades de un correo —incluido el cuerpo— **no lo marca
como leído**; abrirlo con `Display` sí lo haría, y por eso no se usa.
"""
from __future__ import annotations

import logging
import ntpath
import re
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any

from ..consulta import Consulta, coincide, construir_filtro, necesita_cuerpo
from ..errores import (
    CarpetaNoEncontrada,
    CorreoNoEncontrado,
    CuentaNoEncontrada,
    OutlookNoDisponible,
)
from ..modelos import Adjunto, Carpeta, Correo, Cuenta

log = logging.getLogger(__name__)

OL_MAIL = 43
"""`Class` de un MailItem. Lo demás en una carpeta no es un correo."""

OL_CARPETA_ENTRADA = 6

PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

MAX_ESCANEO = 5000
"""Tope duro de correos a examinar en una búsqueda.

Existe para que una consulta sin filtros contra un buzón de años no se quede
colgada. Cuando se llega al tope se avisa por el log, no se falla en silencio.
"""

_INVALIDOS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_RESERVADOS = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def _nombre_seguro(nombre: str, respaldo: str) -> str:
    """Convierte el nombre que traía el adjunto en algo que se puede escribir.

    Quien mandó el correo eligió ese nombre, así que se trata como texto hostil:
    se quita cualquier componente de ruta, los caracteres que Windows no admite y
    los nombres de dispositivo reservados.
    """
    nombre = ntpath.basename(nombre.replace("/", "\\")).strip()
    nombre = _INVALIDOS.sub("_", nombre)
    nombre = nombre.strip(". ")
    if not nombre or set(nombre) <= {"."}:
        return respaldo
    tronco = nombre.split(".")[0].upper()
    if tronco in _RESERVADOS:
        nombre = "_" + nombre
    return nombre[:200]


def _sin_repetir(destino: Path, nombre: str) -> Path:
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


def _texto(valor: Any) -> str:
    """COM devuelve `None` por cualquier propiedad vacía."""
    return "" if valor is None else str(valor)


def _fecha(valor: Any) -> datetime | None:
    """Convierte la fecha de COM a una `datetime` ingenua en hora local.

    `pywin32` devuelve fechas con zona horaria. Se normalizan a hora local sin
    zona, que es como las muestra Outlook y como se comparan en los filtros.
    """
    if valor is None:
        return None
    try:
        fecha = datetime.fromtimestamp(valor.timestamp())
        return fecha.replace(tzinfo=None)
    except (AttributeError, OSError, ValueError, OverflowError):
        try:
            return datetime(
                valor.year, valor.month, valor.day,
                valor.hour, valor.minute, valor.second,
            )
        except Exception:  # noqa: BLE001
            log.debug("No se pudo leer una fecha de Outlook", exc_info=True)
            return None


@contextmanager
def _com() -> Iterator[None]:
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


class OutlookCOM:
    """Lee el perfil de Outlook que ya está configurado en esta máquina.

    No pide credenciales ni abre ventanas: usa la sesión MAPI del Outlook
    instalado. Si Outlook no está abierto, COM lo arranca en segundo plano.
    """

    def __init__(self) -> None:
        self._ns: Any = None

    # -- conexión ---------------------------------------------------------

    def _namespace(self) -> Any:
        if self._ns is not None:
            return self._ns
        try:
            import win32com.client
        except ImportError as exc:  # pragma: no cover - depende del entorno
            raise OutlookNoDisponible(
                "Falta pywin32, que es lo que permite hablar con Outlook.",
                sugerencia="Instálalo con: pip install pywin32",
            ) from exc
        try:
            app = win32com.client.Dispatch("Outlook.Application")
            self._ns = app.GetNamespace("MAPI")
        except Exception as exc:
            raise OutlookNoDisponible(
                f"No se pudo abrir Outlook: {exc}"
            ) from exc
        return self._ns

    # -- cuentas y carpetas ----------------------------------------------

    def cuentas(self) -> list[Cuenta]:
        ns = self._namespace()
        salida = []
        for i in range(1, ns.Accounts.Count + 1):
            cuenta = ns.Accounts.Item(i)
            salida.append(
                Cuenta(
                    nombre=_texto(cuenta.DisplayName),
                    correo=_texto(cuenta.SmtpAddress),
                )
            )
        return salida

    def _cuenta_com(self, cuenta: str | None) -> Any:
        """Encuentra la cuenta por correo o por nombre, sin distinguir mayúsculas."""
        ns = self._namespace()
        if ns.Accounts.Count == 0:
            raise CuentaNoEncontrada("Outlook no tiene ninguna cuenta configurada.")
        if cuenta is None:
            return ns.Accounts.Item(1)
        aguja = cuenta.strip().lower()
        for i in range(1, ns.Accounts.Count + 1):
            actual = ns.Accounts.Item(i)
            if aguja in (
                _texto(actual.SmtpAddress).lower(),
                _texto(actual.DisplayName).lower(),
            ):
                return actual
        disponibles = ", ".join(str(c) for c in self.cuentas())
        raise CuentaNoEncontrada(
            f"No hay ninguna cuenta que coincida con {cuenta!r}. "
            f"Hay estas: {disponibles}"
        )

    def _raiz(self, cuenta: str | None) -> Any:
        cuenta_com = self._cuenta_com(cuenta)
        try:
            return cuenta_com.DeliveryStore.GetRootFolder()
        except Exception as exc:
            raise CuentaNoEncontrada(
                f"La cuenta {cuenta_com.DisplayName!r} no tiene un buzón accesible: {exc}"
            ) from exc

    def _carpeta_com(self, cuenta: str | None, carpeta: str | None) -> Any:
        """Resuelve una ruta tipo ``Bandeja de entrada/Proyectos``.

        Sin ruta, la bandeja de entrada de la cuenta. La comparación no distingue
        mayúsculas, que es como la gente escribe los nombres de carpeta.
        """
        if not carpeta:
            cuenta_com = self._cuenta_com(cuenta)
            try:
                return cuenta_com.DeliveryStore.GetDefaultFolder(OL_CARPETA_ENTRADA)
            except Exception as exc:
                raise CarpetaNoEncontrada(
                    f"No se encontró la bandeja de entrada: {exc}"
                ) from exc

        actual = self._raiz(cuenta)
        recorrido: list[str] = []
        for tramo in [t for t in carpeta.replace("\\", "/").split("/") if t.strip()]:
            aguja = tramo.strip().lower()
            siguiente = None
            for i in range(1, actual.Folders.Count + 1):
                hija = actual.Folders.Item(i)
                if _texto(hija.Name).lower() == aguja:
                    siguiente = hija
                    break
            if siguiente is None:
                donde = "/".join(recorrido) or "la raíz de la cuenta"
                raise CarpetaNoEncontrada(
                    f"No hay ninguna carpeta {tramo!r} dentro de {donde}."
                )
            actual = siguiente
            recorrido.append(tramo)
        return actual

    def carpetas(self, cuenta: str | None = None) -> list[Carpeta]:
        salida: list[Carpeta] = []

        def recorrer(carpeta_com: Any, prefijo: str, hondura: int) -> None:
            if hondura > 8:  # los buzones con reglas raras pueden anidar mucho
                return
            for i in range(1, carpeta_com.Folders.Count + 1):
                hija = carpeta_com.Folders.Item(i)
                nombre = _texto(hija.Name)
                ruta = f"{prefijo}/{nombre}" if prefijo else nombre
                try:
                    total = hija.Items.Count
                    no_leidos = hija.UnReadItemCount
                except Exception:  # noqa: BLE001
                    total, no_leidos = 0, 0
                salida.append(Carpeta(nombre, ruta, total, no_leidos))
                recorrer(hija, ruta, hondura + 1)

        recorrer(self._raiz(cuenta), "", 0)
        return salida

    # -- lectura ----------------------------------------------------------

    def _smtp_del_remitente(self, item: Any, respaldo: str) -> str:
        """Saca la dirección real, incluso si el remitente es interno de Exchange.

        Los internos llegan como un identificador X.500 y no como un correo; la
        dirección de verdad está en una propiedad MAPI aparte.
        """
        if respaldo and not respaldo.startswith("/"):
            return respaldo
        try:
            smtp = item.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
            if smtp:
                return str(smtp)
        except Exception:  # noqa: BLE001
            log.debug("Sin PR_SMTP_ADDRESS; se deja la dirección original")
        return respaldo

    def _a_correo(self, item: Any, carpeta: str, con_cuerpo: bool) -> Correo:
        """Copia el elemento COM a un `dataclass`, leyendo cada cosa una sola vez."""
        remitente_bruto = _texto(getattr(item, "SenderEmailAddress", ""))
        adjuntos: list[Adjunto] = []
        tiene_adjuntos = False
        try:
            total = item.Attachments.Count
            tiene_adjuntos = total > 0
            for i in range(1, total + 1):
                a = item.Attachments.Item(i)
                adjuntos.append(
                    Adjunto(nombre=_texto(a.FileName), tamano=int(a.Size or 0), indice=i)
                )
        except Exception:  # noqa: BLE001
            log.debug("No se pudieron leer los adjuntos", exc_info=True)

        destinatarios: tuple[str, ...] = ()
        try:
            crudo = _texto(item.To)
            destinatarios = tuple(t.strip() for t in crudo.split(";") if t.strip())
        except Exception:  # noqa: BLE001
            pass

        return Correo(
            id=_texto(item.EntryID),
            asunto=_texto(item.Subject),
            remitente=self._smtp_del_remitente(item, remitente_bruto),
            remitente_nombre=_texto(getattr(item, "SenderName", "")),
            destinatarios=destinatarios,
            recibido=_fecha(getattr(item, "ReceivedTime", None)),
            leido=not bool(getattr(item, "UnRead", False)),
            carpeta=carpeta,
            tiene_adjuntos=tiene_adjuntos,
            adjuntos=tuple(adjuntos),
            cuerpo=_texto(item.Body) if con_cuerpo else None,
        )

    def buscar(
        self,
        consulta: Consulta,
        cuenta: str | None = None,
        carpeta: str | None = None,
    ) -> Iterator[Correo]:
        with _com():
            carpeta_com = self._carpeta_com(cuenta, carpeta)
            ruta = _texto(carpeta_com.Name)
            items = carpeta_com.Items

            filtro = construir_filtro(consulta)
            if filtro:
                try:
                    items = items.Restrict(filtro)
                except Exception as exc:  # noqa: BLE001
                    # Si Outlook rechaza el filtro se sigue sin él: más lento,
                    # pero el resultado es correcto porque `coincide()` repite
                    # la comprobación en Python.
                    log.warning("Outlook rechazó el filtro (%s); se filtra en Python", exc)

            try:
                items.Sort("[ReceivedTime]", True)
            except Exception:  # noqa: BLE001
                log.debug("No se pudo ordenar por fecha", exc_info=True)

            cuerpo = necesita_cuerpo(consulta)
            entregados = 0
            examinados = 0

            item = items.GetFirst()
            while item is not None and entregados < consulta.limite:
                examinados += 1
                if examinados > MAX_ESCANEO:
                    log.warning(
                        "Se llegó al tope de %d correos examinados; puede que "
                        "falten resultados. Acota con --desde o --carpeta.",
                        MAX_ESCANEO,
                    )
                    break
                try:
                    if getattr(item, "Class", None) == OL_MAIL:
                        correo = self._a_correo(item, ruta, cuerpo)
                        if coincide(
                            consulta,
                            correo.asunto,
                            correo.remitente,
                            correo.remitente_nombre,
                            correo.cuerpo,
                        ):
                            entregados += 1
                            yield correo
                except Exception:  # noqa: BLE001
                    log.debug("Se omitió un elemento ilegible", exc_info=True)
                item = items.GetNext()

    def obtener(self, id_correo: str, con_cuerpo: bool = True) -> Correo:
        with _com():
            ns = self._namespace()
            try:
                item = ns.GetItemFromID(id_correo)
            except Exception as exc:
                raise CorreoNoEncontrado(
                    f"No hay ningún correo con el identificador {id_correo[-12:]!r}."
                ) from exc
            if getattr(item, "Class", None) != OL_MAIL:
                raise CorreoNoEncontrado("Ese elemento no es un correo.")
            try:
                carpeta = _texto(item.Parent.Name)
            except Exception:  # noqa: BLE001
                carpeta = ""
            return self._a_correo(item, carpeta, con_cuerpo)

    def guardar_adjuntos(
        self,
        id_correo: str,
        destino: Path,
        solo: tuple[int, ...] | None = None,
    ) -> list[Path]:
        destino = destino.expanduser().resolve()
        destino.mkdir(parents=True, exist_ok=True)

        with _com():
            ns = self._namespace()
            try:
                item = ns.GetItemFromID(id_correo)
            except Exception as exc:
                raise CorreoNoEncontrado(
                    f"No hay ningún correo con el identificador {id_correo[-12:]!r}."
                ) from exc

            guardados: list[Path] = []
            for i in range(1, item.Attachments.Count + 1):
                if solo is not None and i not in solo:
                    continue
                adjunto = item.Attachments.Item(i)
                nombre = _nombre_seguro(_texto(adjunto.FileName), f"adjunto-{i}")
                ruta = _sin_repetir(destino, nombre)

                # Segunda barrera: aunque `_nombre_seguro` ya quitó las rutas, se
                # comprueba que el destino final siga dentro de la carpeta pedida.
                if not ruta.resolve().is_relative_to(destino):
                    raise ValueError(
                        f"El adjunto {adjunto.FileName!r} intentaba salirse de {destino}"
                    )

                adjunto.SaveAsFile(str(ruta))
                guardados.append(ruta)
            return guardados
