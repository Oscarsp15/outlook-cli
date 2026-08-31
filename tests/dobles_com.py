"""Un Outlook de mentira que imita el modelo de objetos de COM.

## Por qué esto existe

El adaptador tiene dos clases de código mezcladas: fontanería —pedirle cosas a
COM— y **decisiones** —descartar lo que no es un correo, sacar la dirección real
de un remitente interno, resolver una ruta de carpeta, cortar un recorrido
larguísimo—. Lo primero no se puede probar sin Outlook y tampoco hace falta. Lo
segundo son reglas, y una regla sin test es una regla que nadie ha comprobado.

Estos dobles imitan lo justo del modelo de objetos de Outlook para que el
adaptador funcione contra ellos sin enterarse: colecciones que empiezan en 1,
`GetFirst`/`GetNext`, `Class`, `PropertyAccessor`… Con eso, las decisiones se
prueban en cualquier máquina, sin Outlook.

## Lo que NO son

No son un simulador de Outlook. Si Outlook cambia de comportamiento, estos
dobles seguirán tan contentos. Por eso los tests que usan esto **no sustituyen**
a ejecutar el programa contra un buzón real: comprueban que nuestras reglas
hacen lo que creemos, no que Outlook sea como creemos.
"""
from __future__ import annotations

from datetime import datetime
from typing import Any

OL_MAIL = 43
OL_REUNION = 53
OL_AVISO = 46

PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


class PropertyAccessorFalso:
    """Imita `item.PropertyAccessor`, que es de donde sale el SMTP real."""

    def __init__(self, propiedades: dict[str, Any]) -> None:
        self._propiedades = propiedades

    def GetProperty(self, nombre: str) -> Any:  # noqa: N802 - así se llama en COM
        if nombre not in self._propiedades:
            # Outlook lanza cuando la propiedad no está en el elemento; el
            # adaptador tiene que sobrevivir a eso.
            raise RuntimeError(f"propiedad no encontrada: {nombre}")
        return self._propiedades[nombre]


class AdjuntoFalso:
    def __init__(self, nombre: str, tamano: int = 1024) -> None:
        self.FileName = nombre
        self.Size = tamano
        self.guardado_en: str | None = None

    def SaveAsFile(self, ruta: str) -> None:  # noqa: N802
        self.guardado_en = ruta
        with open(ruta, "wb") as f:
            f.write(b"contenido de mentira")


class ColeccionFalsa:
    """Colección de COM: empieza en 1, no en 0."""

    def __init__(self, elementos: list[Any]) -> None:
        self._elementos = elementos

    @property
    def Count(self) -> int:  # noqa: N802
        return len(self._elementos)

    def Item(self, i: int) -> Any:  # noqa: N802
        return self._elementos[i - 1]


class UsuarioExchangeFalso:
    def __init__(self, smtp: str | None) -> None:
        self._smtp = smtp

    @property
    def PrimarySmtpAddress(self) -> str:  # noqa: N802
        if not self._smtp:
            raise RuntimeError("no está en la libreta")
        return self._smtp


class RemitenteFalso:
    """Imita `item.Sender`, que es por donde se resuelve un remitente interno."""

    def __init__(self, smtp: str | None) -> None:
        self._smtp = smtp

    def GetExchangeUser(self) -> UsuarioExchangeFalso:  # noqa: N802
        if self._smtp is None:
            raise RuntimeError("no es un usuario de Exchange")
        return UsuarioExchangeFalso(self._smtp)


class CorreoFalso:
    def __init__(
        self,
        asunto: str = "asunto",
        remitente: str = "quien@ejemplo.pe",
        nombre: str = "Quien Sea",
        recibido: datetime | None = None,
        sin_leer: bool = False,
        clase: int = OL_MAIL,
        entry_id: str = "",
        adjuntos: list[AdjuntoFalso] | None = None,
        para: str = "yo@ejemplo.pe",
        cuerpo: str = "el cuerpo",
        smtp_real: str | None = None,
        smtp_libreta: str | None = None,
        copia: str = "",
        revienta_en: str | None = None,
    ) -> None:
        self.Class = clase
        self.Subject = asunto
        self.SenderEmailAddress = remitente
        self.SenderName = nombre
        self.ReceivedTime = recibido or datetime(2026, 8, 20, 10, 0)
        self.UnRead = sin_leer
        self.EntryID = entry_id or ("0" * 40 + f"{id(self):08x}")
        self.To = para
        self.CC = copia
        self.Body = cuerpo
        self.Attachments = ColeccionFalsa(adjuntos or [])
        self.PropertyAccessor = PropertyAccessorFalso(
            {PR_SMTP_ADDRESS: smtp_real} if smtp_real else {}
        )
        self.Parent = CarpetaFalsa("Bandeja de entrada")
        # `Sender.GetExchangeUser()` es el camino que sí funciona en los
        # correos enviados, donde la propiedad MAPI del SMTP no está.
        self.Sender = RemitenteFalso(smtp_libreta)
        # Para probar que un elemento ilegible no corta el listado entero.
        self._revienta_en = revienta_en

    def __getattribute__(self, nombre: str) -> Any:
        revienta = object.__getattribute__(self, "__dict__").get("_revienta_en")
        if revienta and nombre == revienta:
            raise RuntimeError(f"COM falló al leer {nombre}")
        return object.__getattribute__(self, nombre)


class ItemsFalsos:
    """Imita `Folder.Items`: `Restrict`, `Sort`, `GetFirst`/`GetNext`."""

    def __init__(self, correos: list[Any], admite_restrict: bool = True,
                 admite_sort: bool = True) -> None:
        self._correos = correos
        self._i = 0
        self.admite_restrict = admite_restrict
        self.admite_sort = admite_sort
        self.filtro_recibido: str | None = None
        self.ordenado_por: tuple[str, bool] | None = None

    @property
    def Count(self) -> int:  # noqa: N802
        return len(self._correos)

    def Item(self, i: int) -> Any:  # noqa: N802
        return self._correos[i - 1]

    def Restrict(self, filtro: str) -> ItemsFalsos:  # noqa: N802
        if not self.admite_restrict:
            raise RuntimeError("este almacén no admite Restrict")
        # No se interpreta el DASL: solo se apunta que llegó, para poder
        # comprobar que el adaptador lo construye y lo pasa.
        nuevo = ItemsFalsos(self._correos)
        nuevo.filtro_recibido = filtro
        return nuevo

    def Sort(self, campo: str, descendente: bool = False) -> None:  # noqa: N802
        if not self.admite_sort:
            raise RuntimeError("esta carpeta no se puede ordenar")
        self.ordenado_por = (campo, descendente)
        self._correos.sort(
            key=lambda c: getattr(c, "ReceivedTime", datetime.min),
            reverse=descendente,
        )

    def GetFirst(self) -> Any:  # noqa: N802
        self._i = 0
        return self.GetNext()

    def GetNext(self) -> Any:  # noqa: N802
        if self._i >= len(self._correos):
            return None
        elemento = self._correos[self._i]
        self._i += 1
        return elemento


class CarpetaFalsa:
    def __init__(
        self,
        nombre: str,
        correos: list[Any] | None = None,
        hijas: list[CarpetaFalsa] | None = None,
        sin_leer: int = 0,
        items_rotos: bool = False,
    ) -> None:
        self.Name = nombre
        self._items = ItemsFalsos(correos or [])
        self.Folders = ColeccionFalsa(hijas or [])
        self.UnReadItemCount = sin_leer
        self._items_rotos = items_rotos

    @property
    def Items(self) -> ItemsFalsos:  # noqa: N802
        if self._items_rotos:
            raise RuntimeError("carpeta sin sincronizar")
        return self._items


class AlmacenFalso:
    def __init__(self, raiz: CarpetaFalsa, entrada: CarpetaFalsa | None = None,
                 revienta: bool = False) -> None:
        self._raiz = raiz
        self._entrada = entrada or raiz
        self._revienta = revienta

    def GetRootFolder(self) -> CarpetaFalsa:  # noqa: N802
        if self._revienta:
            raise RuntimeError("buzón no disponible")
        return self._raiz

    def GetDefaultFolder(self, cual: int) -> CarpetaFalsa:  # noqa: N802
        if self._revienta:
            raise RuntimeError("buzón no disponible")
        return self._entrada


class CuentaFalsa:
    def __init__(self, nombre: str, smtp: str, almacen: AlmacenFalso | None = None):
        self.DisplayName = nombre
        self.SmtpAddress = smtp
        self.DeliveryStore = almacen or AlmacenFalso(CarpetaFalsa("Buzón"))


class NamespaceFalso:
    def __init__(self, cuentas: list[CuentaFalsa],
                 por_id: dict[str, Any] | None = None) -> None:
        self.Accounts = ColeccionFalsa(cuentas)
        self._por_id = por_id or {}

    def GetItemFromID(self, entry_id: str) -> Any:  # noqa: N802
        if entry_id not in self._por_id:
            raise RuntimeError("no existe ese identificador")
        return self._por_id[entry_id]


def adaptador_con(namespace: NamespaceFalso) -> Any:
    """Un `OutlookCOM` que habla con el Outlook de mentira.

    Funciona porque `_namespace()` devuelve `self._ns` si ya está puesto: no hace
    falta parchear nada del módulo.
    """
    from buzon.adaptadores.outlook_com import OutlookCOM

    adaptador = OutlookCOM()
    adaptador._ns = namespace
    return adaptador
