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
        # Las respuestas que se han creado a partir de este correo. Outlook no
        # lleva esta cuenta; está aquí para que un test pueda mirar el elemento
        # que devolvió `Reply()` y comprobar qué se escribió dentro.
        self.respuestas: list[BorradorFalso] = []
        # Para probar que un elemento ilegible no corta el listado entero.
        self._revienta_en = revienta_en

    def __getattribute__(self, nombre: str) -> Any:
        revienta = object.__getattribute__(self, "__dict__").get("_revienta_en")
        if revienta and nombre == revienta:
            raise RuntimeError(f"COM falló al leer {nombre}")
        return object.__getattribute__(self, nombre)

    # -- lo que hace Outlook cuando se responde ---------------------------
    #
    # Las tres devuelven un elemento NUEVO y no tocan este. Es justo la razón
    # por la que el adaptador las usa en vez de armar la respuesta a mano: la
    # cita, los destinatarios del hilo y los adjuntos los pone Outlook.

    def Reply(self) -> BorradorFalso:  # noqa: N802
        return _respuesta_a(self, "RE: ", self.SenderEmailAddress)

    def ReplyAll(self) -> BorradorFalso:  # noqa: N802
        en_el_hilo = "; ".join(x for x in (self.SenderEmailAddress, self.To) if x)
        respuesta = _respuesta_a(self, "RE: ", en_el_hilo)
        respuesta.CC = self.CC  # responder a todos conserva la copia
        return respuesta

    def Forward(self) -> BorradorFalso:  # noqa: N802
        reenvio = _respuesta_a(self, "RV: ", "")  # el "Para" lo pone quien reenvía
        reenvio.Attachments = AdjuntosFalsos(
            [self.Attachments.Item(i) for i in range(1, self.Attachments.Count + 1)]
        )
        return reenvio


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
        self.creados: list[Any] = []
        self.al_crear: Any = None
        """Gancho para que un test estropee a proposito lo que se acaba
        de crear: un adjunto que Outlook rechaza, un Save que revienta."""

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

    def Add(self, clase: str) -> Any:  # noqa: N802
        """Crea un elemento **dentro** de esta carpeta, como hace Outlook.

        Es la diferencia que importa frente a `Application.CreateItem`, que
        siempre lo crea en el almacén por omisión. Se apunta lo creado para que
        un test pueda comprobar en qué carpeta acabó.

        `BorradorFalso` se define más abajo en este mismo módulo: para cuando
        alguien llama a `Add` ya existe.
        """
        item = BorradorFalso()
        item.clase_pedida = clase
        if self.al_crear is not None:
            self.al_crear(item)
        self.creados.append(item)
        return item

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
                 revienta: bool = False,
                 borradores: CarpetaFalsa | None = None,
                 sin_borradores: bool = False) -> None:
        self._raiz = raiz
        self._entrada = entrada or raiz
        self._revienta = revienta
        self.borradores = borradores or CarpetaFalsa('Borradores')
        self._sin_borradores = sin_borradores
        """`sin_borradores` imita los almacenes que no dejan pedir su
        carpeta: cuentas delegadas, archivos de datos montados a mano."""

    def GetRootFolder(self) -> CarpetaFalsa:  # noqa: N802
        if self._revienta:
            raise RuntimeError("buzón no disponible")
        return self._raiz

    def GetDefaultFolder(self, cual: int) -> CarpetaFalsa:  # noqa: N802
        if self._revienta:
            raise RuntimeError("buzón no disponible")
        if cual == 16:  # olFolderDrafts
            if self._sin_borradores:
                raise RuntimeError("esta cuenta no expone sus Borradores")
            return self.borradores
        return self._entrada


class CuentaFalsa:
    def __init__(self, nombre: str, smtp: str, almacen: AlmacenFalso | None = None):
        self.DisplayName = nombre
        self.SmtpAddress = smtp
        self.DeliveryStore = almacen or AlmacenFalso(CarpetaFalsa("Buzón"))


class NamespaceFalso:
    def __init__(self, cuentas: list[CuentaFalsa],
                 por_id: dict[str, Any] | None = None,
                 aplicacion: AplicacionFalsa | None = None) -> None:
        self.Accounts = ColeccionFalsa(cuentas)
        self._por_id = por_id or {}
        # `Namespace.Application` es de donde el redactor saca `CreateItem`.
        self.Application = aplicacion or AplicacionFalsa()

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


def redactor_con(namespace: NamespaceFalso) -> Any:
    """Un `RedactorOutlook` que habla con el Outlook de mentira.

    El mismo truco que `adaptador_con`, y por el mismo motivo: los dos
    adaptadores abren la sesión MAPI una sola vez y la guardan, así que basta
    con ponérsela ya hecha.
    """
    from buzon.adaptadores.outlook_borradores import RedactorOutlook

    redactor = RedactorOutlook()
    redactor._ns = namespace
    return redactor


# -- el lado que redacta -----------------------------------------------------
#
# Lo que sigue imita lo justo para que `outlook_borradores` funcione sin
# Outlook: `CreateItem` cuelga de la aplicación, `Reply`/`ReplyAll`/`Forward`
# devuelven un elemento NUEVO con la cita ya puesta, y `Save` es lo que le da
# un `EntryID` al borrador. Igual que arriba, no es un simulador: es lo justo
# para poder comprobar nuestras reglas.

OL_CORREO = 0
"""`olMailItem`, el argumento de `CreateItem`."""


class AdjuntosFalsos:
    """Imita `item.Attachments`, que además de leerse admite `Add`."""

    def __init__(self, elementos: list[AdjuntoFalso] | None = None) -> None:
        self._elementos = list(elementos or [])
        self.rutas_anadidas: list[str] = []
        self.revienta = False

    @property
    def Count(self) -> int:  # noqa: N802
        return len(self._elementos)

    def Item(self, i: int) -> AdjuntoFalso:  # noqa: N802
        return self._elementos[i - 1]

    def Add(self, ruta: str) -> AdjuntoFalso:  # noqa: N802
        if self.revienta:
            raise RuntimeError("el archivo está abierto en otro programa")
        self.rutas_anadidas.append(str(ruta))
        adjunto = AdjuntoFalso(str(ruta).replace("/", "\\").rsplit("\\", 1)[-1])
        self._elementos.append(adjunto)
        return adjunto


class BorradorFalso:
    """El `MailItem` nuevo que devuelven `CreateItem`, `Reply` y compañía.

    Hay dos detalles del original que sí se imitan porque el adaptador depende
    de ellos: **el `EntryID` no existe hasta después de `Save()`** —hasta ahí el
    elemento solo está en memoria— y `Send` **no se usa nunca**, así que aquí
    revienta a propósito: si algún día alguien lo llama, se entera un test antes
    que un destinatario.
    """

    def __init__(
        self,
        asunto: str = "",
        cuerpo: str = "",
        html: str = "",
        para: str = "",
        copia: str = "",
        adjuntos: list[AdjuntoFalso] | None = None,
        carpeta: str = "Borradores",
        entry_id: str = "",
        revienta_al_guardar: bool = False,
    ) -> None:
        self.Class = OL_MAIL
        self.Subject = asunto
        self.To = para
        self.CC = copia
        self.BCC = ""
        self.Body = cuerpo
        self.HTMLBody = html
        self.Attachments = AdjuntosFalsos(adjuntos)
        self.SendUsingAccount: Any = None
        self.Parent = CarpetaFalsa(carpeta)
        self.EntryID = ""
        self.guardado = False
        self._entry_id = entry_id or ("F" * 36 + f"{id(self):08X}")
        self._revienta_al_guardar = revienta_al_guardar

    def Save(self) -> None:  # noqa: N802
        if self._revienta_al_guardar:
            raise RuntimeError("el buzón no está disponible")
        self.guardado = True
        # Como en Outlook: el identificador aparece al guardar, no antes.
        self.EntryID = self._entry_id

    def Send(self) -> None:  # noqa: N802
        raise AssertionError(
            "Se llamó a Send(). Este programa no envía correo: si un test llega "
            "aquí, la garantía de outlook_borradores está rota."
        )

    def Delete(self) -> None:  # noqa: N802
        raise AssertionError("Se llamó a Delete(). Este programa no borra nada.")

    def Display(self) -> None:  # noqa: N802
        raise AssertionError("Se llamó a Display(). Eso marcaría el correo como leído.")


class AplicacionFalsa:
    """Imita `Namespace.Application`, que es de donde sale `CreateItem`."""

    def __init__(self) -> None:
        self.creados: list[BorradorFalso] = []

    def CreateItem(self, tipo: int) -> BorradorFalso:  # noqa: N802
        if tipo != OL_CORREO:
            raise RuntimeError(f"esto no sabe crear elementos de tipo {tipo}")
        nuevo = BorradorFalso()
        self.creados.append(nuevo)
        return nuevo


def _respuesta_a(original: CorreoFalso, prefijo: str, para: str) -> BorradorFalso:
    """La cita que arma Outlook, reducida a lo que se puede comprobar.

    Lo que importa del original no es el formato exacto —ese lo pone el Outlook
    de cada uno— sino que **venga algo citado**, para que el test pueda
    comprobar que el texto escrito queda encima y no en su lugar.
    """
    citado = (
        f"\r\n-----Mensaje original-----\r\n"
        f"De: {original.SenderName}\r\n"
        f"Asunto: {original.Subject}\r\n\r\n{original.Body}"
    )
    nueva = BorradorFalso(
        asunto=f"{prefijo}{original.Subject}",
        cuerpo=citado,
        html=f"<html><head></head><body><p>{citado}</p></body></html>",
        para=para,
    )
    original.respuestas.append(nueva)
    return nueva
