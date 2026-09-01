"""El único módulo que puede guardar algo en Outlook. Solo borradores.

## Por qué esto no está en `outlook_com`

Crear un borrador obliga a llamar a `Save()`, y `outlook_com` prometió no
llamar a `Save` — con un test que lo comprueba sobre el árbol sintáctico, no con
un comentario—. Meter aquella llamada allí habría convertido la única propiedad
dura de este programa en una promesa de palabra: "no envía, pero ahora escribe,
créeme".

La salida es partir la garantía en dos módulos, cada uno con su test:

* `outlook_com` sigue sin `Send`, `Delete`, `Save`, `Move`, `Copy` ni `Display`.
* este archivo puede `Save`, y sigue sin `Send`, `Delete`, `Move`, `Copy` ni
  `Display`.

Así, la pregunta "¿puede este programa mandar un correo?" se sigue respondiendo
leyendo dos tests, y no auditando el repositorio entero. El día que alguien
escriba `item.Send()` aquí, el test se pone rojo antes de que exista un commit.

La fontanería —arrancar COM, abrir MAPI, encontrar la cuenta— es la misma que la
del adaptador de lectura y está en `_comun`, no copiada.

## Las decisiones que hay dentro

**La cita la arma Outlook, no nosotros.** `Reply()`, `ReplyAll()` y `Forward()`
devuelven un elemento **nuevo** —el original no se toca— ya con los
destinatarios puestos, con los adjuntos en el caso de `Forward`, y con el
mensaje anterior citado con el formato y el idioma del Outlook del usuario.
Nuestro texto se antepone a eso (ver `cita.py`); nunca lo sustituye. Rehacer la
cita a mano habría significado inventar un formato peor que el que la gente
espera y perder el hilo de la conversación en el cliente de quien recibe.

**Sin `--html`, el borrador queda en texto plano.** Escribir en `Body` un
elemento cuyo cuerpo venía en HTML hace que Outlook lo convierta entero a texto,
cita incluida. Es coherente con lo que se pidió —texto es lo que se escribe en
una terminal— y es visible: se ve al abrir el borrador, antes de mandarlo. Con
`--html` se escribe en `HTMLBody` y el formato del original se conserva.

**Los destinatarios no se resuelven contra la libreta.** Existe
`Recipients.ResolveAll()`, y no se llama. Devuelve falso en cuanto uno solo de
los destinatarios no está en la libreta de direcciones, cosa que le pasa a
cualquier correo externo perfectamente válido; usarlo para fallar habría
convertido un caso normal en un error, y usarlo sin fallar no aporta nada. Un
destinatario mal escrito se ve al abrir el borrador, subrayado, antes de que
nadie le dé a Enviar — que es justo la ventaja de dejarlo en borradores.

**Nada se manda.** Todo termina en `Save()`. El borrador queda en la carpeta
Borradores de la cuenta, y quien decide si sale de ahí es una persona delante de
Outlook.
"""
from __future__ import annotations

import logging
import sys
from pathlib import Path
from typing import Any

from ..cita import anteponer_html, anteponer_texto
from ..errores import BorradorNoGuardado, CorreoNoEncontrado
from ..modelos import Borrador, Modo, Redaccion
from ._comun import buscar_cuenta, conectar, sesion_com, texto

log = logging.getLogger(__name__)

OL_CORREO = 0
"""`olMailItem`, lo que hay que pedirle a `CreateItem` para un correo."""

CLASE_CORREO = "IPM.Note"
"""La clase de mensaje que espera `Items.Add` para un correo normal.

`Items.Add` se nombra por clase de mensaje y `CreateItem` por número; son dos
formas de pedir lo mismo a dos objetos distintos."""

OL_BORRADORES = 16
"""`olFolderDrafts`, para pedírsela a `GetDefaultFolder` de un almacén."""

OL_MAIL = 43
"""`Class` de un MailItem. A una convocatoria de reunión no se le responde así."""


def _juntar(direcciones: tuple[str, ...]) -> str:
    """Outlook espera los destinatarios en un solo texto con punto y coma."""
    return "; ".join(direcciones)


def _sumar(ya_puestos: str, nuevos: tuple[str, ...]) -> str:
    """Añade destinatarios a los que Outlook ya puso, sin repetir ni quitar.

    Al responder, los que trae el elemento son los del hilo. Sustituirlos por
    los de la línea de comandos dejaría fuera a gente sin avisar, que es
    exactamente el fallo que nadie perdona en un correo.
    """
    vistos: dict[str, None] = {}
    for trozo in (*ya_puestos.split(";"), *nuevos):
        direccion = trozo.strip()
        if direccion and direccion.lower() not in {v.lower() for v in vistos}:
            vistos[direccion] = None
    return "; ".join(vistos)


class RedactorOutlook:
    """Crea borradores en el Outlook que ya está configurado en esta máquina."""

    def __init__(self) -> None:
        self._ns: Any = None

    def _namespace(self) -> Any:
        if self._ns is None:
            self._ns = conectar()
        return self._ns

    # -- redactar ---------------------------------------------------------

    def redactar(
        self,
        redaccion: Redaccion,
        cuenta: str | None = None,
    ) -> Borrador:
        with sesion_com():
            ns = self._namespace()
            # La cuenta se resuelve ANTES de crear nada: si el usuario se
            # equivocó al escribirla, vale más no dejarle un elemento suelto en
            # Outlook que luego tenga que ir a borrar a mano.
            cuenta_com = buscar_cuenta(ns, cuenta)
            item = self._correo_nuevo_en(cuenta_com)

            item.Subject = redaccion.asunto
            item.To = _juntar(redaccion.para)
            item.CC = _juntar(redaccion.copia)
            item.BCC = _juntar(redaccion.copia_oculta)
            self._escribir_cuerpo(item, redaccion, citado_texto="", citado_html="")
            try:
                item.SendUsingAccount = cuenta_com
            except Exception:  # noqa: BLE001 - hay perfiles donde no se deja fijar
                # Sin esto el borrador sale de la cuenta por omisión. Es peor
                # que acertar, pero mucho mejor que no dejar redactar.
                log.debug("No se pudo fijar la cuenta de envío", exc_info=True)

            adjuntados = self._adjuntar(item, redaccion.adjuntos)
            return self._guardar(item, adjuntados, responde_a="")

    def responder(
        self,
        id_correo: str,
        redaccion: Redaccion,
        modo: Modo = Modo.RESPONDER,
    ) -> Borrador:
        with sesion_com():
            ns = self._namespace()
            original = self._original(ns, id_correo)
            try:
                # Estas tres son las que construyen la cita y conservan el hilo.
                # Ninguna modifica el original: devuelven un elemento nuevo.
                if modo is Modo.REENVIAR:
                    item = original.Forward()
                elif modo is Modo.A_TODOS:
                    item = original.ReplyAll()
                else:
                    item = original.Reply()
            except Exception as exc:
                raise BorradorNoGuardado(
                    f"Outlook no pudo preparar la respuesta: {exc}"
                ) from exc

            if redaccion.asunto:
                item.Subject = redaccion.asunto
            item.To = _sumar(texto(getattr(item, "To", "")), redaccion.para)
            if redaccion.copia:
                item.CC = _sumar(texto(getattr(item, "CC", "")), redaccion.copia)
            if redaccion.copia_oculta:
                item.BCC = _sumar(texto(getattr(item, "BCC", "")), redaccion.copia_oculta)

            self._escribir_cuerpo(
                item,
                redaccion,
                citado_texto=texto(getattr(item, "Body", "")),
                citado_html=texto(getattr(item, "HTMLBody", "")),
            )
            adjuntados = self._adjuntar(item, redaccion.adjuntos)
            return self._guardar(item, adjuntados, responde_a=id_correo)

    # -- las piezas -------------------------------------------------------

    def _original(self, ns: Any, id_correo: str) -> Any:
        """El correo al que se responde, o un error que diga qué pasó.

        Los identificadores caducan: si el correo se movió de carpeta o se
        borró, `GetItemFromID` falla. Es el mismo mensaje que da `ver`, para que
        el usuario reconozca el problema en vez de leer un error de COM.
        """
        try:
            item = ns.GetItemFromID(id_correo)
        except Exception as exc:
            raise CorreoNoEncontrado(
                f"No hay ningún correo con el identificador {id_correo[-12:]!r}."
            ) from exc
        if getattr(item, "Class", None) != OL_MAIL:
            raise CorreoNoEncontrado(
                "Ese elemento no es un correo, así que no se le puede responder."
            )
        return item

    def _escribir_cuerpo(
        self,
        item: Any,
        redaccion: Redaccion,
        citado_texto: str,
        citado_html: str,
    ) -> None:
        """Pone el texto escrito encima de lo que Outlook hubiera dejado.

        Se escribe **una sola** de las dos propiedades: `Body` y `HTMLBody` son
        dos vistas del mismo cuerpo, y tocar las dos deja ganar a la última,
        que es una forma silenciosa de perder lo que se escribió.
        """
        if redaccion.es_html:
            item.HTMLBody = anteponer_html(citado_html, redaccion.cuerpo)
        else:
            item.Body = anteponer_texto(citado_texto, redaccion.cuerpo)

    def _adjuntar(self, item: Any, rutas: tuple[Path, ...]) -> tuple[str, ...]:
        """Adjunta los archivos. Ya vienen comprobados desde el servicio.

        Si Outlook rechaza uno se para aquí en vez de seguir: un borrador al que
        le falta justo el adjunto que importaba, y que además se guardó como si
        todo hubiera ido bien, es peor que no tener borrador.
        """
        puestos: list[str] = []
        for ruta in rutas:
            try:
                item.Attachments.Add(str(ruta))
            except Exception as exc:
                raise BorradorNoGuardado(
                    f"Outlook no pudo adjuntar {ruta.name!r}: {exc}",
                    sugerencia=(
                        "Comprueba que el archivo no esté abierto en otro "
                        "programa y que la ruta no sea de red."
                    ),
                ) from exc
            puestos.append(ruta.name)
        return tuple(puestos)

    def _correo_nuevo_en(self, cuenta_com: Any) -> Any:
        """Un correo vacío, creado **dentro** de los Borradores de esa cuenta.

        Aquí está la diferencia que cuesta un rato descubrir:
        `Application.CreateItem` crea el elemento en el **almacén por omisión**
        del perfil, siempre, sin que haya forma de decirle otro. Y
        `SendUsingAccount` no lo mueve: solo decide desde qué cuenta *saldría*
        si alguien lo enviara. Con las dos cosas juntas, quien pide
        ``--cuenta trabajo`` acaba con el borrador en los Borradores de la
        cuenta personal, que es justo donde no lo va a buscar.

        `Items.Add` sobre la carpeta destino, en cambio, lo crea ya en el
        almacén correcto. Se sigue fijando `SendUsingAccount` después, porque
        una cosa es dónde vive el borrador y otra desde dónde se enviaría.

        Si el almacén no deja pedir su carpeta —hay cuentas delegadas y archivos
        de datos donde no— se cae a `CreateItem` y se avisa, porque dejar el
        borrador en otra bandeja es peor que acertar, pero mucho mejor que no
        dejar redactar.
        """
        try:
            borradores = cuenta_com.DeliveryStore.GetDefaultFolder(OL_BORRADORES)
            return borradores.Items.Add(CLASE_CORREO)
        except Exception:  # noqa: BLE001 - COM no distingue "no existe" de "no puedo"
            log.debug("No se pudo abrir Borradores de la cuenta", exc_info=True)
            print(
                "aviso: no se pudo abrir la carpeta Borradores de esa cuenta; el "
                "borrador queda en la de la cuenta por omisión de Outlook.",
                file=sys.stderr,
            )
        try:
            return self._namespace().Application.CreateItem(OL_CORREO)
        except Exception as exc:
            raise BorradorNoGuardado(
                f"Outlook no pudo crear el correo: {exc}"
            ) from exc

    def _guardar(
        self,
        item: Any,
        adjuntos: tuple[str, ...],
        responde_a: str,
    ) -> Borrador:
        """La única escritura de todo el programa.

        `EntryID` no existe hasta después de `Save()`: hasta ese momento el
        elemento solo está en memoria. Por eso el `Borrador` se arma aquí y no
        antes.
        """
        try:
            item.Save()
        except Exception as exc:
            raise BorradorNoGuardado(
                f"Outlook no pudo guardar el borrador: {exc}"
            ) from exc

        try:
            carpeta = texto(item.Parent.Name)
        except Exception:  # noqa: BLE001 - la carpeta es informativa, no crítica
            log.debug("No se pudo leer la carpeta del borrador", exc_info=True)
            carpeta = "Borradores"

        return Borrador(
            id=texto(item.EntryID),
            asunto=texto(getattr(item, "Subject", "")),
            destinatarios=_partir(texto(getattr(item, "To", ""))),
            copia=_partir(texto(getattr(item, "CC", ""))),
            copia_oculta=_partir(texto(getattr(item, "BCC", ""))),
            carpeta=carpeta,
            adjuntos=adjuntos,
            responde_a=responde_a,
        )


def _partir(crudo: str) -> tuple[str, ...]:
    """Deshace el texto con punto y coma que devuelve Outlook."""
    return tuple(trozo.strip() for trozo in crudo.split(";") if trozo.strip())
