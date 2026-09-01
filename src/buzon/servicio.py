"""Los casos de uso, sin saber de dónde salen los correos ni cómo se pintan.

Recibe una `FuenteDeCorreo` por el constructor —inyección de dependencias a
secas— así que se puede probar entero contra `BuzonEnMemoria`.

## El recordatorio de identificadores

El identificador de un correo en Outlook es un `EntryID`: unos 140 caracteres
hexadecimales. Copiarlo a mano no es razonable, así que al listar se guardan los
últimos ocho de cada uno en un archivo, y `ver` y `adjuntos` aceptan esa forma
corta. Es la misma idea que los identificadores cortos de Git.

El archivo es un apunte de conveniencia, no un almacén: se pisa en cada
búsqueda, y si se pierde no pasa nada porque el identificador largo sigue
funcionando.

## Redactar, que es la parte que escribe

El redactor llega por separado y es **opcional**: un `Servicio` armado solo con
una fuente no puede crear borradores, y no porque se le prohíba sino porque le
falta la pieza. Ver `protocolo.py` para por qué son dos puertos y no uno.

Lo que sí pasa por aquí, y no por el adaptador, es **comprobar lo que se pide
antes de crear nada**: que haya cuerpo, que haya a quién escribir y que los
adjuntos existan y quepan. Son reglas, no fontanería de COM, así que se prueban
sin Outlook y valen igual para el adaptador que venga mañana.
"""
from __future__ import annotations

import json
import logging
import os
from collections.abc import Iterator
from dataclasses import replace
from pathlib import Path

from .consulta import Consulta
from .errores import (
    AdjuntoNoValido,
    BorradorInvalido,
    CorreoNoEncontrado,
    RedaccionNoDisponible,
    RutaDemasiadoLarga,
)
from .modelos import Adjunto, Borrador, Carpeta, Correo, Cuenta, Modo, Redaccion
from .nombres import LIMITE_RUTA
from .protocolo import FuenteDeCorreo, RedactorDeBorradores

log = logging.getLogger(__name__)

MAX_ADJUNTO = 20 * 1024 * 1024
"""Tope por adjunto, en bytes.

No pretende ser el límite del servidor de correo —ese lo pone cada empresa, y
suele ir de 10 a 25 MB por mensaje entero contando que un adjunto viaja en
base64 y ocupa un tercio más—. Es un freno de mano: lo que se ataja aquí es
teclear por error la ruta de una imagen de disco o de un volcado de base de
datos, que se pasaría minutos copiándose dentro de Outlook para acabar fallando.
Un archivo de 20 MB ya está por encima de lo que casi ningún servidor acepta,
así que quien llegue a este tope tiene un problema más grande que este mensaje,
y conviene que se lo digan aquí y con el nombre del archivo delante.
"""


def _revisar_adjunto(ruta: Path) -> Path:
    """Deja pasar solo lo que de verdad se puede adjuntar, y explica el resto.

    Los cuatro casos son los cuatro que aparecen de verdad al usar esto: la
    ruta mal escrita, la carpeta que alguien creyó que se podía adjuntar
    entera, el archivo que no va a pasar por el servidor de correo, y la ruta
    que se pasa de lo que la interfaz antigua de Windows admite.

    De ese último: aquí **no** vale `nombres.ajustar_a_la_ruta`, aunque el
    límite sea el mismo. Aquella recorta el nombre de un archivo que se va a
    *escribir*; este archivo ya existe y hay que *leerlo*, así que recortarle el
    nombre solo serviría para buscar uno que no está. Lo único honesto es
    decirlo y que el usuario lo mueva.
    """
    completa = ruta.expanduser()
    if not completa.exists():
        raise AdjuntoNoValido(
            f"No existe el archivo {ruta}.",
            sugerencia="Comprueba la ruta; si lleva espacios, ponla entre comillas.",
        )
    completa = completa.resolve()
    if not completa.is_file():
        raise AdjuntoNoValido(
            f"{ruta} no es un archivo.",
            sugerencia=(
                "Una carpeta no se adjunta tal cual: comprímela antes, o "
                "adjunta los archivos uno a uno."
            ),
        )
    if len(str(completa)) > LIMITE_RUTA:
        raise RutaDemasiadoLarga(
            f"La ruta de {completa.name!r} mide {len(str(completa))} caracteres y "
            f"Outlook no pasa de {LIMITE_RUTA}.",
            sugerencia="Copia el archivo a una carpeta más cerca de la raíz.",
        )
    try:
        tamano = completa.stat().st_size
    except OSError as exc:
        raise AdjuntoNoValido(
            f"No se puede leer {ruta}: {exc.strerror or exc}"
        ) from exc
    if tamano > MAX_ADJUNTO:
        raise AdjuntoNoValido(
            f"{completa.name} ocupa {tamano / 1048576:.1f} MB y el tope por "
            f"adjunto son {MAX_ADJUNTO // 1048576} MB.",
            sugerencia="Comprímelo, o súbelo a un sitio compartido y manda el enlace.",
        )
    return completa


def ruta_del_recordatorio() -> Path:
    """Dónde se apuntan los identificadores cortos de la última búsqueda."""
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_CACHE_HOME")
    raiz = Path(base) if base else Path.home() / ".cache"
    return raiz / "buzon" / "ultima-busqueda.json"


class Servicio:
    def __init__(
        self,
        fuente: FuenteDeCorreo,
        recordatorio: Path | None = None,
        redactor: RedactorDeBorradores | None = None,
    ) -> None:
        self._fuente = fuente
        self._recordatorio = recordatorio or ruta_del_recordatorio()
        self._redactor = redactor

    # -- consulta ---------------------------------------------------------

    def cuentas(self) -> list[Cuenta]:
        return self._fuente.cuentas()

    def carpetas(self, cuenta: str | None = None) -> list[Carpeta]:
        return self._fuente.carpetas(cuenta)

    def buscar(
        self,
        consulta: Consulta,
        cuenta: str | None = None,
        carpeta: str | None = None,
    ) -> list[Correo]:
        correos = list(self._fuente.buscar(consulta, cuenta, carpeta))
        self._apuntar(correos)
        return correos

    def flujo(
        self,
        consulta: Consulta,
        cuenta: str | None = None,
        carpeta: str | None = None,
    ) -> Iterator[Correo]:
        """Como `buscar`, pero sin acumular en memoria.

        Para exportar buzones grandes: no apunta identificadores cortos, porque
        el que exporta se queda con el identificador largo en el archivo.
        """
        return self._fuente.buscar(consulta, cuenta, carpeta)

    def obtener(
        self,
        referencia: str,
        con_cuerpo: bool = True,
        con_html: bool = False,
    ) -> Correo:
        """Acepta el identificador largo o el corto de la última búsqueda."""
        return self._fuente.obtener(
            self._resolver(referencia), con_cuerpo, con_html
        )

    def guardar_adjuntos(
        self,
        referencia: str,
        destino: Path,
        solo: tuple[int, ...] | None = None,
    ) -> list[Path]:
        return self._fuente.guardar_adjuntos(self._resolver(referencia), destino, solo)

    def leer_adjuntos(
        self,
        referencia: str,
        solo: tuple[int, ...] | None = None,
        max_bytes: int = 0,
    ) -> list[tuple[Adjunto, bytes]]:
        return self._fuente.leer_adjuntos(self._resolver(referencia), solo, max_bytes)

    # -- redacción --------------------------------------------------------

    def redactar(self, redaccion: Redaccion, cuenta: str | None = None) -> Borrador:
        """Deja un correo nuevo guardado en Borradores. No manda nada.

        Se exige al menos un destinatario. Outlook admite guardar un borrador
        sin nadie a quien escribir —para seguirlo mañana— pero desde una línea
        de comandos eso no se pide: es un `--para` que se quedó por el camino, y
        el borrador vacío aparecería en Outlook sin que nadie lo espere.
        """
        revisada = self._revisado(redaccion)
        if not revisada.tiene_destinatarios:
            raise BorradorInvalido(
                "No hay a quién escribir.",
                sugerencia="Pon al menos un destinatario: --para alguien@sitio.com",
            )
        borrador = self._el_redactor().redactar(revisada, cuenta)
        self._apuntar_uno(borrador)
        return borrador

    def responder(
        self,
        referencia: str,
        redaccion: Redaccion,
        modo: Modo = Modo.RESPONDER,
    ) -> Borrador:
        """Responde, responde a todos o reenvía. Acepta el identificador corto.

        Aquí no se comprueban destinatarios: los pone Outlook a partir del hilo,
        y comprobarlos antes significaría adivinar lo que va a hacer.
        """
        id_correo = self._resolver(referencia)
        borrador = self._el_redactor().responder(
            id_correo, self._revisado(redaccion), modo
        )
        self._apuntar_uno(borrador)
        return borrador

    def _el_redactor(self) -> RedactorDeBorradores:
        if self._redactor is None:
            raise RedaccionNoDisponible(
                "Este servicio se construyó solo para leer: no sabe redactar."
            )
        return self._redactor

    def _revisado(self, redaccion: Redaccion) -> Redaccion:
        """Comprueba lo que se pidió antes de que Outlook llegue a crear nada.

        El orden importa: si un adjunto no está, más vale saberlo ahora que
        después de haber dejado a medias un borrador que alguien tendrá que ir a
        borrar a mano.

        Devuelve una `Redaccion` nueva con las rutas ya resueltas, que es lo que
        el adaptador necesita: `Attachments.Add` no entiende ni ``~`` ni una
        ruta relativa al directorio desde el que se lanzó el comando.
        """
        if not redaccion.cuerpo.strip():
            raise BorradorInvalido(
                "El borrador no tiene cuerpo.",
                sugerencia=(
                    "Escríbelo con --cuerpo, sácalo de un archivo con --archivo, "
                    "o pásaselo por una tubería."
                ),
            )
        return replace(
            redaccion,
            adjuntos=tuple(_revisar_adjunto(r) for r in redaccion.adjuntos),
        )

    # -- identificadores cortos -------------------------------------------

    def _apuntar(self, correos: list[Correo]) -> None:
        """Guarda la equivalencia corto → largo de una búsqueda."""
        self._escribir_recordatorio({c.id_corto: c.id for c in correos})

    def _apuntar_uno(self, borrador: Borrador) -> None:
        """Apunta un borrador recién creado sin pisar la última búsqueda.

        Es lo que hace que ``buzon ver`` acepte el identificador corto que
        acaba de salir en la confirmación. Enseñar un identificador que el
        comando siguiente no sabe resolver es peor que no enseñar ninguno.
        """
        apuntes = self._leer_recordatorio()
        apuntes[borrador.id_corto] = borrador.id
        self._escribir_recordatorio(apuntes)

    def _escribir_recordatorio(self, datos: dict[str, str]) -> None:
        """Si falla, no importa: es comodidad, no un almacén."""
        try:
            self._recordatorio.parent.mkdir(parents=True, exist_ok=True)
            self._recordatorio.write_text(
                json.dumps(datos, indent=2), encoding="utf-8"
            )
        except OSError:
            # Un disco lleno o un permiso denegado no deben tumbar una búsqueda
            # que ya salió bien: lo único que se pierde es la comodidad.
            log.debug("No se pudo escribir el recordatorio", exc_info=True)

    def _leer_recordatorio(self) -> dict[str, str]:
        try:
            datos = json.loads(self._recordatorio.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
        # El archivo lo escribimos nosotros, pero está en disco y lo puede tocar
        # cualquiera: si no tiene la forma esperada se ignora en vez de reventar.
        if not isinstance(datos, dict):
            return {}
        return {str(k): str(v) for k, v in datos.items()}

    def _resolver(self, referencia: str) -> str:
        referencia = referencia.strip()
        if len(referencia) > 32:  # ya es un EntryID
            return referencia
        apuntes = self._leer_recordatorio()
        if referencia in apuntes:
            return apuntes[referencia]
        parciales = [
            largo for corto, largo in apuntes.items() if corto.startswith(referencia)
        ]
        if len(parciales) == 1:
            return parciales[0]
        if len(parciales) > 1:
            raise CorreoNoEncontrado(
                f"{referencia!r} coincide con {len(parciales)} correos de la "
                "última búsqueda. Escribe más caracteres."
            )
        raise CorreoNoEncontrado(
            f"{referencia!r} no está entre los resultados de la última búsqueda."
        )
