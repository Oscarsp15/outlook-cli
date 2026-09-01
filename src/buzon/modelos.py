"""Los objetos del dominio.

Son `frozen dataclasses` a propósito: una vez que un correo sale del adaptador,
nadie lo modifica. Y ninguno de ellos sabe que Outlook existe — eso es lo que
permite probar todo lo demás sin Outlook delante.
"""
from __future__ import annotations

import mimetypes
from dataclasses import dataclass, field
from datetime import datetime
from enum import StrEnum
from pathlib import Path


@dataclass(frozen=True, slots=True)
class Cuenta:
    nombre: str
    correo: str

    def __str__(self) -> str:
        return self.correo or self.nombre


@dataclass(frozen=True, slots=True)
class Carpeta:
    nombre: str
    ruta: str
    total: int
    no_leidos: int


@dataclass(frozen=True, slots=True)
class Adjunto:
    nombre: str
    tamano: int
    indice: int
    """Posición dentro del correo, empezando en 1 (así los numera Outlook)."""
    content_id: str = ""
    """El identificador con el que el cuerpo HTML lo referencia (``cid:...``).

    Lo tienen las imágenes pegadas dentro del mensaje, no los archivos que
    alguien adjuntó a mano. Es lo que permite volver a ponerlas en su sitio
    al exportar."""

    @property
    def es_imagen(self) -> bool:
        tipo, _ = mimetypes.guess_type(self.nombre)
        return bool(tipo and tipo.startswith("image/"))

    @property
    def tipo_mime(self) -> str:
        tipo, _ = mimetypes.guess_type(self.nombre)
        return tipo or "application/octet-stream"

    @property
    def incrustada(self) -> bool:
        """Si el cuerpo la referencia, o si es un archivo aparte."""
        return bool(self.content_id)


@dataclass(frozen=True, slots=True)
class Correo:
    id: str
    """El EntryID de Outlook. Estable mientras el correo no cambie de carpeta."""
    asunto: str
    remitente: str
    remitente_nombre: str
    destinatarios: tuple[str, ...]
    recibido: datetime | None
    leido: bool
    carpeta: str
    tiene_adjuntos: bool
    copia: tuple[str, ...] = field(default=())
    """Quién va en copia. Se separa de `destinatarios` porque no es lo mismo:
    a quien va dirigido el correo y a quien se le pone en copia son papeles
    distintos, y al archivar importa la diferencia.

    Va con valor por omisión y después de los campos obligatorios porque en un
    `dataclass` no puede ir uno con valor por omisión delante de uno sin él."""
    adjuntos: tuple[Adjunto, ...] = field(default=())
    cuerpo: str | None = None
    """`None` significa "no se pidió", no "está vacío". El cuerpo es caro de traer."""
    cuerpo_html: str | None = None
    """El cuerpo original en HTML. Solo se trae si se pide: pesa mucho más que
    el texto, y únicamente hace falta para exportar a Markdown."""

    @property
    def id_corto(self) -> str:
        return self.id[-8:] if len(self.id) > 8 else self.id


class Modo(StrEnum):
    """Las tres formas de responder a un correo que ya existe.

    Son tres y no una porque Outlook hace cosas distintas con cada una, y
    ninguna de las tres se puede imitar bien desde fuera: `Reply` contesta a
    quien escribió, `ReplyAll` conserva a todos los que estaban en el hilo
    —incluida la copia, que es donde está media empresa— y `Forward` se lleva
    los adjuntos y deja los destinatarios en blanco a propósito.
    """

    RESPONDER = "responder"
    A_TODOS = "a-todos"
    REENVIAR = "reenviar"


@dataclass(frozen=True, slots=True)
class Redaccion:
    """Lo que el usuario quiere escribir, antes de que Outlook lo toque.

    Es lo que cruza la frontera hacia el redactor, y va congelado como todo lo
    demás: el adaptador lee de aquí y no puede cambiar lo que se le pidió.

    `cuerpo` es lo único obligatorio, y no lleva valor por omisión a propósito:
    un borrador sin cuerpo es casi siempre una tubería vacía o un `--archivo`
    que no era lo que se pensaba, y vale más que falle al construirlo que
    aparezca un borrador en blanco en Outlook.

    Al responder, los destinatarios de aquí **se suman** a los que Outlook ya
    puso; no los sustituyen. Quien responde no quiere quitar gente del hilo sin
    haberlo dicho.
    """

    cuerpo: str
    es_html: bool = False
    """Si el cuerpo se pasa tal cual como HTML, o si es texto plano.

    Por omisión es texto: lo que se escribe en una terminal es texto, y meterlo
    como HTML convertiría un ``<`` de una ruta o de una comparación en una
    etiqueta a medio abrir."""
    asunto: str = ""
    para: tuple[str, ...] = ()
    copia: tuple[str, ...] = ()
    copia_oculta: tuple[str, ...] = ()
    adjuntos: tuple[Path, ...] = ()
    """Rutas de archivos locales. Se comprueban en el servicio, no aquí: un
    `dataclass` congelado describe una intención, y tocar el disco al construirlo
    haría que el modelo dependiera de que el archivo siga estando."""

    @property
    def tiene_destinatarios(self) -> bool:
        return bool(self.para or self.copia or self.copia_oculta)


@dataclass(frozen=True, slots=True)
class Borrador:
    """Un borrador que ya está guardado en Outlook. Nada más se ha hecho con él.

    Se devuelve para poder decirle al usuario dónde quedó y con qué
    identificador, que es lo que permite abrirlo después con ``buzon ver``. No
    lleva el cuerpo: ya está en Outlook, y repetirlo en la salida de la terminal
    solo sirve para tapar la confirmación.
    """

    id: str
    asunto: str
    destinatarios: tuple[str, ...]
    carpeta: str
    copia: tuple[str, ...] = ()
    copia_oculta: tuple[str, ...] = ()
    adjuntos: tuple[str, ...] = ()
    """Los nombres que quedaron adjuntos, no sus rutas de origen: es lo que se
    ve al abrir el borrador."""
    responde_a: str = ""
    """Identificador del correo del que salió, vacío si es un correo nuevo."""

    @property
    def id_corto(self) -> str:
        return self.id[-8:] if len(self.id) > 8 else self.id
