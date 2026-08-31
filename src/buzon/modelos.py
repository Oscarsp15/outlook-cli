"""Los objetos del dominio.

Son `frozen dataclasses` a propósito: una vez que un correo sale del adaptador,
nadie lo modifica. Y ninguno de ellos sabe que Outlook existe — eso es lo que
permite probar todo lo demás sin Outlook delante.
"""
from __future__ import annotations

import mimetypes
from dataclasses import dataclass, field
from datetime import datetime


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
