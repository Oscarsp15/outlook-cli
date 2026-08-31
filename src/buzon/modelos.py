"""Los objetos del dominio.

Son `frozen dataclasses` a propósito: una vez que un correo sale del adaptador,
nadie lo modifica. Y ninguno de ellos sabe que Outlook existe — eso es lo que
permite probar todo lo demás sin Outlook delante.
"""
from __future__ import annotations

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
    adjuntos: tuple[Adjunto, ...] = field(default=())
    cuerpo: str | None = None
    """`None` significa "no se pidió", no "está vacío". El cuerpo es caro de traer."""
    cuerpo_html: str | None = None
    """El cuerpo original en HTML. Solo se trae si se pide: pesa mucho más que
    el texto, y únicamente hace falta para exportar a Markdown."""

    @property
    def id_corto(self) -> str:
        return self.id[-8:] if len(self.id) > 8 else self.id
