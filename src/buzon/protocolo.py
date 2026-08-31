"""La frontera entre "de dónde salen los correos" y todo lo demás.

Es la costura del proyecto. Hoy la implementa `adaptadores.outlook_com`; mañana
la puede implementar uno de Microsoft Graph sin tocar el servicio ni la CLI. Y
en los tests la implementa `adaptadores.memoria`, que es lo que permite probar
sin Outlook.

Es un `Protocol`, no una clase base: los adaptadores no heredan de nada: basta
con que tengan estos métodos.

**Ningún método escribe.** No hay `enviar`, `borrar`, ni `marcar_leido`, y no es
un olvido: es el contrato. Ver `tests/test_solo_lectura.py`.
"""
from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Protocol, runtime_checkable

from .consulta import Consulta
from .modelos import Adjunto, Carpeta, Correo, Cuenta


@runtime_checkable
class FuenteDeCorreo(Protocol):
    """Lo mínimo que tiene que saber hacer un origen de correos."""

    def cuentas(self) -> list[Cuenta]:
        ...

    def carpetas(self, cuenta: str | None = None) -> list[Carpeta]:
        ...

    def buscar(
        self,
        consulta: Consulta,
        cuenta: str | None = None,
        carpeta: str | None = None,
    ) -> Iterator[Correo]:
        """Devuelve los correos que cumplen la consulta, del más nuevo al más viejo.

        Es un iterador y no una lista para no cargar en memoria un buzón entero:
        quien consume decide cuándo parar.
        """
        ...

    def obtener(
        self,
        id_correo: str,
        con_cuerpo: bool = True,
        con_html: bool = False,
    ) -> Correo:
        ...

    def guardar_adjuntos(
        self,
        id_correo: str,
        destino: Path,
        solo: tuple[int, ...] | None = None,
    ) -> list[Path]:
        ...

    def leer_adjuntos(
        self,
        id_correo: str,
        solo: tuple[int, ...] | None = None,
        max_bytes: int = 0,
    ) -> list[tuple[Adjunto, bytes]]:
        """El contenido de los adjuntos, para poder embeberlos en vez de enlazarlos.

        Sigue siendo solo lectura: leer un adjunto no toca el correo.
        """
        ...
