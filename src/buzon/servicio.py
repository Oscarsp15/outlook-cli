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
"""
from __future__ import annotations

import json
import logging
import os
from collections.abc import Iterator
from pathlib import Path

from .consulta import Consulta
from .errores import CorreoNoEncontrado
from .modelos import Adjunto, Carpeta, Correo, Cuenta
from .protocolo import FuenteDeCorreo

log = logging.getLogger(__name__)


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
    ) -> None:
        self._fuente = fuente
        self._recordatorio = recordatorio or ruta_del_recordatorio()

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

    # -- identificadores cortos -------------------------------------------

    def _apuntar(self, correos: list[Correo]) -> None:
        """Guarda la equivalencia corto → largo. Si falla, no importa."""
        try:
            self._recordatorio.parent.mkdir(parents=True, exist_ok=True)
            datos = {c.id_corto: c.id for c in correos}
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
