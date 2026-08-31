"""Preferencias, para no repetir las mismas opciones en cada llamada.

Orden de precedencia, de más fuerte a más débil:

1. lo que se pasa por la línea de comandos
2. el archivo que indique ``--config``
3. ``buzon.toml`` en el directorio actual
4. ``%LOCALAPPDATA%\\buzon\\buzon.toml``
5. los valores por omisión de este módulo

Es `tomllib` de la biblioteca estándar (Python 3.11+), así que no añade
dependencias.
"""
from __future__ import annotations

import os
import tomllib
from dataclasses import dataclass
from pathlib import Path

from .errores import ErrorDeConfiguracion

NOMBRE = "buzon.toml"


@dataclass(frozen=True, slots=True)
class Config:
    cuenta: str | None = None
    carpeta: str | None = None
    limite: int = 25

    @classmethod
    def por_omision(cls) -> Config:
        return cls()


def _candidatos(explicito: Path | None) -> list[Path]:
    if explicito:
        return [explicito]
    rutas = [Path.cwd() / NOMBRE]
    base = os.environ.get("LOCALAPPDATA")
    if base:
        rutas.append(Path(base) / "buzon" / NOMBRE)
    else:
        rutas.append(Path.home() / ".config" / "buzon" / NOMBRE)
    return rutas


def cargar(explicito: Path | None = None) -> Config:
    for ruta in _candidatos(explicito):
        if not ruta.is_file():
            continue
        try:
            with ruta.open("rb") as f:
                datos = tomllib.load(f)
        except tomllib.TOMLDecodeError as exc:
            raise ErrorDeConfiguracion(
                f"El archivo {ruta} no es un TOML válido: {exc}"
            ) from exc
        except OSError as exc:
            raise ErrorDeConfiguracion(f"No se pudo leer {ruta}: {exc}") from exc

        seccion = datos.get("buzon", datos)
        limite = seccion.get("limite", 25)
        if not isinstance(limite, int) or limite < 1:
            raise ErrorDeConfiguracion(
                f"En {ruta}, 'limite' tiene que ser un entero de 1 o más."
            )
        return Config(
            cuenta=seccion.get("cuenta"),
            carpeta=seccion.get("carpeta"),
            limite=limite,
        )

    if explicito:
        raise ErrorDeConfiguracion(f"No existe el archivo de configuración {explicito}")
    return Config.por_omision()
