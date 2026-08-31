"""Un buzón de mentira, en memoria.

Existe para dos cosas:

1. **Probar sin Outlook.** Los tests corren en cualquier máquina, incluido un
   servidor de integración con Linux, porque nada aquí toca COM.
2. **Comprobar que la costura sirve.** Si este adaptador puede sustituir al de
   Outlook sin que el servicio ni la CLI se enteren, entonces el día que haga
   falta uno de Microsoft Graph tampoco habrá que tocarlas.
"""
from __future__ import annotations

import base64
from collections.abc import Iterator
from datetime import datetime
from pathlib import Path

from ..consulta import Consulta, coincide
from ..errores import CorreoNoEncontrado
from ..modelos import Adjunto, Carpeta, Correo, Cuenta


class BuzonEnMemoria:
    """Implementa `FuenteDeCorreo` con una lista de correos dada."""

    def __init__(
        self,
        correos: list[Correo] | None = None,
        cuentas: list[Cuenta] | None = None,
        carpetas: list[Carpeta] | None = None,
    ) -> None:
        self._correos = list(correos or [])
        self._cuentas = list(cuentas or [Cuenta("Pruebas", "pruebas@ejemplo.pe")])
        self._carpetas = list(
            carpetas or [Carpeta("Bandeja de entrada", "Bandeja de entrada", 0, 0)]
        )

    def cuentas(self) -> list[Cuenta]:
        return list(self._cuentas)

    def carpetas(self, cuenta: str | None = None) -> list[Carpeta]:
        return list(self._carpetas)

    def buscar(
        self,
        consulta: Consulta,
        cuenta: str | None = None,
        carpeta: str | None = None,
    ) -> Iterator[Correo]:
        # Se repite el orden y los filtros del adaptador real para que los tests
        # del servicio comprueben el mismo comportamiento.
        candidatos = sorted(
            self._correos,
            key=lambda c: c.recibido or datetime.min,
            reverse=True,
        )
        entregados = 0
        for correo in candidatos:
            if entregados >= consulta.limite:
                return
            if carpeta and correo.carpeta.lower() != carpeta.lower():
                continue
            if consulta.solo_no_leidos and correo.leido:
                continue
            if consulta.desde and correo.recibido and correo.recibido < consulta.desde:
                continue
            if consulta.hasta and correo.recibido and correo.recibido > consulta.hasta:
                continue
            if not coincide(
                consulta,
                correo.asunto,
                correo.remitente,
                correo.remitente_nombre,
                correo.cuerpo,
            ):
                continue
            entregados += 1
            yield correo

    def obtener(
        self,
        id_correo: str,
        con_cuerpo: bool = True,
        con_html: bool = False,
    ) -> Correo:
        for correo in self._correos:
            if correo.id == id_correo or correo.id_corto == id_correo:
                return correo
        raise CorreoNoEncontrado(
            f"No hay ningún correo con el identificador {id_correo!r}."
        )

    def guardar_adjuntos(
        self,
        id_correo: str,
        destino: Path,
        solo: tuple[int, ...] | None = None,
    ) -> list[Path]:
        correo = self.obtener(id_correo, con_cuerpo=False)
        destino.mkdir(parents=True, exist_ok=True)
        guardados = []
        for adjunto in correo.adjuntos:
            if solo is not None and adjunto.indice not in solo:
                continue
            ruta = destino / adjunto.nombre
            ruta.write_bytes(b"")
            guardados.append(ruta)
        return guardados

    def leer_adjuntos(
        self,
        id_correo: str,
        solo: tuple[int, ...] | None = None,
        max_bytes: int = 0,
    ) -> list[tuple[Adjunto, bytes]]:
        correo = self.obtener(id_correo, con_cuerpo=False)
        salida = []
        for adjunto in correo.adjuntos:
            if solo is not None and adjunto.indice not in solo:
                continue
            if max_bytes and adjunto.tamano > max_bytes:
                continue
            # Un PNG de 1x1 transparente: lo mínimo que un visor acepta como imagen.
            datos = base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAj"
                "CB0C8AAAAASUVORK5CYII="
            ) if adjunto.es_imagen else b"contenido de mentira"
            salida.append((adjunto, datos))
        return salida
