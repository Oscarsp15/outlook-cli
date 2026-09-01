"""Un buzón de mentira, en memoria.

Existe para dos cosas:

1. **Probar sin Outlook.** Los tests corren en cualquier máquina, incluido un
   servidor de integración con Linux, porque nada aquí toca COM.
2. **Comprobar que la costura sirve.** Si este adaptador puede sustituir al de
   Outlook sin que el servicio ni la CLI se enteren, entonces el día que haga
   falta uno de Microsoft Graph tampoco habrá que tocarlas.

Hay dos clases porque hay dos puertos: `BuzonEnMemoria` implementa
`FuenteDeCorreo` y `RedactorEnMemoria` implementa `RedactorDeBorradores`. Un
test que solo lee no necesita construir el segundo, igual que en producción un
comando que solo lee no carga el adaptador que sabe escribir.
"""
from __future__ import annotations

import base64
from collections.abc import Iterator
from datetime import datetime
from pathlib import Path

from ..cita import anteponer_html, anteponer_texto
from ..consulta import Consulta, coincide
from ..errores import CorreoNoEncontrado
from ..modelos import Adjunto, Borrador, Carpeta, Correo, Cuenta, Modo, Redaccion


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

    def anadir(self, correo: Correo) -> None:
        """Mete un correo en el buzón después de haberlo construido.

        Lo usa `RedactorEnMemoria` para dejar el borrador donde la fuente lo
        encuentra, que es lo que pasa en Outlook: un borrador guardado es un
        elemento más del buzón y `buzon ver` lo abre como cualquier otro.
        """
        self._correos.append(correo)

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


class RedactorEnMemoria:
    """Implementa `RedactorDeBorradores` sin salir de la memoria.

    Imita de Outlook lo único que hace falta para probar las reglas de arriba:
    que `responder` construya la cita y conserve a quien estaba en el hilo, que
    `responder a todos` sume la copia, que `reenviar` se lleve los adjuntos y
    deje los destinatarios en blanco. **No** imita a Outlook: imita el contrato.

    Se le pasa el mismo `BuzonEnMemoria` que usa la fuente porque responder
    empieza por buscar el original, y así un identificador que no existe falla
    aquí igual que fallaría contra Outlook.

    Los borradores quedan en `self.borradores` y su cuerpo final en
    `self.cuerpos`, que es lo que permite comprobar desde un test que el texto
    escrito quedó **encima** de la cita y no en su lugar.
    """

    def __init__(
        self,
        buzon: BuzonEnMemoria | None = None,
        carpeta: str = "Borradores",
    ) -> None:
        self._buzon = buzon or BuzonEnMemoria()
        self._carpeta = carpeta
        self.borradores: list[Borrador] = []
        self.cuerpos: dict[str, str] = {}

    def redactar(
        self,
        redaccion: Redaccion,
        cuenta: str | None = None,
    ) -> Borrador:
        return self._guardar(
            asunto=redaccion.asunto,
            para=redaccion.para,
            copia=redaccion.copia,
            copia_oculta=redaccion.copia_oculta,
            adjuntos=tuple(r.name for r in redaccion.adjuntos),
            cuerpo=redaccion.cuerpo,
            responde_a="",
        )

    def responder(
        self,
        id_correo: str,
        redaccion: Redaccion,
        modo: Modo = Modo.RESPONDER,
    ) -> Borrador:
        # Igual que en Outlook: si el original no está, no hay a qué responder.
        original = self._buzon.obtener(id_correo, con_cuerpo=True)
        citado = self._citar(original)
        cuerpo = (
            anteponer_html(f"<html><body>{citado}</body></html>", redaccion.cuerpo)
            if redaccion.es_html
            else anteponer_texto(citado, redaccion.cuerpo)
        )
        if modo is Modo.REENVIAR:
            # Reenviar no hereda destinatarios —los pone quien reenvía— pero sí
            # los adjuntos del original.
            para = redaccion.para
            copia: tuple[str, ...] = redaccion.copia
            heredados = tuple(a.nombre for a in original.adjuntos)
            prefijo = "RV: "
        else:
            hilo: tuple[str, ...] = (original.remitente,)
            if modo is Modo.A_TODOS:
                hilo += original.destinatarios
                copia = _sin_repetir(original.copia + redaccion.copia)
            else:
                copia = redaccion.copia
            para = _sin_repetir(hilo + redaccion.para)
            heredados = ()
            prefijo = "RE: "
        asunto = redaccion.asunto or _con_prefijo(prefijo, original.asunto)
        return self._guardar(
            asunto=asunto,
            para=para,
            copia=copia,
            copia_oculta=redaccion.copia_oculta,
            adjuntos=heredados + tuple(r.name for r in redaccion.adjuntos),
            cuerpo=cuerpo,
            responde_a=original.id,
        )

    def _citar(self, original: Correo) -> str:
        """La cita, con la forma mínima que tiene la de Outlook."""
        return (
            f"-----Mensaje original-----\n"
            f"De: {original.remitente_nombre} <{original.remitente}>\n"
            f"Asunto: {original.asunto}\n\n"
            f"{original.cuerpo or ''}"
        )

    def _guardar(
        self,
        asunto: str,
        para: tuple[str, ...],
        copia: tuple[str, ...],
        copia_oculta: tuple[str, ...],
        adjuntos: tuple[str, ...],
        cuerpo: str,
        responde_a: str,
    ) -> Borrador:
        # Un identificador con la misma forma que los de Outlook: largo, y con
        # los últimos ocho caracteres distintos entre sí, que es de donde sale
        # el identificador corto.
        id_ = "0" * 36 + f"{len(self.borradores) + 1:08X}"
        borrador = Borrador(
            id=id_,
            asunto=asunto,
            destinatarios=para,
            copia=copia,
            copia_oculta=copia_oculta,
            carpeta=self._carpeta,
            adjuntos=adjuntos,
            responde_a=responde_a,
        )
        self.borradores.append(borrador)
        self.cuerpos[id_] = cuerpo
        # El borrador queda también en el buzón, como en Outlook: guardado es
        # un elemento más, y se puede abrir con su identificador.
        self._buzon.anadir(
            Correo(
                id=id_,
                asunto=asunto,
                remitente="",
                remitente_nombre="",
                destinatarios=para,
                copia=copia,
                recibido=None,
                leido=True,
                carpeta=self._carpeta,
                tiene_adjuntos=bool(adjuntos),
                cuerpo=cuerpo,
            )
        )
        return borrador


def _sin_repetir(direcciones: tuple[str, ...]) -> tuple[str, ...]:
    vistos: dict[str, None] = {}
    for direccion in direcciones:
        if direccion.strip():
            vistos.setdefault(direccion.strip(), None)
    return tuple(vistos)


def _con_prefijo(prefijo: str, asunto: str) -> str:
    """No se encadenan "RE: RE: RE:", que es como se ven los hilos largos."""
    return asunto if asunto.upper().startswith(prefijo.upper()) else prefijo + asunto
