"""La frontera entre "de dónde salen los correos" y todo lo demás.

Es la costura del proyecto. Hoy la implementa `adaptadores.outlook_com`; mañana
la puede implementar uno de Microsoft Graph sin tocar el servicio ni la CLI. Y
en los tests la implementa `adaptadores.memoria`, que es lo que permite probar
sin Outlook.

Son `Protocol`, no clases base: los adaptadores no heredan de nada: basta con
que tengan estos métodos.

## Por qué hay dos puertos y no uno

`FuenteDeCorreo` **no escribe**. No tiene `enviar`, ni `borrar`, ni
`marcar_leido`, y no es un olvido: es el contrato, y hay un test que lo
comprueba (`tests/test_seguridad.py`).

Redactar un borrador sí escribe: exige llamar a `Save()` en Outlook. La salida
fácil habría sido añadirle un método `redactar` a `FuenteDeCorreo`, y habría
sido la equivocada, porque la garantía de "esto no toca tu buzón" es la única
propiedad de este programa que se sostiene sola. Con un solo puerto, cualquier
implementación de la fuente pasaría a poder escribir, y el módulo que solo lee
tendría que llevar dentro el código que guarda.

Con dos puertos, la garantía se parte en dos y las dos siguen siendo
comprobables:

* `FuenteDeCorreo` no tiene ni un método que escriba, y `outlook_com` no llama
  a `Send`, `Delete`, `Save`, `Move`, `Copy` ni `Display`.
* `RedactorDeBorradores` solo sabe dejar un borrador guardado, y
  `outlook_borradores` —el único módulo que puede llamar a `Save`— sigue sin
  poder llamar a `Send`, `Delete`, `Move`, `Copy` ni `Display`.

Y hay una consecuencia práctica que sale gratis: el redactor es **opcional**.
Un `Servicio` construido solo con una fuente no puede crear borradores aunque
alguien se lo pida — no le falta el permiso, le falta la pieza. La CLI carga el
adaptador que escribe solo en los dos comandos que redactan; `buzon listar` ni
siquiera importa el módulo que sabe llamar a `Save`.
"""
from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Protocol, runtime_checkable

from .consulta import Consulta
from .modelos import Adjunto, Borrador, Carpeta, Correo, Cuenta, Modo, Redaccion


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


@runtime_checkable
class RedactorDeBorradores(Protocol):
    """Lo único que este programa sabe escribir: borradores, y nada más.

    Los dos métodos **terminan en un borrador guardado**, nunca en un correo
    enviado. No hay `enviar` aquí y no lo va a haber: si algún día hiciera
    falta, sería otro puerto, otro adaptador y otra decisión, no un método más
    en este.

    Que sean dos métodos y no uno con un `si es respuesta…` dentro es porque son
    dos cosas distintas de verdad: en `redactar` el correo lo construimos
    nosotros de cero, mientras que en `responder` lo construye Outlook —con su
    cita, sus destinatarios y sus adjuntos— y nosotros solo añadimos encima.
    """

    def redactar(
        self,
        redaccion: Redaccion,
        cuenta: str | None = None,
    ) -> Borrador:
        """Crea un correo nuevo y lo deja guardado en Borradores.

        `cuenta` decide desde cuál de las cuentas configuradas se escribe, que
        en un perfil con la personal y la del trabajo no es un detalle.
        """
        ...

    def responder(
        self,
        id_correo: str,
        redaccion: Redaccion,
        modo: Modo = Modo.RESPONDER,
    ) -> Borrador:
        """Responde, responde a todos o reenvía, y lo deja guardado.

        El correo original **no se modifica**: los tres modos crean un elemento
        nuevo. El identificador que llega es el largo; resolver uno corto es
        cosa del servicio, no del adaptador.
        """
        ...
