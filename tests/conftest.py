"""Datos de mentira compartidos por los tests.

Ninguno de estos tests necesita Outlook: todos corren contra `BuzonEnMemoria`.
Ese es justamente el motivo de que exista la capa `protocolo`.
"""
from __future__ import annotations

from datetime import datetime

import pytest

from buzon.adaptadores.memoria import BuzonEnMemoria, RedactorEnMemoria
from buzon.modelos import Adjunto, Correo
from buzon.servicio import Servicio


def correo(
    id_: str,
    asunto: str,
    remitente: str = "diego.herrera@contoso.com.pe",
    nombre: str = "Diego Herrera",
    dia: int = 15,
    leido: bool = True,
    cuerpo: str | None = "",
    adjuntos: tuple[Adjunto, ...] = (),
) -> Correo:
    return Correo(
        id=id_,
        asunto=asunto,
        remitente=remitente,
        remitente_nombre=nombre,
        destinatarios=("alvaro.sotelo@contoso.com.pe",),
        recibido=datetime(2026, 8, dia, 10, 0),
        leido=leido,
        carpeta="Bandeja de entrada",
        tiene_adjuntos=bool(adjuntos),
        adjuntos=adjuntos,
        cuerpo=cuerpo,
    )


@pytest.fixture
def correos() -> list[Correo]:
    return [
        correo("A" * 40 + "0001", "Solicitud de pase a producción S.31287", dia=20),
        correo(
            "B" * 40 + "0002",
            "RE: base 102 sin monto",
            remitente="rolando.zegarra@contoso.com.pe",
            nombre="Rolando Zegarra",
            dia=18,
            leido=False,
            cuerpo="Revisar el umbral de 2800 en la parametría.",
        ),
        correo(
            "C" * 40 + "0003",
            "Actividades de agosto",
            dia=10,
            adjuntos=(Adjunto("Actividades_AGOSTO_2026.xlsx", 20480, 1),),
        ),
    ]


@pytest.fixture
def buzon(correos: list[Correo]) -> BuzonEnMemoria:
    return BuzonEnMemoria(correos)


@pytest.fixture
def redactor(buzon: BuzonEnMemoria) -> RedactorEnMemoria:
    # Comparte el buzón con la fuente porque responder empieza por buscar el
    # original, y porque un borrador guardado queda dentro del buzón.
    return RedactorEnMemoria(buzon)


@pytest.fixture
def servicio(
    buzon: BuzonEnMemoria, redactor: RedactorEnMemoria, tmp_path
) -> Servicio:
    # El recordatorio va a un directorio temporal para no pisar el del usuario.
    return Servicio(
        buzon,
        recordatorio=tmp_path / "ultima-busqueda.json",
        redactor=redactor,
    )
