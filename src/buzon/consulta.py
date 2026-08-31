"""Qué se busca, y cómo se traduce a un filtro que Outlook entienda.

Este módulo no importa `win32com` a propósito: es lógica pura, y por eso es la
parte que más se puede probar. Los tests de `test_consulta.py` cubren todo esto
sin que Outlook esté instalado.

## Por qué el filtro es "amplio y luego exacto"

Outlook filtra con DASL, y DASL delimita los textos con comilla simple **sin
ofrecer ninguna forma de escaparla**. Un término como ``O'Brien`` no se puede
expresar; y peor, un término con comillas puede romper la consulta o cambiar su
sentido. Es el equivalente a una inyección SQL.

La salida es partir en dos:

1. **En el almacén** se filtra con un patrón *amplio*, ya sin comillas ni
   comodines problemáticos. Puede devolver de más, nunca de menos.
2. **En Python** se comprueba la coincidencia exacta sobre lo que volvió.

Así el trabajo pesado lo sigue haciendo Outlook —que es rápido porque tiene
índices— y la corrección la garantiza Python.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime
from enum import StrEnum

from .errores import ConsultaInvalida

# Propiedades DASL. Se usan las `urn:schemas` porque son independientes del
# idioma del Outlook instalado; los nombres de campo en español o inglés no.
PROP_ASUNTO = "urn:schemas:httpmail:subject"
PROP_REMITENTE = "urn:schemas:httpmail:fromemail"
PROP_NOMBRE = "urn:schemas:httpmail:fromname"
PROP_CUERPO = "urn:schemas:httpmail:textdescription"
PROP_RECIBIDO = "urn:schemas:httpmail:datereceived"
PROP_LEIDO = "urn:schemas:httpmail:read"

MAX_TERMINO = 200


class Campo(StrEnum):
    """Dónde buscar el texto."""

    ASUNTO = "asunto"
    REMITENTE = "remitente"
    CUERPO = "cuerpo"
    TODO = "todo"


CAMPOS_DASL: dict[Campo, tuple[str, ...]] = {
    Campo.ASUNTO: (PROP_ASUNTO,),
    Campo.REMITENTE: (PROP_REMITENTE, PROP_NOMBRE),
    Campo.CUERPO: (PROP_CUERPO,),
    Campo.TODO: (PROP_ASUNTO, PROP_REMITENTE, PROP_NOMBRE, PROP_CUERPO),
}


@dataclass(frozen=True, slots=True)
class Consulta:
    """Lo que el usuario pidió, ya validado."""

    texto: str | None = None
    campo: Campo = Campo.TODO
    desde: datetime | None = None
    hasta: datetime | None = None
    solo_no_leidos: bool = False
    limite: int = 25

    def __post_init__(self) -> None:
        if self.limite < 1:
            raise ConsultaInvalida("El límite tiene que ser 1 o más.")
        if self.texto is not None:
            if not self.texto.strip():
                raise ConsultaInvalida("El texto a buscar está vacío.")
            if len(self.texto) > MAX_TERMINO:
                raise ConsultaInvalida(
                    f"El texto a buscar no puede pasar de {MAX_TERMINO} caracteres."
                )
        if self.desde and self.hasta and self.desde > self.hasta:
            raise ConsultaInvalida(
                "El rango de fechas está al revés: 'desde' es posterior a 'hasta'."
            )


def _fragmentos_seguros(texto: str) -> list[str]:
    """Parte el término por todo lo que no se puede meter en un literal DASL.

    Las comillas simples no se pueden escapar, y ``%`` y ``_`` son comodines de
    ``LIKE``. En vez de intentar escaparlos —que es justo donde aparecen los
    agujeros— se corta el término por ahí y se exige que estén *todos* los
    trozos. El resultado siempre incluye lo que se buscaba, y a veces algo más;
    de eso se encarga `coincide()`.
    """
    trozos = [t for t in re.split(r"['%_\[\]]+", texto) if t.strip()]
    return trozos


def _literal(fragmento: str) -> str:
    return f"'%{fragmento}%'"


def _clausula_texto(texto: str, campo: Campo) -> str | None:
    fragmentos = _fragmentos_seguros(texto)
    if not fragmentos:
        # El término era solo comillas o comodines: no se puede filtrar en el
        # almacén, así que se trae todo y se filtra en Python.
        return None
    props = CAMPOS_DASL[campo]
    por_prop = []
    for prop in props:
        condiciones = " AND ".join(f'"{prop}" LIKE {_literal(f)}' for f in fragmentos)
        por_prop.append(f"({condiciones})")
    return "(" + " OR ".join(por_prop) + ")"


def _momento(valor: datetime) -> str:
    # Outlook compara esta propiedad en hora local y acepta este formato en
    # cualquier idioma. Se omiten los segundos: Outlook los ignora aquí.
    return valor.strftime("%Y-%m-%d %H:%M")


def construir_filtro(consulta: Consulta) -> str | None:
    """Devuelve el `@SQL=...` para `Items.Restrict()`, o `None` si no hace falta.

    `None` quiere decir "no filtres en el almacén", no "no hay resultados".
    """
    clausulas: list[str] = []

    if consulta.texto:
        clausula = _clausula_texto(consulta.texto, consulta.campo)
        if clausula:
            clausulas.append(clausula)

    if consulta.desde:
        clausulas.append(f'"{PROP_RECIBIDO}" >= \'{_momento(consulta.desde)}\'')
    if consulta.hasta:
        clausulas.append(f'"{PROP_RECIBIDO}" <= \'{_momento(consulta.hasta)}\'')
    if consulta.solo_no_leidos:
        clausulas.append(f'"{PROP_LEIDO}" = 0')

    if not clausulas:
        return None
    return "@SQL=" + " AND ".join(clausulas)


def coincide(consulta: Consulta, asunto: str, remitente: str, nombre: str,
             cuerpo: str | None) -> bool:
    """El filtro exacto, ya en Python, sobre lo que devolvió el almacén.

    Hace falta porque `construir_filtro` puede quedarse corto de precisión a
    propósito (ver el encabezado del módulo). Sin acentos ni mayúsculas: se
    compara en minúsculas.
    """
    if not consulta.texto:
        return True
    aguja = consulta.texto.lower()
    campos: dict[Campo, tuple[str, ...]] = {
        Campo.ASUNTO: (asunto,),
        Campo.REMITENTE: (remitente, nombre),
        Campo.CUERPO: (cuerpo or "",),
        Campo.TODO: (asunto, remitente, nombre, cuerpo or ""),
    }
    return any(aguja in (v or "").lower() for v in campos[consulta.campo])


def necesita_cuerpo(consulta: Consulta) -> bool:
    """Si hay que traer el cuerpo para poder comprobar la coincidencia.

    Traerlo es caro —es la propiedad más pesada de un correo—, así que solo se
    pide cuando la búsqueda de verdad lo necesita.
    """
    return bool(consulta.texto) and consulta.campo in (Campo.CUERPO, Campo.TODO)
