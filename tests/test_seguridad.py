"""Las dos cosas que, si se rompen, hacen daño de verdad.

1. El nombre de un adjunto lo eligió quien mandó el correo. Si se usa tal cual
   para escribir un archivo, un nombre como ``..\\..\\algo.dll`` escribe fuera
   de la carpeta que pidió el usuario.
2. El programa prometió no mandar ni destruir nada. Esa promesa tiene que ser
   comprobable, no un comentario.

## Por qué la segunda garantía son dos

Al principio era una sola: *ningún módulo llama a `Send`, `Delete`, `Save`,
`Move`, `Copy` ni `Display`*, y con eso "esto no toca tu buzón" quedaba
demostrado sobre el árbol sintáctico de un único archivo.

Redactar borradores rompió esa frase, porque crear un borrador **obliga** a
llamar a `Save()`. Había dos salidas. Una era quitar `Save` de la lista de
prohibidos y dejar que cualquier módulo pudiera guardar: eso habría cambiado una
propiedad comprobada por una promesa de palabra. La otra, la que se tomó, es
partir la garantía en dos, cada una con su módulo y su test:

* `outlook_com` **lee** y no llama a `Send`, `Delete`, `Save`, `Move`, `Copy`
  ni `Display`. Es el módulo por el que pasa todo lo que se muestra.
* `outlook_borradores` **guarda** —puede llamar a `Save`— y sigue sin poder
  llamar a `Send`, `Delete`, `Move`, `Copy` ni `Display`. Es el único sitio del
  programa donde aparece un `Save`, y hay un test que recorre el paquete entero
  para comprobarlo.

Lo que se gana es que la pregunta que importa —"¿puede este programa mandar un
correo sin que yo lo vea?"— se sigue respondiendo leyendo tres tests, y no
auditando el repositorio cada vez que alguien toca un adaptador.

Estos tests no necesitan Outlook: los adaptadores importan COM de forma
perezosa, así que los módulos se pueden cargar en cualquier máquina.
"""
from __future__ import annotations

import ast
import inspect
from pathlib import Path
from types import ModuleType
from typing import ClassVar

import pytest

import buzon
from buzon.adaptadores import _comun, outlook_borradores, outlook_com
from buzon.nombres import nombre_seguro as _nombre_seguro
from buzon.nombres import sin_repetir as _sin_repetir


def llamadas_de(modulo: ModuleType) -> set[str]:
    """Los métodos que ese módulo llama: de ``x.Algo()`` se queda con "Algo".

    Se mira el árbol sintáctico y no el texto para que un comentario, un
    docstring o el nombre de un test que mencionen `Send` —este archivo, sin ir
    más lejos— no cuenten como una llamada.
    """
    return {
        nodo.func.attr
        for nodo in ast.walk(ast.parse(inspect.getsource(modulo)))
        if isinstance(nodo, ast.Call) and isinstance(nodo.func, ast.Attribute)
    }


def modulos_del_paquete() -> list[Path]:
    """Todos los .py de `buzon`, para poder preguntarle algo al programa entero."""
    return sorted(Path(buzon.__file__).parent.rglob("*.py"))


class TestNombreDeAdjunto:
    @pytest.mark.parametrize(
        "hostil",
        [
            r"..\..\..\Windows\System32\evil.dll",
            "../../../etc/passwd",
            r"C:\Windows\System32\drivers\etc\hosts",
            r"carpeta\subcarpeta\archivo.txt",
            "/absoluto/archivo.txt",
        ],
    )
    def test_se_queda_solo_con_el_nombre(self, hostil: str) -> None:
        seguro = _nombre_seguro(hostil, "respaldo")
        assert "/" not in seguro
        assert "\\" not in seguro
        assert ".." not in seguro
        assert not Path(seguro).is_absolute()

    @pytest.mark.parametrize(
        "reservado", ["CON", "PRN.txt", "NUL", "COM1.dat", "LPT9.xlsx", "aux"]
    )
    def test_los_nombres_de_dispositivo_se_desactivan(self, reservado: str) -> None:
        # En Windows, abrir un archivo llamado CON o NUL no crea un archivo:
        # habla con un dispositivo. Se les antepone un guion bajo.
        assert _nombre_seguro(reservado, "respaldo").startswith("_")

    @pytest.mark.parametrize("vacio", ["", "   ", "...", ".", "\\", "/"])
    def test_un_nombre_inservible_cae_al_respaldo(self, vacio: str) -> None:
        assert _nombre_seguro(vacio, "adjunto-1") == "adjunto-1"

    def test_se_quitan_los_caracteres_que_windows_no_admite(self) -> None:
        seguro = _nombre_seguro('re:porte<1>|"x".txt', "respaldo")
        assert not set(seguro) & set('<>:"/\\|?*')

    def test_se_quitan_los_caracteres_de_control(self) -> None:
        assert "\x00" not in _nombre_seguro("archivo\x00.txt", "respaldo")

    def test_los_nombres_largos_se_recortan(self) -> None:
        assert len(_nombre_seguro("x" * 500 + ".txt", "respaldo")) <= 200

    def test_un_nombre_normal_no_se_toca(self) -> None:
        assert _nombre_seguro(
            "Actividades_AGOSTO_2026.xlsx", "respaldo"
        ) == "Actividades_AGOSTO_2026.xlsx"

    def test_se_conservan_las_tildes_y_las_enies(self) -> None:
        assert _nombre_seguro("Diseño y Año.pdf", "respaldo") == "Diseño y Año.pdf"


class TestNombresRepetidos:
    def test_dos_adjuntos_con_el_mismo_nombre_no_se_pisan(self, tmp_path) -> None:
        (tmp_path / "informe.pdf").write_bytes(b"el primero")
        segunda = _sin_repetir(tmp_path, "informe.pdf")
        assert segunda.name == "informe (2).pdf"

    def test_tambien_sin_extension(self, tmp_path) -> None:
        (tmp_path / "informe").write_bytes(b"")
        assert _sin_repetir(tmp_path, "informe").name == "informe (2)"

    def test_si_no_hay_choque_se_deja_igual(self, tmp_path) -> None:
        assert _sin_repetir(tmp_path, "nuevo.pdf").name == "nuevo.pdf"


class TestContratoDeSoloLectura:
    """El adaptador no puede llamar a nada que modifique el buzón.

    Se comprueba sobre el árbol sintáctico, no con una búsqueda de texto, para
    que un comentario o una cadena que mencione `Send` no dé un falso positivo.
    """

    PROHIBIDOS: ClassVar[set[str]] = {
        "Send", "Delete", "Save", "SaveAs", "Move", "Copy",
        "Display", "Close", "ClearConversationIndex", "MarkAsTask",
    }

    def test_el_adaptador_no_llama_a_nada_que_escriba(self) -> None:
        arbol = ast.parse(inspect.getsource(outlook_com))
        llamadas = {
            nodo.func.attr
            for nodo in ast.walk(arbol)
            if isinstance(nodo, ast.Call) and isinstance(nodo.func, ast.Attribute)
        }
        infracciones = llamadas & self.PROHIBIDOS
        assert not infracciones, (
            f"El adaptador llama a {infracciones}, que modifican el buzón. "
            "Este programa es de solo lectura."
        )

    def test_tampoco_asigna_propiedades_del_buzon(self) -> None:
        """Marcar como leído sería `item.UnRead = False`: una asignación."""
        arbol = ast.parse(inspect.getsource(outlook_com))
        asignados = {
            destino.attr
            for nodo in ast.walk(arbol)
            if isinstance(nodo, ast.Assign)
            for destino in nodo.targets
            if isinstance(destino, ast.Attribute)
        }
        assert "UnRead" not in asignados
        assert "Subject" not in asignados
        assert "Categories" not in asignados

    def test_el_protocolo_no_ofrece_ninguna_escritura(self) -> None:
        from buzon.protocolo import FuenteDeCorreo

        metodos = {m for m in dir(FuenteDeCorreo) if not m.startswith("_")}
        for verbo in ("enviar", "borrar", "marcar", "mover", "responder"):
            assert not any(verbo in m.lower() for m in metodos), (
                f"El protocolo expone algo con {verbo!r}: rompe el solo lectura."
            )

    def test_guardar_adjuntos_escribe_en_disco_pero_no_en_el_buzon(self) -> None:
        """`SaveAsFile` está permitido: escribe un archivo, no toca el correo."""
        fuente = inspect.getsource(outlook_com.OutlookCOM.guardar_adjuntos)
        assert "SaveAsFile" in fuente
        assert ".Save()" not in fuente


class TestContratoDelRedactor:
    """La otra mitad: se puede guardar un borrador, no se puede mandar.

    Ver la explicación de arriba para por qué la garantía está partida en dos.
    La lista de prohibidos es la misma de siempre menos `Save`, que es
    exactamente la capacidad que este módulo tiene y el otro no.
    """

    PROHIBIDOS: ClassVar[set[str]] = {
        "Send", "Delete", "Move", "Copy",
        "Display", "Close", "SaveAs", "ClearConversationIndex", "MarkAsTask",
    }

    def test_el_redactor_no_manda_ni_destruye_nada(self) -> None:
        infracciones = llamadas_de(outlook_borradores) & self.PROHIBIDOS
        assert not infracciones, (
            f"El redactor llama a {infracciones}. Puede crear borradores y "
            "nada más: mandarlos o borrarlos lo decide una persona en Outlook."
        )

    def test_y_lo_que_si_puede_es_guardar(self) -> None:
        # La otra cara del test: si un día alguien "arregla" esto quitando el
        # Save, la capacidad se pierde en silencio y esto lo dice.
        assert "Save" in llamadas_de(outlook_borradores)

    def test_tampoco_asigna_nada_que_mande_el_correo(self) -> None:
        """En COM, marcar un elemento como enviado también es una asignación."""
        arbol = ast.parse(inspect.getsource(outlook_borradores))
        asignados = {
            destino.attr
            for nodo in ast.walk(arbol)
            if isinstance(nodo, ast.Assign)
            for destino in nodo.targets
            if isinstance(destino, ast.Attribute)
        }
        assert not asignados & {"Sent", "DeferredDeliveryTime", "UnRead"}

    def test_la_fontaneria_compartida_tampoco_escribe(self) -> None:
        """`_comun` lo usan los dos adaptadores, incluido el que promete no escribir.

        Si la escritura se colara aquí, el test de `outlook_com` seguiría en
        verde y la garantía estaría rota por la puerta de atrás.
        """
        assert not llamadas_de(_comun) & (self.PROHIBIDOS | {"Save"})

    def test_ningun_otro_modulo_del_programa_guarda(self) -> None:
        """`Save` aparece en un solo archivo, y se sabe en cuál.

        Este es el que de verdad sostiene la garantía: los otros comprueban dos
        módulos concretos, y este pregunta por el paquete entero, así que cubre
        también el módulo que alguien escriba mañana.
        """
        culpables = []
        for ruta in modulos_del_paquete():
            if ruta.name == "outlook_borradores.py":
                continue
            arbol = ast.parse(ruta.read_text(encoding="utf-8"))
            llamadas = {
                nodo.func.attr
                for nodo in ast.walk(arbol)
                if isinstance(nodo, ast.Call) and isinstance(nodo.func, ast.Attribute)
            }
            if llamadas & (self.PROHIBIDOS | {"Save"}):
                culpables.append(ruta.name)
        assert not culpables, (
            f"{culpables} llaman a algo que modifica el buzón. Guardar un "
            "borrador es cosa de outlook_borradores.py, y solo suya."
        )


class TestLosDosPuertos:
    """Que estén separados no es un detalle de organización: es la garantía."""

    def test_la_fuente_de_correo_no_sabe_redactar(self) -> None:
        from buzon.protocolo import FuenteDeCorreo

        metodos = {m for m in dir(FuenteDeCorreo) if not m.startswith("_")}
        assert "redactar" not in metodos
        assert "responder" not in metodos

    def test_el_redactor_no_sabe_mandar(self) -> None:
        from buzon.protocolo import RedactorDeBorradores

        metodos = {m for m in dir(RedactorDeBorradores) if not m.startswith("_")}
        assert metodos == {"redactar", "responder"}

    def test_un_servicio_sin_redactor_no_puede_redactar(self) -> None:
        """Escribir es una pieza que se añade, no algo que venga puesto."""
        from buzon.adaptadores.memoria import BuzonEnMemoria
        from buzon.errores import RedaccionNoDisponible
        from buzon.modelos import Redaccion
        from buzon.servicio import Servicio

        servicio = Servicio(BuzonEnMemoria())
        with pytest.raises(RedaccionNoDisponible):
            servicio.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))
