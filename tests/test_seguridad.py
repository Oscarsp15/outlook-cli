"""Las dos cosas que, si se rompen, hacen daño de verdad.

1. El nombre de un adjunto lo eligió quien mandó el correo. Si se usa tal cual
   para escribir un archivo, un nombre como ``..\\..\\algo.dll`` escribe fuera
   de la carpeta que pidió el usuario.
2. El programa prometió no escribir en el buzón. Esa promesa tiene que ser
   comprobable, no un comentario.

Estos tests no necesitan Outlook: `outlook_com` importa COM de forma perezosa,
así que el módulo se puede cargar en cualquier máquina.
"""
from __future__ import annotations

import ast
import inspect
from pathlib import Path
from typing import ClassVar

import pytest

from buzon.adaptadores import outlook_com
from buzon.nombres import nombre_seguro as _nombre_seguro
from buzon.nombres import sin_repetir as _sin_repetir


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
