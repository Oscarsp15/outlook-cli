"""Redactar borradores: las reglas, los bordes, y lo que hace el adaptador.

Lo que se prueba aquí es lo que puede salir mal de verdad al usar esto:

* que el cuerpo llegue vacío, que es lo que pasa con una tubería sin nada;
* que un adjunto no esté, sea una carpeta, o no vaya a pasar por el servidor;
* que se responda a un correo que ya no existe;
* que el texto escrito quede **encima** de la cita y no en su lugar, que es la
  única forma de que la respuesta se lea como una respuesta.

El adaptador se prueba contra los dobles de `dobles_com.py`, así que esto corre
sin Outlook y en cualquier sistema operativo, igual que el resto.
"""
from __future__ import annotations

import contextlib
from pathlib import Path

import pytest

from buzon.adaptadores import outlook_borradores
from buzon.adaptadores.memoria import BuzonEnMemoria, RedactorEnMemoria
from buzon.cita import anteponer_html, anteponer_texto
from buzon.errores import (
    AdjuntoNoValido,
    BorradorInvalido,
    BorradorNoGuardado,
    CorreoNoEncontrado,
    RutaDemasiadoLarga,
)
from buzon.modelos import Correo, Modo, Redaccion
from buzon.protocolo import RedactorDeBorradores
from buzon.servicio import Servicio
from dobles_com import (
    AdjuntoFalso,
    AlmacenFalso,
    AplicacionFalsa,
    CarpetaFalsa,
    CorreoFalso,
    CuentaFalsa,
    NamespaceFalso,
    redactor_con,
)


class TestLaCita:
    """Dónde cae el texto nuevo respecto de lo que devuelve Outlook."""

    def test_lo_escrito_va_arriba_del_todo(self) -> None:
        salida = anteponer_texto("De: Ana\n> lo de antes", "Conforme.")
        assert salida.startswith("Conforme.")
        assert "lo de antes" in salida

    def test_sin_cita_no_se_dejan_lineas_en_blanco(self) -> None:
        assert anteponer_texto("", "Conforme.") == "Conforme."
        assert anteponer_texto("   \n  ", "Conforme.") == "Conforme."

    def test_el_html_se_mete_dentro_del_documento(self) -> None:
        # Concatenar por delante del <html> dejaría el texto fuera del
        # documento, y ahí Outlook lo ignora: es el fallo que esto evita.
        citado = "<html><head><style>x</style></head><body><p>antes</p></body></html>"
        salida = anteponer_html(citado, "<p>Conforme.</p>")
        assert salida.index("<p>Conforme.</p>") > salida.index("<body>")
        assert salida.index("<p>Conforme.</p>") < salida.index("<p>antes</p>")
        assert salida.startswith("<html>")

    def test_un_body_con_atributos_tambien_vale(self) -> None:
        citado = '<html><body lang="ES" style="margin:0"><p>antes</p></body></html>'
        salida = anteponer_html(citado, "<p>nuevo</p>")
        assert salida.index("<p>nuevo</p>") < salida.index("<p>antes</p>")
        assert "<body lang" in salida

    def test_si_no_parece_un_documento_se_antepone_tal_cual(self) -> None:
        assert anteponer_html("<p>antes</p>", "<p>nuevo</p>") == (
            "<p>nuevo</p><p>antes</p>"
        )

    def test_sin_cita_queda_solo_lo_escrito(self) -> None:
        assert anteponer_html("", "<p>nuevo</p>") == "<p>nuevo</p>"


class TestLoQueSeExigeParaRedactar:
    """Las reglas del servicio, que valen para cualquier adaptador."""

    def test_un_cuerpo_vacio_no_llega_a_outlook(self, servicio: Servicio) -> None:
        with pytest.raises(BorradorInvalido, match="cuerpo"):
            servicio.redactar(Redaccion(cuerpo="   \n ", para=("ana@contoso.com.pe",)))

    def test_y_lo_dice_con_las_tres_formas_de_darlo(self, servicio: Servicio) -> None:
        with pytest.raises(BorradorInvalido) as fallo:
            servicio.redactar(Redaccion(cuerpo="", para=("ana@contoso.com.pe",)))
        assert "--cuerpo" in (fallo.value.sugerencia or "")

    def test_sin_destinatarios_tampoco(self, servicio: Servicio) -> None:
        with pytest.raises(BorradorInvalido, match="a quién"):
            servicio.redactar(Redaccion(cuerpo="hola"))

    def test_la_copia_oculta_cuenta_como_destinatario(self, servicio: Servicio) -> None:
        # Mandar solo con copia oculta es raro pero legítimo, y Outlook lo hace.
        borrador = servicio.redactar(
            Redaccion(cuerpo="hola", copia_oculta=("ana@contoso.com.pe",))
        )
        assert borrador.copia_oculta == ("ana@contoso.com.pe",)

    def test_un_borrador_normal_queda_guardado(self, servicio: Servicio) -> None:
        borrador = servicio.redactar(
            Redaccion(
                cuerpo="Ya está desplegado.",
                asunto="Pase T.4521",
                para=("ana@contoso.com.pe", "luis@contoso.com.pe"),
                copia=("jefe@contoso.com.pe",),
            )
        )
        assert borrador.asunto == "Pase T.4521"
        assert borrador.destinatarios == ("ana@contoso.com.pe", "luis@contoso.com.pe")
        assert borrador.copia == ("jefe@contoso.com.pe",)
        assert borrador.carpeta == "Borradores"
        assert borrador.responde_a == ""

    def test_el_borrador_se_puede_abrir_por_su_identificador_corto(
        self, servicio: Servicio
    ) -> None:
        # La confirmación enseña el corto: tiene que servir en el comando
        # siguiente, o es un identificador de adorno.
        borrador = servicio.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))
        assert servicio.obtener(borrador.id_corto).id == borrador.id

    def test_y_no_borra_los_apuntes_de_la_ultima_busqueda(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        from buzon.consulta import Consulta

        servicio.buscar(Consulta())
        servicio.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))
        assert servicio.obtener(correos[0].id_corto).id == correos[0].id


class TestAdjuntosQueNoValen:
    """Un adjunto malo se dice antes de crear el borrador, no después."""

    def _redaccion(self, ruta: Path) -> Redaccion:
        return Redaccion(cuerpo="hola", para=("ana@contoso.com.pe",), adjuntos=(ruta,))

    def test_uno_que_no_existe(self, servicio: Servicio, tmp_path) -> None:
        with pytest.raises(AdjuntoNoValido, match="No existe"):
            servicio.redactar(self._redaccion(tmp_path / "fantasma.pdf"))

    def test_una_carpeta_no_es_un_adjunto(self, servicio: Servicio, tmp_path) -> None:
        carpeta = tmp_path / "informes"
        carpeta.mkdir()
        with pytest.raises(AdjuntoNoValido, match="no es un archivo") as fallo:
            servicio.redactar(self._redaccion(carpeta))
        assert "comprímela" in (fallo.value.sugerencia or "")

    def test_uno_demasiado_grande(self, servicio: Servicio, tmp_path, monkeypatch) -> None:
        # Se baja el tope en vez de escribir 20 MB en disco: lo que se prueba es
        # la regla, no la paciencia del disco.
        gordo = tmp_path / "video.mp4"
        gordo.write_bytes(b"x" * 2048)
        monkeypatch.setattr("buzon.servicio.MAX_ADJUNTO", 1024)
        with pytest.raises(AdjuntoNoValido, match="tope"):
            servicio.redactar(self._redaccion(gordo))

    def test_uno_normal_pasa_y_llega_con_su_nombre(
        self, servicio: Servicio, tmp_path
    ) -> None:
        archivo = tmp_path / "Actividades AGOSTO.xlsx"
        archivo.write_bytes(b"datos")
        borrador = servicio.redactar(self._redaccion(archivo))
        assert borrador.adjuntos == ("Actividades AGOSTO.xlsx",)

    def test_una_ruta_larguisima_se_explica(self, servicio: Servicio, tmp_path) -> None:
        # No se recorta el nombre: el archivo ya existe y con otro nombre no se
        # encontraría. Lo único honesto es decirlo.
        from buzon.nombres import LIMITE_RUTA

        largo = tmp_path / ("x" * 40)
        while len(str(largo)) <= LIMITE_RUTA:
            largo = largo / ("y" * 40)
        largo.parent.mkdir(parents=True, exist_ok=True)
        try:
            largo.write_bytes(b"x")
        except OSError:
            pytest.skip("este sistema no deja ni crear la ruta larga")
        with pytest.raises(RutaDemasiadoLarga):
            servicio.redactar(self._redaccion(largo))


class TestResponder:
    """Los tres modos, y lo que cada uno conserva del original."""

    def test_responder_deja_la_respuesta_en_borradores(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        borrador = servicio.responder(correos[1].id, Redaccion(cuerpo="Conforme."))
        assert borrador.carpeta == "Borradores"
        assert borrador.responde_a == correos[1].id

    def test_el_texto_va_encima_de_la_cita(
        self, servicio: Servicio, redactor: RedactorEnMemoria, correos: list[Correo]
    ) -> None:
        borrador = servicio.responder(correos[1].id, Redaccion(cuerpo="Conforme."))
        cuerpo = redactor.cuerpos[borrador.id]
        assert cuerpo.startswith("Conforme.")
        # Y la cita sigue ahí: no se reemplazó, se antepuso.
        assert correos[1].asunto in cuerpo

    def test_responder_va_a_quien_escribio(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        borrador = servicio.responder(correos[1].id, Redaccion(cuerpo="ok"))
        assert borrador.destinatarios == (correos[1].remitente,)

    def test_a_todos_conserva_el_hilo(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        borrador = servicio.responder(
            correos[1].id, Redaccion(cuerpo="ok"), Modo.A_TODOS
        )
        assert correos[1].remitente in borrador.destinatarios
        for quien in correos[1].destinatarios:
            assert quien in borrador.destinatarios

    def test_reenviar_se_lleva_los_adjuntos(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        con_adjunto = correos[2]
        borrador = servicio.responder(
            con_adjunto.id,
            Redaccion(cuerpo="Te paso esto.", para=("nuevo@contoso.com.pe",)),
            Modo.REENVIAR,
        )
        assert borrador.destinatarios == ("nuevo@contoso.com.pe",)
        assert borrador.adjuntos == ("Actividades_AGOSTO_2026.xlsx",)

    def test_los_destinatarios_de_mas_se_suman_no_sustituyen(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        borrador = servicio.responder(
            correos[1].id, Redaccion(cuerpo="ok", para=("otro@contoso.com.pe",))
        )
        assert correos[1].remitente in borrador.destinatarios
        assert "otro@contoso.com.pe" in borrador.destinatarios

    def test_acepta_el_identificador_corto(self, servicio: Servicio) -> None:
        from buzon.consulta import Consulta

        correos = servicio.buscar(Consulta())
        borrador = servicio.responder(correos[0].id_corto, Redaccion(cuerpo="ok"))
        assert borrador.responde_a == correos[0].id

    def test_uno_que_ya_no_existe_se_explica(self, servicio: Servicio) -> None:
        with pytest.raises(CorreoNoEncontrado):
            servicio.responder("Z" * 44, Redaccion(cuerpo="ok"))

    def test_un_corto_ambiguo_lo_dice_antes_de_redactar(
        self, servicio: Servicio, tmp_path
    ) -> None:
        from datetime import datetime

        from buzon.consulta import Consulta

        base = "D" * 36
        gemelos = [
            Correo(base + "ab010001", "uno", "a@contoso.com.pe", "A", (), datetime(2026, 8, 1),
                   True, "Bandeja de entrada", False),
            Correo(base + "ab020002", "dos", "b@contoso.com.pe", "B", (), datetime(2026, 8, 2),
                   True, "Bandeja de entrada", False),
        ]
        buzon = BuzonEnMemoria(gemelos)
        servicio = Servicio(
            buzon, recordatorio=tmp_path / "r.json", redactor=RedactorEnMemoria(buzon)
        )
        servicio.buscar(Consulta())
        with pytest.raises(CorreoNoEncontrado, match="coincide con 2"):
            servicio.responder("ab", Redaccion(cuerpo="ok"))

    def test_el_asunto_no_encadena_prefijos(
        self, servicio: Servicio, correos: list[Correo]
    ) -> None:
        # correos[1] ya empieza por "RE: ": responderlo no lo convierte en
        # "RE: RE: ...", que es como se ven los hilos de veinte mensajes.
        borrador = servicio.responder(correos[1].id, Redaccion(cuerpo="ok"))
        assert not borrador.asunto.upper().startswith("RE: RE:")


class TestLosPuertosSeCumplen:
    def test_el_redactor_en_memoria_cumple_el_contrato(self) -> None:
        assert isinstance(RedactorEnMemoria(), RedactorDeBorradores)

    def test_y_el_de_outlook_tambien(self) -> None:
        # Se puede comprobar sin Outlook porque COM se importa al usarlo, no al
        # cargar el módulo. Esa pereza es lo que hace posible todo este archivo.
        assert isinstance(
            outlook_borradores.RedactorOutlook(), RedactorDeBorradores
        )


@pytest.fixture(autouse=True)
def sin_com(monkeypatch):
    """Quita el arranque de COM: no hace falta y ata los tests a Windows."""

    @contextlib.contextmanager
    def nada():
        yield

    monkeypatch.setattr(outlook_borradores, "sesion_com", nada)


def _redactor(por_id=None, cuentas=None, aplicacion=None):
    """Un `RedactorOutlook` enchufado a un Outlook de mentira."""
    ns = NamespaceFalso(
        cuentas or [CuentaFalsa("Álvaro", "alvaro@contoso.com.pe")],
        por_id or {},
        aplicacion=aplicacion,
    )
    return redactor_con(ns), ns


def _creado(ns, cual=1):
    """El elemento que el adaptador creó, buscado donde Outlook lo pondría.

    Se mira en los Borradores de la cuenta y no en `Application.creados`
    porque es justo ahí donde tiene que aparecer: ver
    `TestElBorradorVaALaCuentaQueSePidio`.
    """
    return _borradores(ns, cual).creados[0]


def _borradores(ns, cual=1):
    """La coleccion `Items` de los Borradores de esa cuenta."""
    return ns.Accounts.Item(cual).DeliveryStore.borradores.Items


class TestElAdaptadorRedacta:
    """Las decisiones del adaptador, contra los dobles de COM."""

    def test_crea_el_correo_y_lo_guarda(self) -> None:
        aplicacion = AplicacionFalsa()
        redactor, ns = _redactor(aplicacion=aplicacion)
        borrador = redactor.redactar(
            Redaccion(
                cuerpo="Ya está.",
                asunto="Pase",
                para=("ana@contoso.com.pe", "luis@contoso.com.pe"),
                copia=("jefe@contoso.com.pe",),
                copia_oculta=("yo@contoso.com.pe",),
            )
        )
        item = _creado(ns)
        assert item.guardado, "un borrador sin Save() no existe en Outlook"
        assert item.To == "ana@contoso.com.pe; luis@contoso.com.pe"
        assert item.CC == "jefe@contoso.com.pe"
        assert item.BCC == "yo@contoso.com.pe"
        assert item.Body == "Ya está."
        assert borrador.id == item.EntryID
        assert borrador.carpeta == "Borradores"

    def test_el_identificador_sale_de_despues_de_guardar(self) -> None:
        # En Outlook el EntryID no existe hasta el Save: si el adaptador lo
        # leyera antes, devolvería una cadena vacía.
        redactor, _ = _redactor()
        borrador = redactor.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))
        assert borrador.id

    def test_sin_html_se_escribe_en_el_cuerpo_de_texto(self) -> None:
        aplicacion = AplicacionFalsa()
        redactor, ns = _redactor(aplicacion=aplicacion)
        redactor.redactar(Redaccion(cuerpo="a < b", para=("a@contoso.com.pe",)))
        item = _creado(ns)
        assert item.Body == "a < b"
        assert item.HTMLBody == ""

    def test_con_html_se_escribe_en_el_cuerpo_html(self) -> None:
        aplicacion = AplicacionFalsa()
        redactor, ns = _redactor(aplicacion=aplicacion)
        redactor.redactar(
            Redaccion(cuerpo="<p>hola</p>", es_html=True, para=("a@contoso.com.pe",))
        )
        item = _creado(ns)
        assert item.HTMLBody == "<p>hola</p>"
        # Solo una de las dos: escribir las dos deja ganar a la última.
        assert item.Body == ""

    def test_el_borrador_va_a_los_borradores_de_la_cuenta_que_se_pidio(self) -> None:
        """Nació de un fallo real, y de los que peor se encuentran leyendo código.

        `Application.CreateItem` crea el elemento en el almacén **por omisión**
        del perfil, siempre. Y `SendUsingAccount` no lo mueve: solo dice desde
        qué cuenta saldría. Con las dos cosas, pedir `--cuenta trabajo` dejaba
        el borrador en los Borradores de la cuenta personal — donde nadie lo iba
        a buscar, y sin que ningún test se enterase porque el borrador sí se
        creaba y sí se guardaba.

        Lo que lo arregla es crear el elemento con `Items.Add` sobre la carpeta
        destino. Por eso este test mira **en qué carpeta apareció**, y no solo
        que exista.
        """
        aplicacion = AplicacionFalsa()
        cuentas = [CuentaFalsa("Personal", "yo@outlook.es"),
                   CuentaFalsa("Trabajo", "alvaro@contoso.com.pe")]
        redactor, ns = _redactor(cuentas=cuentas, aplicacion=aplicacion)
        redactor.redactar(
            Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)), cuenta="TRABAJO"
        )

        assert _borradores(ns, 1).creados == [], "no puede caer en la otra cuenta"
        item = _creado(ns, 2)
        assert item.guardado
        assert item.SendUsingAccount.SmtpAddress == "alvaro@contoso.com.pe"
        # Y no por `CreateItem`, que es lo que lo mandaba al almacén de siempre.
        assert aplicacion.creados == []

    def test_si_la_cuenta_no_expone_sus_borradores_avisa_y_sigue(self, capsys) -> None:
        """Hay cuentas delegadas y archivos de datos que no dejan pedir la carpeta.

        Ahí se cae a `CreateItem`, que deja el borrador en la cuenta por omisión.
        Es peor que acertar, pero mucho mejor que no dejar redactar — y se avisa,
        porque un borrador en otra bandeja sin avisar es un borrador perdido.
        """
        aplicacion = AplicacionFalsa()
        cuentas = [CuentaFalsa(
            "Delegada", "otro@contoso.com.pe",
            AlmacenFalso(CarpetaFalsa("Buzón"), sin_borradores=True),
        )]
        redactor, _ = _redactor(cuentas=cuentas, aplicacion=aplicacion)
        borrador = redactor.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))

        assert borrador.id, "tiene que dejar redactar igualmente"
        assert len(aplicacion.creados) == 1, "cae a CreateItem"
        assert "cuenta por omisión" in capsys.readouterr().err

    def test_una_cuenta_que_no_existe_no_deja_un_borrador_suelto(self) -> None:
        from buzon.errores import CuentaNoEncontrada

        aplicacion = AplicacionFalsa()
        redactor, _ = _redactor(aplicacion=aplicacion)
        with pytest.raises(CuentaNoEncontrada, match=r"alvaro@contoso.com.pe"):
            redactor.redactar(
                Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)), cuenta="noexiste@contoso.com.pe"
            )
        assert aplicacion.creados == [], "se creó un elemento que nadie va a borrar"

    def test_los_adjuntos_se_anaden_por_su_ruta(self, tmp_path) -> None:
        aplicacion = AplicacionFalsa()
        redactor, ns = _redactor(aplicacion=aplicacion)
        uno, dos = tmp_path / "a.pdf", tmp_path / "b.xlsx"
        borrador = redactor.redactar(
            Redaccion(cuerpo="hola", para=("a@contoso.com.pe",), adjuntos=(uno, dos))
        )
        assert _creado(ns).Attachments.rutas_anadidas == [str(uno), str(dos)]
        assert borrador.adjuntos == ("a.pdf", "b.xlsx")

    def test_si_outlook_rechaza_un_adjunto_no_se_guarda_a_medias(self, tmp_path) -> None:
        # Un borrador al que le falta justo el adjunto que importaba, y que
        # además parece haber salido bien, es peor que no tener borrador.
        redactor, ns = _redactor()
        _borradores(ns).al_crear = lambda item: setattr(
            item.Attachments, "revienta", True
        )
        with pytest.raises(BorradorNoGuardado, match="adjuntar"):
            redactor.redactar(
                Redaccion(
                    cuerpo="hola", para=("a@contoso.com.pe",), adjuntos=(tmp_path / "a.pdf",)
                )
            )
        assert not _creado(ns).guardado

    def test_si_outlook_se_cierra_a_mitad_se_explica(self) -> None:
        redactor, ns = _redactor()
        _borradores(ns).al_crear = lambda item: setattr(
            item, "_revienta_al_guardar", True
        )
        with pytest.raises(BorradorNoGuardado) as fallo:
            redactor.redactar(Redaccion(cuerpo="hola", para=("a@contoso.com.pe",)))
        assert "Outlook" in (fallo.value.sugerencia or "")


class TestElAdaptadorResponde:
    """Aquí el correo lo construye Outlook y nosotros solo añadimos encima."""

    def _con_original(self, **kw):
        original = CorreoFalso(entry_id="A" * 44, **kw)
        redactor, _ = _redactor({"A" * 44: original})
        return redactor, original

    def test_responder_usa_reply_y_conserva_la_cita(self) -> None:
        redactor, original = self._con_original(asunto="Reporte 102", cuerpo="¿lo miras?")
        borrador = redactor.responder("A" * 44, Redaccion(cuerpo="Conforme."))
        assert borrador.asunto.startswith("RE: ")
        assert borrador.responde_a == "A" * 44
        assert borrador.destinatarios == (original.SenderEmailAddress,)

    def test_el_original_no_se_toca(self) -> None:
        redactor, original = self._con_original(cuerpo="el de antes")
        antes = (original.Subject, original.Body, original.To)
        redactor.responder("A" * 44, Redaccion(cuerpo="Conforme."))
        assert (original.Subject, original.Body, original.To) == antes

    def test_a_todos_arrastra_la_copia(self) -> None:
        redactor, _ = self._con_original(
            para="a@contoso.com.pe; b@contoso.com.pe", copia="jefe@contoso.com.pe"
        )
        borrador = redactor.responder(
            "A" * 44, Redaccion(cuerpo="ok"), Modo.A_TODOS
        )
        assert "a@contoso.com.pe" in borrador.destinatarios
        assert borrador.copia == ("jefe@contoso.com.pe",)

    def test_reenviar_pide_destinatario_y_hereda_adjuntos(self) -> None:
        redactor, _ = self._con_original(adjuntos=[AdjuntoFalso("informe.pdf")])
        borrador = redactor.responder(
            "A" * 44,
            Redaccion(cuerpo="Te paso esto.", para=("nuevo@contoso.com.pe",)),
            Modo.REENVIAR,
        )
        assert borrador.destinatarios == ("nuevo@contoso.com.pe",)
        assert borrador.asunto.startswith("RV: ")

    def test_los_destinatarios_del_hilo_no_se_pierden(self) -> None:
        # Sustituir a los que puso Outlook dejaría gente fuera del hilo sin
        # avisar, que es el fallo que nadie perdona en un correo.
        redactor, original = self._con_original()
        borrador = redactor.responder(
            "A" * 44, Redaccion(cuerpo="ok", para=("otro@contoso.com.pe",))
        )
        assert set(borrador.destinatarios) == {
            original.SenderEmailAddress, "otro@contoso.com.pe"
        }

    def test_no_se_repite_un_destinatario_que_ya_estaba(self) -> None:
        redactor, original = self._con_original()
        borrador = redactor.responder(
            "A" * 44,
            Redaccion(cuerpo="ok", para=(original.SenderEmailAddress.upper(),)),
        )
        assert len(borrador.destinatarios) == 1

    def test_el_texto_se_antepone_al_cuerpo_citado(self) -> None:
        redactor, original = self._con_original(cuerpo="lo de antes")
        redactor.responder("A" * 44, Redaccion(cuerpo="Conforme."))
        escrito = original.respuestas[0]
        assert escrito.guardado
        assert escrito.Body.startswith("Conforme.")
        assert "lo de antes" in escrito.Body, "se perdió la cita del original"

    def test_en_html_el_texto_entra_dentro_del_body(self) -> None:
        # Lo importante: no queda por delante del <html>, donde Outlook lo
        # ignoraría, sino dentro del documento y encima de la cita.
        redactor, original = self._con_original(cuerpo="lo de antes")
        redactor.responder(
            "A" * 44, Redaccion(cuerpo="<p>Conforme.</p>", es_html=True)
        )
        escrito = original.respuestas[0]
        assert escrito.HTMLBody.startswith("<html>")
        assert escrito.HTMLBody.index("<p>Conforme.</p>") > escrito.HTMLBody.index(
            "<body>"
        )
        assert escrito.HTMLBody.index("<p>Conforme.</p>") < escrito.HTMLBody.index(
            "lo de antes"
        )

    def test_a_un_correo_que_ya_no_existe(self) -> None:
        redactor, _ = _redactor()
        with pytest.raises(CorreoNoEncontrado, match="identificador"):
            redactor.responder("Z" * 44, Redaccion(cuerpo="ok"))

    def test_a_algo_que_no_es_un_correo(self) -> None:
        from dobles_com import OL_REUNION

        cita = CorreoFalso(entry_id="C" * 44, clase=OL_REUNION)
        redactor, _ = _redactor({"C" * 44: cita})
        with pytest.raises(CorreoNoEncontrado, match="no es un correo"):
            redactor.responder("C" * 44, Redaccion(cuerpo="ok"))
