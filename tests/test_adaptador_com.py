"""Las decisiones del adaptador, probadas sin Outlook.

Aquí no se comprueba la fontanería —que `Dispatch` funcione, que `Restrict` sea
rápido—; eso solo lo dice ejecutarlo contra un buzón real. Lo que se comprueba
son las **reglas** que están dentro del adaptador y que hasta ahora solo
verificaba la vista:

* que se descarte lo que no es un correo;
* que el remitente interno de Exchange se traduzca a una dirección de verdad;
* que una ruta de carpeta se resuelva bien y falle con un mensaje útil;
* que un elemento ilegible no corte el listado;
* que el recorrido tenga un tope.

Ver `dobles_com.py` para lo que son y lo que no son estos dobles.
"""
from __future__ import annotations

import contextlib
from datetime import datetime

import pytest

from buzon.consulta import Campo, Consulta
from buzon.errores import CarpetaNoEncontrada, CorreoNoEncontrado, CuentaNoEncontrada
from dobles_com import (
    OL_AVISO,
    OL_REUNION,
    AdjuntoFalso,
    AlmacenFalso,
    CarpetaFalsa,
    CorreoFalso,
    CuentaFalsa,
    NamespaceFalso,
    adaptador_con,
)


@pytest.fixture(autouse=True)
def sin_com(monkeypatch):
    """Quita el arranque de COM: no hace falta y ata los tests a Windows."""
    from buzon.adaptadores import outlook_com

    @contextlib.contextmanager
    def nada():
        yield

    monkeypatch.setattr(outlook_com, "_com", nada)


def buzon(correos, nombre="Bandeja de entrada", **kw):
    entrada = CarpetaFalsa(nombre, correos=correos, **kw)
    raiz = CarpetaFalsa("Buzón", hijas=[entrada])
    cuenta = CuentaFalsa("Álvaro", "alvaro@contoso.com.pe", AlmacenFalso(raiz, entrada))
    return adaptador_con(NamespaceFalso([cuenta])), entrada


class TestSoloLosCorreos:
    """Una carpeta también tiene convocatorias y avisos de entrega."""

    def test_se_descarta_lo_que_no_es_un_correo(self) -> None:
        adaptador, _ = buzon([
            CorreoFalso(asunto="un correo"),
            CorreoFalso(asunto="una convocatoria", clase=OL_REUNION),
            CorreoFalso(asunto="un aviso de entrega", clase=OL_AVISO),
        ])
        salida = list(adaptador.buscar(Consulta(limite=10)))
        assert [c.asunto for c in salida] == ["un correo"]

    def test_obtener_rechaza_lo_que_no_es_un_correo(self) -> None:
        cita = CorreoFalso(clase=OL_REUNION, entry_id="X" * 44)
        cuenta = CuentaFalsa("Álvaro", "alvaro@contoso.com.pe")
        adaptador = adaptador_con(NamespaceFalso([cuenta], {"X" * 44: cita}))
        with pytest.raises(CorreoNoEncontrado, match="no es un correo"):
            adaptador.obtener("X" * 44)


class TestRemitenteDeExchange:
    """Un remitente interno llega como identificador X.500, no como correo."""

    def test_se_traduce_al_smtp_de_verdad(self) -> None:
        adaptador, _ = buzon([
            CorreoFalso(
                remitente="/O=EXCHANGELABS/OU=GRUPO/CN=RECIPIENTS/CN=a1b2c3",
                smtp_real="diego.herrera@contoso.com.pe",
            )
        ])
        assert list(adaptador.buscar(Consulta()))[0].remitente == "diego.herrera@contoso.com.pe"

    def test_una_direccion_normal_no_se_toca(self) -> None:
        # Si ya es un correo, no hay que ir a buscar nada: sería un viaje de más.
        adaptador, _ = buzon([
            CorreoFalso(remitente="externo@proveedor.com", smtp_real="otro@contoso.com.pe")
        ])
        assert list(adaptador.buscar(Consulta()))[0].remitente == "externo@proveedor.com"

    def test_si_no_hay_smtp_se_deja_el_x500(self) -> None:
        # Feo, pero mejor que perder el correo o reventar.
        adaptador, _ = buzon([CorreoFalso(remitente="/O=EXCHANGELABS/CN=x")])
        assert list(adaptador.buscar(Consulta()))[0].remitente.startswith("/O=")


class TestRutasDeCarpeta:
    def test_sin_ruta_va_a_la_bandeja_de_entrada(self) -> None:
        adaptador, _ = buzon([CorreoFalso(asunto="en la entrada")])
        assert len(list(adaptador.buscar(Consulta()))) == 1

    def test_una_ruta_con_barras(self) -> None:
        honda = CarpetaFalsa("Pases", correos=[CorreoFalso(asunto="el de dentro")])
        entrada = CarpetaFalsa("Bandeja de entrada", hijas=[honda])
        raiz = CarpetaFalsa("Buzón", hijas=[entrada])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz, entrada))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        salida = list(adaptador.buscar(Consulta(), carpeta="Bandeja de entrada/Pases"))
        assert [c.asunto for c in salida] == ["el de dentro"]

    def test_no_distingue_mayusculas(self) -> None:
        # La gente escribe los nombres de carpeta como le sale.
        adaptador, _ = buzon([CorreoFalso()])
        assert len(list(adaptador.buscar(Consulta(), carpeta="BANDEJA DE ENTRADA"))) == 1

    def test_admite_barra_invertida(self) -> None:
        adaptador, _ = buzon([CorreoFalso()])
        assert len(list(adaptador.buscar(Consulta(), carpeta="\\Bandeja de entrada"))) == 1

    def test_una_carpeta_que_no_existe_dice_donde_busco(self) -> None:
        adaptador, _ = buzon([CorreoFalso()])
        with pytest.raises(CarpetaNoEncontrada, match="Inventada"):
            list(adaptador.buscar(Consulta(), carpeta="Inventada"))

    def test_y_dice_dentro_de_que_carpeta_fallo(self) -> None:
        adaptador, _ = buzon([CorreoFalso()])
        with pytest.raises(CarpetaNoEncontrada, match="Bandeja de entrada"):
            list(adaptador.buscar(Consulta(), carpeta="Bandeja de entrada/Inventada"))


class TestCuentas:
    def test_se_encuentra_por_correo(self) -> None:
        a = CuentaFalsa("Personal", "yo@outlook.es")
        b = CuentaFalsa("Trabajo", "alvaro@contoso.com.pe",
                        AlmacenFalso(CarpetaFalsa("B"),
                                     CarpetaFalsa("E", [CorreoFalso(asunto="del trabajo")])))
        adaptador = adaptador_con(NamespaceFalso([a, b]))
        salida = list(adaptador.buscar(Consulta(), cuenta="alvaro@contoso.com.pe"))
        assert [c.asunto for c in salida] == ["del trabajo"]

    def test_tambien_por_nombre_y_sin_distinguir_mayusculas(self) -> None:
        a = CuentaFalsa("Personal", "yo@outlook.es")
        b = CuentaFalsa("Trabajo", "alvaro@contoso.com.pe",
                        AlmacenFalso(CarpetaFalsa("B"),
                                     CarpetaFalsa("E", [CorreoFalso(asunto="del trabajo")])))
        adaptador = adaptador_con(NamespaceFalso([a, b]))
        assert len(list(adaptador.buscar(Consulta(), cuenta="TRABAJO"))) == 1

    def test_sin_indicar_cuenta_usa_la_primera(self) -> None:
        adaptador, _ = buzon([CorreoFalso()])
        assert len(list(adaptador.buscar(Consulta()))) == 1

    def test_una_cuenta_que_no_existe_lista_las_que_hay(self) -> None:
        adaptador = adaptador_con(
            NamespaceFalso([CuentaFalsa("Personal", "yo@outlook.es")])
        )
        with pytest.raises(CuentaNoEncontrada, match=r"yo@outlook\.es"):
            list(adaptador.buscar(Consulta(), cuenta="noexiste@contoso.com.pe"))

    def test_sin_ninguna_cuenta_lo_dice(self) -> None:
        adaptador = adaptador_con(NamespaceFalso([]))
        with pytest.raises(CuentaNoEncontrada, match="ninguna cuenta"):
            adaptador.carpetas()


class TestAguanteAFallos:
    """Un problema con un correo no puede costar el listado entero."""

    def test_un_correo_ilegible_se_salta(self) -> None:
        adaptador, _ = buzon([
            CorreoFalso(asunto="bueno 1"),
            CorreoFalso(asunto="malo", revienta_en="Subject"),
            CorreoFalso(asunto="bueno 2"),
        ])
        asuntos = [c.asunto for c in adaptador.buscar(Consulta(limite=10))]
        assert "bueno 1" in asuntos and "bueno 2" in asuntos
        assert len(asuntos) == 2

    def test_si_el_almacen_rechaza_el_filtro_se_sigue_sin_el(self) -> None:
        # El resultado tiene que seguir siendo correcto: `coincide()` repite la
        # comprobación en Python.
        entrada = CarpetaFalsa("Bandeja de entrada")
        entrada._items.admite_restrict = False
        entrada._items._correos = [
            CorreoFalso(asunto="hay un pase aquí"),
            CorreoFalso(asunto="esto no"),
        ]
        raiz = CarpetaFalsa("Buzón", hijas=[entrada])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz, entrada))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        salida = list(adaptador.buscar(Consulta(texto="pase", campo=Campo.ASUNTO)))
        assert [c.asunto for c in salida] == ["hay un pase aquí"]

    def test_si_no_se_puede_ordenar_se_sigue_igual(self) -> None:
        entrada = CarpetaFalsa("Bandeja de entrada")
        entrada._items.admite_sort = False
        entrada._items._correos = [CorreoFalso(asunto="uno")]
        raiz = CarpetaFalsa("Buzón", hijas=[entrada])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz, entrada))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        assert len(list(adaptador.buscar(Consulta()))) == 1

    def test_una_carpeta_sin_sincronizar_no_rompe_el_arbol(self) -> None:
        rota = CarpetaFalsa("Sin sincronizar", items_rotos=True)
        buena = CarpetaFalsa("Normal", correos=[CorreoFalso()])
        raiz = CarpetaFalsa("Buzón", hijas=[rota, buena])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        nombres = [c.nombre for c in adaptador.carpetas()]
        assert "Sin sincronizar" in nombres and "Normal" in nombres


class TestTopeDeRecorrido:
    def test_no_recorre_un_buzon_entero_sin_freno(self) -> None:
        from buzon.adaptadores import outlook_com

        # Muchos correos que no coinciden: sin tope, esto recorrería el buzón
        # completo. El tope existe para que una consulta mal acotada no se
        # quede colgada.
        muchos = [CorreoFalso(asunto=f"nada {i}") for i in range(200)]
        adaptador, _ = buzon(muchos)
        outlook_com.MAX_ESCANEO = 50
        try:
            salida = list(
                adaptador.buscar(Consulta(texto="imposible", campo=Campo.ASUNTO))
            )
        finally:
            outlook_com.MAX_ESCANEO = 5000
        assert salida == []

    def test_para_al_llegar_al_limite_pedido(self) -> None:
        adaptador, _ = buzon([CorreoFalso(asunto=f"correo {i}") for i in range(50)])
        assert len(list(adaptador.buscar(Consulta(limite=5)))) == 5


class TestLoQueSeLee:
    def test_el_cuerpo_solo_se_trae_cuando_hace_falta(self) -> None:
        adaptador, _ = buzon([CorreoFalso(cuerpo="texto largo")])
        # Buscar por asunto no necesita el cuerpo: traerlo sería tirar tiempo.
        por_asunto = list(adaptador.buscar(Consulta(texto="asunto", campo=Campo.ASUNTO)))
        assert por_asunto[0].cuerpo is None
        # Buscar en el cuerpo, obviamente, sí.
        por_cuerpo = list(adaptador.buscar(Consulta(texto="largo", campo=Campo.CUERPO)))
        assert por_cuerpo[0].cuerpo == "texto largo"

    def test_los_destinatarios_se_parten_por_punto_y_coma(self) -> None:
        adaptador, _ = buzon([CorreoFalso(para="a@contoso.com.pe; b@contoso.com.pe ;c@contoso.com.pe")])
        correo = list(adaptador.buscar(Consulta()))[0]
        assert correo.destinatarios == ("a@contoso.com.pe", "b@contoso.com.pe", "c@contoso.com.pe")

    def test_los_adjuntos_se_numeran_desde_uno(self) -> None:
        adaptador, _ = buzon([
            CorreoFalso(adjuntos=[AdjuntoFalso("a.pdf", 2048), AdjuntoFalso("b.xlsx")])
        ])
        correo = list(adaptador.buscar(Consulta()))[0]
        assert correo.tiene_adjuntos
        assert [a.indice for a in correo.adjuntos] == [1, 2]
        assert correo.adjuntos[0].nombre == "a.pdf"

    def test_sin_leer_se_refleja_al_reves(self) -> None:
        # En COM la propiedad es `UnRead`; en el dominio es `leido`.
        adaptador, _ = buzon([
            CorreoFalso(asunto="sin leer", sin_leer=True),
            CorreoFalso(asunto="leído", sin_leer=False),
        ])
        por_asunto = {c.asunto: c.leido for c in adaptador.buscar(Consulta(limite=10))}
        assert por_asunto["sin leer"] is False
        assert por_asunto["leído"] is True

    def test_el_filtro_dasl_llega_al_almacen(self, monkeypatch) -> None:
        adaptador, entrada = buzon([CorreoFalso(asunto="con pase")])
        visto = {}
        original = entrada._items.Restrict

        def espia(filtro):
            visto["filtro"] = filtro
            return original(filtro)

        monkeypatch.setattr(entrada._items, "Restrict", espia)
        list(adaptador.buscar(Consulta(texto="pase", campo=Campo.ASUNTO)))
        assert visto["filtro"].startswith("@SQL=")
        assert "urn:schemas:httpmail:subject" in visto["filtro"]


class TestAdjuntosAlDisco:
    def test_se_guardan_con_su_nombre(self, tmp_path) -> None:
        correo = CorreoFalso(
            entry_id="A" * 44, adjuntos=[AdjuntoFalso("informe.pdf")]
        )
        adaptador = adaptador_con(
            NamespaceFalso([CuentaFalsa("O", "o@contoso.com.pe")], {"A" * 44: correo})
        )
        guardados = adaptador.guardar_adjuntos("A" * 44, tmp_path)
        assert [r.name for r in guardados] == ["informe.pdf"]
        assert (tmp_path / "informe.pdf").exists()

    def test_un_nombre_con_ruta_no_escapa_de_la_carpeta(self, tmp_path) -> None:
        # El caso que de verdad importa: el nombre lo eligió quien mandó el correo.
        destino = tmp_path / "salida"
        correo = CorreoFalso(
            entry_id="B" * 44,
            adjuntos=[AdjuntoFalso(r"..\..\..\Windows\System32\evil.dll")],
        )
        adaptador = adaptador_con(
            NamespaceFalso([CuentaFalsa("O", "o@contoso.com.pe")], {"B" * 44: correo})
        )
        guardados = adaptador.guardar_adjuntos("B" * 44, destino)
        assert len(guardados) == 1
        assert guardados[0].parent == destino.resolve()
        assert guardados[0].name == "evil.dll"

    def test_se_pueden_pedir_solo_algunos(self, tmp_path) -> None:
        correo = CorreoFalso(
            entry_id="C" * 44,
            adjuntos=[AdjuntoFalso("uno.pdf"), AdjuntoFalso("dos.pdf"),
                      AdjuntoFalso("tres.pdf")],
        )
        adaptador = adaptador_con(
            NamespaceFalso([CuentaFalsa("O", "o@contoso.com.pe")], {"C" * 44: correo})
        )
        guardados = adaptador.guardar_adjuntos("C" * 44, tmp_path, solo=(1, 3))
        assert [r.name for r in guardados] == ["uno.pdf", "tres.pdf"]

    def test_los_repetidos_no_se_pisan(self, tmp_path) -> None:
        correo = CorreoFalso(
            entry_id="D" * 44,
            adjuntos=[AdjuntoFalso("image.png"), AdjuntoFalso("image.png"),
                      AdjuntoFalso("image.png")],
        )
        adaptador = adaptador_con(
            NamespaceFalso([CuentaFalsa("O", "o@contoso.com.pe")], {"D" * 44: correo})
        )
        guardados = adaptador.guardar_adjuntos("D" * 44, tmp_path)
        assert len({r.name for r in guardados}) == 3
        assert all(r.exists() for r in guardados)

    def test_un_identificador_que_no_existe_lo_dice(self, tmp_path) -> None:
        adaptador = adaptador_con(NamespaceFalso([CuentaFalsa("O", "o@contoso.com.pe")]))
        with pytest.raises(CorreoNoEncontrado):
            adaptador.guardar_adjuntos("Z" * 44, tmp_path)


class TestArbolDeCarpetas:
    def test_la_ruta_lleva_las_carpetas_de_arriba(self) -> None:
        nieta = CarpetaFalsa("2026")
        hija = CarpetaFalsa("Pases", hijas=[nieta])
        entrada = CarpetaFalsa("Bandeja de entrada", hijas=[hija], sin_leer=3)
        raiz = CarpetaFalsa("Buzón", hijas=[entrada])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        rutas = {c.ruta for c in adaptador.carpetas()}
        assert "Bandeja de entrada" in rutas
        assert "Bandeja de entrada/Pases" in rutas
        assert "Bandeja de entrada/Pases/2026" in rutas

    def test_se_cuentan_los_no_leidos(self) -> None:
        entrada = CarpetaFalsa("Bandeja de entrada", sin_leer=7)
        raiz = CarpetaFalsa("Buzón", hijas=[entrada])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        assert adaptador.carpetas()[0].no_leidos == 7

    def test_un_anidamiento_absurdo_no_cuelga(self) -> None:
        # Las reglas de Outlook pueden dejar árboles muy hondos.
        honda: CarpetaFalsa = CarpetaFalsa("fondo")
        for i in range(30):
            honda = CarpetaFalsa(f"nivel{i}", hijas=[honda])
        raiz = CarpetaFalsa("Buzón", hijas=[honda])
        cuenta = CuentaFalsa("O", "o@contoso.com.pe", AlmacenFalso(raiz))
        adaptador = adaptador_con(NamespaceFalso([cuenta]))
        assert len(adaptador.carpetas()) < 15  # el tope de hondura corta


class TestFechas:
    def test_se_convierte_a_hora_local_sin_zona(self) -> None:
        adaptador, _ = buzon([CorreoFalso(recibido=datetime(2026, 8, 20, 15, 30))])
        recibido = list(adaptador.buscar(Consulta()))[0].recibido
        assert recibido is not None
        assert recibido.tzinfo is None
        assert (recibido.year, recibido.month, recibido.day) == (2026, 8, 20)

    def test_una_fecha_ilegible_no_tumba_el_correo(self) -> None:
        correo = CorreoFalso()
        correo.ReceivedTime = "esto no es una fecha"
        adaptador, _ = buzon([correo])
        salida = list(adaptador.buscar(Consulta()))
        assert len(salida) == 1 and salida[0].recibido is None


class TestCorreosEnviados:
    """Los enviados tienen dos particularidades que costaron un fallo cada una."""

    def test_el_remitente_propio_se_resuelve_por_la_libreta(self) -> None:
        # En un correo ENVIADO la propiedad MAPI del SMTP no está —el remitente
        # eres tú— y hay que preguntarle a la libreta de direcciones. Sin ese
        # segundo camino, cada correo propio se archivaba con el identificador
        # X.500 de 120 caracteres en vez de con la dirección.
        correo = CorreoFalso(
            remitente="/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=abc",
            smtp_libreta="alvaro.sotelo@contoso.com.pe",
        )
        adaptador, _ = buzon([correo])
        assert list(adaptador.buscar(Consulta()))[0].remitente == "alvaro.sotelo@contoso.com.pe"

    def test_la_propiedad_mapi_manda_sobre_la_libreta(self) -> None:
        # Leer una propiedad del elemento cuesta menos que consultar la libreta.
        correo = CorreoFalso(
            remitente="/O=EXCHANGELABS/CN=abc",
            smtp_real="por-propiedad@contoso.com.pe",
            smtp_libreta="por-libreta@contoso.com.pe",
        )
        adaptador, _ = buzon([correo])
        assert list(adaptador.buscar(Consulta()))[0].remitente == "por-propiedad@contoso.com.pe"

    def test_los_repetidos_de_la_copia_se_quitan(self) -> None:
        # Una lista de distribución que se expande deja el mismo nombre varias
        # veces; con dieciséis personas en copia eso es ilegible.
        correo = CorreoFalso(
            copia="Gustavo; Beatriz; Gustavo; Ramiro; Beatriz",
        )
        adaptador, _ = buzon([correo])
        assert list(adaptador.buscar(Consulta()))[0].copia == (
            "Gustavo", "Beatriz", "Ramiro",
        )

    def test_y_se_conserva_el_orden(self) -> None:
        correo = CorreoFalso(copia="Zoe; Ana; Zoe; Beto")
        adaptador, _ = buzon([correo])
        assert list(adaptador.buscar(Consulta()))[0].copia == ("Zoe", "Ana", "Beto")

    def test_para_y_copia_se_leen_por_separado(self) -> None:
        correo = CorreoFalso(para="a@contoso.com.pe; b@contoso.com.pe", copia="c@contoso.com.pe")
        salida = list(adaptador_y_buzon(correo).buscar(Consulta()))[0]
        assert salida.destinatarios == ("a@contoso.com.pe", "b@contoso.com.pe")
        assert salida.copia == ("c@contoso.com.pe",)

    def test_sin_copia_queda_vacia(self) -> None:
        adaptador, _ = buzon([CorreoFalso(copia="")])
        assert list(adaptador.buscar(Consulta()))[0].copia == ()


def adaptador_y_buzon(correo):
    adaptador, _ = buzon([correo])
    return adaptador
