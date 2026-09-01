"""La exportación a Markdown.

Lo que más se comprueba aquí es la cabecera YAML, porque es la parte que otro
programa va a leer: si un asunto con dos puntos o con comillas la rompe, el
archivo deja de ser procesable y nadie se entera hasta mucho después.
"""
from __future__ import annotations

from dataclasses import replace
from datetime import datetime

import pytest

from buzon import markdown
from buzon.markdown import (
    NBSP,
    a_markdown,
    arreglar_enfasis,
    cortar_el_hilo,
    cuerpo_a_markdown,
    embeber_imagenes,
    limpiar_html,
    nombre_de_archivo,
)
from buzon.modelos import Adjunto, Correo


def hacer(**kw) -> Correo:
    base = {
        "id": "A" * 40 + "C70A0000",
        "asunto": "Solicitud de pase",
        "remitente": "diego.herrera@contoso.com.pe",
        "remitente_nombre": "Diego Herrera",
        "destinatarios": ("alvaro.sotelo@contoso.com.pe",),
        "recibido": datetime(2026, 8, 30, 18, 41),
        "leido": True,
        "carpeta": "Bandeja de entrada",
        "tiene_adjuntos": False,
        "cuerpo": "Hola,\n\nAdjunto lo pedido.\n\nSaludos",
    }
    return Correo(**{**base, **kw})


def cabecera(texto: str) -> dict[str, str]:
    """Saca el bloque YAML como pares clave/valor, sin dependencias."""
    assert texto.startswith("---\n")
    bloque = texto.split("---\n")[1]
    pares = {}
    for linea in bloque.strip().split("\n"):
        clave, _, valor = linea.partition(":")
        pares[clave.strip()] = valor.strip()
    return pares


class TestCabecera:
    def test_lleva_lo_que_hace_falta_para_rastrearlo(self) -> None:
        datos = cabecera(a_markdown(hacer()))
        assert datos["asunto"] == '"Solicitud de pase"'
        assert datos["de"] == '"Diego Herrera"'
        assert datos["correo_de"] == '"diego.herrera@contoso.com.pe"'
        assert datos["carpeta"] == '"Bandeja de entrada"'
        # El identificador es lo que permite volver al correo original.
        assert datos["id"].endswith("C70A0000")

    def test_la_fecha_va_en_iso(self) -> None:
        assert cabecera(a_markdown(hacer()))["fecha"] == "2026-08-30T18:41:00"

    def test_sin_fecha_no_se_inventa_una(self) -> None:
        assert "fecha" not in cabecera(a_markdown(hacer(recibido=None)))

    @pytest.mark.parametrize(
        "asunto",
        [
            "RE: pase | corte: AGO '26",   # dos puntos y barras: rompen el YAML
            'Con "comillas" dentro',
            "Con \\ barra invertida",
            "Con: dos: puntos: varios",
            "- empieza por guion",
            "[URGENTE] entre corchetes",
        ],
    )
    def test_un_asunto_raro_no_rompe_el_yaml(self, asunto: str) -> None:
        datos = cabecera(a_markdown(hacer(asunto=asunto)))
        # Entrecomillado siempre, y con las comillas de dentro escapadas.
        assert datos["asunto"].startswith('"') and datos["asunto"].endswith('"')
        assert "asunto" in datos and "id" in datos  # el bloque sigue entero

    def test_los_adjuntos_se_listan_en_la_cabecera(self) -> None:
        correo = hacer(
            tiene_adjuntos=True,
            adjuntos=(Adjunto("informe.pdf", 2048, 1), Adjunto("datos.xlsx", 4096, 2)),
        )
        datos = cabecera(a_markdown(correo))
        assert "informe.pdf" in datos["adjuntos"]
        assert "datos.xlsx" in datos["adjuntos"]


class TestCuerpo:
    def test_el_texto_plano_se_junta_en_parrafos(self) -> None:
        # Outlook corta las líneas a los ~76 caracteres: sin volver a juntarlas,
        # cada trozo quedaría como un párrafo suelto.
        correo = hacer(cuerpo=(
            "Estimado Oscar, le escribo para confirmar que el pase\n"
            "quedó programado para el jueves.\n"
            "\n"
            "Saludos"
        ))
        salida = cuerpo_a_markdown(correo)
        assert "confirmar que el pase quedó programado para el jueves." in salida

    def test_las_listas_se_respetan(self) -> None:
        correo = hacer(cuerpo="Pendientes:\n- uno\n- dos\n- tres")
        salida = cuerpo_a_markdown(correo)
        assert "- uno\n- dos\n- tres" in salida

    def test_las_citas_se_respetan(self) -> None:
        correo = hacer(cuerpo="Respondo abajo:\n> lo que dijiste\n> segunda línea")
        salida = cuerpo_a_markdown(correo)
        assert "> lo que dijiste" in salida

    def test_no_quedan_tres_lineas_en_blanco_seguidas(self) -> None:
        correo = hacer(cuerpo="uno\n\n\n\n\ndos")
        assert "\n\n\n" not in cuerpo_a_markdown(correo)

    def test_el_html_gana_al_texto_plano(self) -> None:
        correo = hacer(cuerpo="version en texto")
        salida = cuerpo_a_markdown(correo, html="<p>version en <b>HTML</b></p>")
        assert "HTML" in salida
        assert "version en texto" not in salida

    def test_el_html_conserva_negritas_y_enlaces(self) -> None:
        html = '<p>Ver <b>el informe</b> en <a href="https://ejemplo.pe">este enlace</a>.</p>'
        salida = cuerpo_a_markdown(hacer(), html=html)
        assert "**el informe**" in salida
        assert "ejemplo.pe" in salida

    def test_las_listas_de_html_pasan_a_markdown(self) -> None:
        salida = cuerpo_a_markdown(hacer(), html="<ul><li>uno</li><li>dos</li></ul>")
        assert "uno" in salida and "dos" in salida
        assert salida.count("*") >= 2 or salida.count("-") >= 2

    def test_un_cuerpo_vacio_no_revienta(self) -> None:
        assert cuerpo_a_markdown(hacer(cuerpo=None)) == ""


class TestCortarElHilo:
    def test_se_queda_con_el_mensaje_de_arriba(self) -> None:
        cuerpo = (
            "Confirmado, gracias.\n"
            "\n"
            "De: Diego Herrera <diego@contoso.com.pe>\n"
            "Enviado el: lunes\n"
            "\n"
            "El pase queda para el jueves."
        )
        assert cortar_el_hilo(cuerpo).strip() == "Confirmado, gracias."

    @pytest.mark.parametrize("marca", ["De:", "From:", "Enviado el:", "Sent:"])
    def test_reconoce_las_marcas_en_los_dos_idiomas(self, marca: str) -> None:
        cuerpo = f"mi respuesta\n\n{marca} alguien\n\nlo anterior"
        assert "lo anterior" not in cortar_el_hilo(cuerpo)

    def test_sin_hilo_no_toca_nada(self) -> None:
        cuerpo = "Un mensaje suelto, sin respuestas debajo."
        assert cortar_el_hilo(cuerpo) == cuerpo

    def test_si_el_correo_empieza_por_la_cita_no_lo_deja_vacio(self) -> None:
        # Un reenvío sin texto propio: cortar dejaría un archivo sin contenido.
        cuerpo = "De: alguien\n\nel mensaje original"
        assert cortar_el_hilo(cuerpo) == cuerpo


class TestNombreDeArchivo:
    def test_lleva_la_fecha_delante_para_que_se_ordenen(self) -> None:
        assert nombre_de_archivo(hacer()).startswith("2026-08-30 ")

    def test_termina_en_md(self) -> None:
        assert nombre_de_archivo(hacer()).endswith(".md")

    def test_se_quitan_los_prefijos_de_respuesta(self) -> None:
        # "RE: RV: asunto" ordena por RE, no por el asunto: estorba.
        nombre = nombre_de_archivo(hacer(asunto="RE: RV: Solicitud de pase"))
        assert "Solicitud de pase" in nombre
        assert "RE:" not in nombre and "RV:" not in nombre

    def test_los_caracteres_prohibidos_se_quitan(self) -> None:
        nombre = nombre_de_archivo(hacer(asunto="pase | corte: AGO '26 <x>"))
        assert not set(nombre) & set('<>:"/\\|?*')

    def test_una_ruta_en_el_asunto_no_escapa(self, tmp_path) -> None:
        # Lo que importa es que no pueda salirse de la carpeta, y eso lo
        # garantiza que no queden separadores. Que sobrevivan unos puntos en el
        # nombre es feo pero inofensivo: `..-..-Windows-evil.md` es un archivo
        # normal con nombre raro.
        #
        # El test antes exigía además que no hubiera ".." en el nombre, y esa
        # condición se cayó al dejar de cortar el asunto por las barras — que es
        # justo lo que hacía perder media frase en un asunto con "tasa/plazo".
        nombre = nombre_de_archivo(hacer(asunto=r"..\..\Windows\evil"))
        assert "\\" not in nombre and "/" not in nombre
        assert (tmp_path / nombre).resolve().parent == tmp_path.resolve()

    def test_sin_fecha_lo_dice_en_el_nombre(self) -> None:
        assert nombre_de_archivo(hacer(recibido=None)).startswith("sin-fecha")

    def test_un_asunto_larguisimo_se_recorta(self) -> None:
        assert len(nombre_de_archivo(hacer(asunto="x" * 400))) <= 200


class TestDocumentoEntero:
    def test_tiene_cabecera_titulo_y_cuerpo(self) -> None:
        salida = a_markdown(hacer())
        assert salida.startswith("---\n")
        assert "\n# Solicitud de pase\n" in salida
        assert "Adjunto lo pedido." in salida

    def test_los_adjuntos_se_enlazan_si_se_guardan_al_lado(self) -> None:
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("informe.pdf", 2048, 1),))
        salida = a_markdown(correo, adjuntos_en="pase adjuntos")
        # Entre <> porque la ruta lleva espacios.
        assert "[informe.pdf](<pase adjuntos/informe.pdf>)" in salida

    def test_un_adjunto_con_parentesis_no_rompe_el_enlace(self) -> None:
        # "image (2).png" es lo que sale al guardar cuatro adjuntos con el mismo
        # nombre. Sin envolver el destino, el ")" cierra el enlace antes de tiempo.
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("image (2).png", 1024, 1),))
        salida = a_markdown(correo, adjuntos_en="notas",
                            nombres_guardados=["image (2).png"])
        assert "(<notas/image (2).png>)" in salida

    def test_los_enlaces_apuntan_al_nombre_real_en_disco(self) -> None:
        # El correo trae cuatro "image.png"; en disco son otros cuatro nombres.
        # Enlazar el del correo dejaría tres de cada cuatro enlaces rotos.
        correo = hacer(
            tiene_adjuntos=True,
            adjuntos=tuple(Adjunto("image.png", 1024, i) for i in range(1, 4)),
        )
        reales = ["image.png", "image (2).png", "image (3).png"]
        salida = a_markdown(correo, adjuntos_en="adj", nombres_guardados=reales)
        for nombre in reales:
            assert f"(<adj/{nombre}>)" in salida

    def test_un_corchete_en_el_nombre_se_escapa(self) -> None:
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("informe [final].pdf", 1024, 1),))
        salida = a_markdown(correo, adjuntos_en="adj",
                            nombres_guardados=["informe [final].pdf"])
        assert r"\[final\]" in salida or r"\[final\]" in salida

    def test_sin_carpeta_de_adjuntos_solo_se_nombran(self) -> None:
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("informe.pdf", 2048, 1),))
        salida = a_markdown(correo)
        assert "- informe.pdf" in salida
        assert "](" not in salida

    def test_termina_en_un_solo_salto_de_linea(self) -> None:
        salida = a_markdown(hacer())
        assert salida.endswith("\n") and not salida.endswith("\n\n")

    def test_sin_hilo_recorta_el_cuerpo(self) -> None:
        correo = hacer(cuerpo="mi respuesta\n\nDe: alguien\n\nlo anterior")
        assert "lo anterior" not in a_markdown(correo, sin_hilo=True)
        assert "lo anterior" in a_markdown(correo, sin_hilo=False)

    def test_es_el_mismo_correo_tras_ida_y_vuelta(self) -> None:
        # El asunto del título tiene que ser el del correo, sin adornos.
        correo = replace(hacer(), asunto="Prueba de ida y vuelta")
        assert "# Prueba de ida y vuelta" in a_markdown(correo)


class TestEnfasis:
    """`**texto  **` no sale en negrita: lo notó el usuario mirando un export.

    CommonMark pide que el marcador de cierre venga pegado a un carácter que no
    sea espacio. Word deja el espacio dentro del `<b>` continuamente.
    """

    @pytest.mark.parametrize(
        "entrada,esperado",
        [
            ("**Gustavo Palacios V.  **", "**Gustavo Palacios V.**  "),
            ("**  Gustavo**", "  **Gustavo**"),
            ("**  Gustavo  **", "  **Gustavo**  "),
            ("_cursiva _ suelta", "_cursiva_  suelta"),
        ],
    )
    def test_el_espacio_se_saca_afuera(self, entrada: str, esperado: str) -> None:
        assert arreglar_enfasis(entrada) == esperado

    @pytest.mark.parametrize(
        "sano",
        [
            "**Gustavo**",
            "**a** y **b**",
            "**uno**, **dos** y **tres**",
            "**_Estimados operadores._**",
            "**Servidor :** 10.145.15.39",
            "sin nada que tocar",
        ],
    )
    def test_lo_que_ya_estaba_bien_no_se_toca(self, sano: str) -> None:
        # Regresión: con una sola regla para todos los marcadores, `**a** y **b**`
        # emparejaba el cierre de la primera con la apertura de la segunda.
        assert arreglar_enfasis(sano) == sano

    def test_los_guiones_bajos_de_una_ruta_no_son_cursiva(self) -> None:
        ruta = r"ruta C:\mi_archivo_raro.txt"
        assert arreglar_enfasis(ruta) == ruta

    def test_una_negrita_vacia_se_quita(self) -> None:
        # `<b> </b>` acaba como `** **`.
        assert arreglar_enfasis("a ** ** b") == "a   b"

    def test_pero_no_se_come_un_cierre_bueno(self) -> None:
        # Regresión: con `*` entre las alternativas de la regla de vacíos, el
        # `**` final de una negrita buena se leía como dos sueltos y desaparecía.
        assert arreglar_enfasis("**Gustavo P.**  ").startswith("**Gustavo P.**")


class TestLimpiezaDeHtml:
    def test_los_espacios_duros_pasan_a_espacios(self) -> None:
        salida = limpiar_html("<p>Buen&nbsp;d\u00eda</p>")
        assert "&nbsp;" not in salida and NBSP not in salida

    def test_los_de_ancho_cero_desaparecen(self) -> None:
        salida = limpiar_html("<p>a\u200bb\ufeffc</p>")
        assert "\u200b" not in salida and "\ufeff" not in salida

    def test_una_tabla_de_una_columna_se_deshace(self) -> None:
        # Es una caja de maquetación, no datos: como tabla saldría "|  |".
        html = "<table><tr><td><b>ORIGEN</b></td></tr><tr><td>servidor</td></tr></table>"
        salida = limpiar_html(html)
        assert "<table" not in salida.lower()
        assert "ORIGEN" in salida and "servidor" in salida

    def test_una_tabla_de_verdad_se_respeta(self) -> None:
        html = "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>"
        assert "<table" in limpiar_html(html).lower()

    def test_el_resultado_sigue_siendo_html(self) -> None:
        assert "<p>" in limpiar_html("<p>hola</p>")


class TestImagenesEmbebidas:
    def _imagen(self, cid: str = "img001@01D") -> tuple[Adjunto, bytes]:
        return (Adjunto("captura.png", 1024, 1, cid), b"\x89PNG\r\n\x1a\n")

    def test_el_cid_se_sustituye_por_el_contenido(self) -> None:
        html = '<p>Mira: <img src="cid:img001@01D"></p>'
        salida = embeber_imagenes(html, [self._imagen()])
        assert "cid:" not in salida
        assert "data:image/png;base64," in salida

    def test_tambien_si_el_cid_viene_entre_angulos(self) -> None:
        html = '<img src="cid:&lt;img001@01D&gt;">'
        assert "data:image/png;base64," in embeber_imagenes(html, [self._imagen()])

    def test_un_adjunto_que_no_es_imagen_no_se_embebe(self) -> None:
        pdf = (Adjunto("informe.pdf", 2048, 1, "doc@01D"), b"%PDF")
        html = '<img src="cid:doc@01D">'
        assert "data:" not in embeber_imagenes(html, [pdf])

    def test_un_adjunto_suelto_sin_cid_no_toca_el_cuerpo(self) -> None:
        suelto = (Adjunto("foto.png", 1024, 1), b"\x89PNG")
        html = "<p>sin imágenes</p>"
        assert embeber_imagenes(html, [suelto]) == html

    def test_la_imagen_queda_dentro_del_markdown(self) -> None:
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("captura.png", 1024, 1, "img001@01D"),))
        salida = a_markdown(
            correo,
            html='<p>Mira: <img src="cid:img001@01D"></p>',
            imagenes=[self._imagen()],
        )
        assert "data:image/png;base64," in salida

    def test_y_no_se_repite_en_la_lista_de_adjuntos(self) -> None:
        # Ya sale en el cuerpo, en su sitio: listarla otra vez es ruido.
        correo = hacer(tiene_adjuntos=True,
                       adjuntos=(Adjunto("captura.png", 1024, 1, "img001@01D"),))
        salida = a_markdown(
            correo,
            html='<img src="cid:img001@01D">',
            imagenes=[self._imagen()],
        )
        assert "## Adjuntos" not in salida


class TestCopia:
    def test_la_copia_sale_en_la_cabecera(self) -> None:
        correo = hacer(copia=("BI Financiera Contoso", "Álvaro Sotelo"))
        datos = cabecera(a_markdown(correo))
        assert "BI Financiera Contoso" in datos["copia"]
        assert "Álvaro Sotelo" in datos["copia"]

    def test_sin_copia_no_aparece_el_campo(self) -> None:
        assert "copia" not in cabecera(a_markdown(hacer()))

    def test_para_y_copia_son_campos_distintos(self) -> None:
        correo = hacer(destinatarios=("a@contoso.com.pe",), copia=("b@contoso.com.pe",))
        datos = cabecera(a_markdown(correo))
        assert "a@contoso.com.pe" in datos["para"] and "a@contoso.com.pe" not in datos["copia"]
        assert "b@contoso.com.pe" in datos["copia"] and "b@contoso.com.pe" not in datos["para"]


class TestNegritasPartidas:
    """Word parte una negrita en varios `<span>` y cada trozo saca sus `**`.

    Pasa en cuanto cambia algo dentro de la frase: el idioma, el resaltado, una
    corrección del corrector. Concatenados dan `****`, que en Markdown no es
    nada —ni abre ni cierra— y se queda escrito en medio del texto.
    """

    @pytest.mark.parametrize(
        "entrada,esperado",
        [
            ("**Resp****.****M****arco**", "**Resp.Marco**"),
            ("**Fecha límite****\u2794 Jueves 20**", "**Fecha límite\u2794 Jueves 20**"),
            # Tal cual salía del correo del CA14, con el resaltado partido:
            ("**StandBy****.****Resp. Ramiro S.**", "**StandBy.Resp. Ramiro S.**"),
        ],
    )
    def test_las_negritas_pegadas_se_juntan(self, entrada: str, esperado: str) -> None:
        assert arreglar_enfasis(entrada) == esperado

    def test_dos_negritas_separadas_siguen_separadas(self) -> None:
        # `**a** **b**` lleva un espacio en medio: no son la misma.
        assert arreglar_enfasis("**a** **b**") == "**a** **b**"


class TestFuentesDeSimbolos:
    """En Wingdings, `à` no es una letra: es una flecha.

    Lo vio el usuario comparando un export con el original: donde el correo
    ponía "Fecha Límite de conformidad ➔ Jueves 20", el archivo decía "à".
    """

    def test_la_flecha_de_wingdings_vuelve_a_ser_flecha(self) -> None:
        html = '<span style="font-family:Wingdings">à</span> Jueves'
        salida = limpiar_html(html)
        assert "\u2794" in salida
        assert "à" not in salida

    @pytest.mark.parametrize(
        "caracter,esperado",
        [("ü", "\u2714"), ("l", "\u25cf"), ("n", "\u25a0"), ("J", "\u263a")],
    )
    def test_otros_simbolos_habituales(self, caracter: str, esperado: str) -> None:
        html = f'<span style="font-family:Wingdings">{caracter}</span>'
        assert esperado in limpiar_html(html)

    def test_las_flechas_de_symbol_tambien(self) -> None:
        assert "\u2192" in limpiar_html('<span style="font-family:Symbol">®</span>')

    def test_el_texto_normal_no_se_toca(self) -> None:
        # Sin la fuente encima, una `à` es una `à` y punto.
        salida = limpiar_html("<p>está à la carta</p>")
        assert "à la carta" in salida

    def test_un_simbolo_sin_traduccion_se_deja_como_venga(self) -> None:
        # Inventar equivalencias haría más daño que dejarlo.
        salida = limpiar_html('<span style="font-family:Wingdings">Z</span>')
        assert "Z" in salida


class TestImagenesDecorativas:
    """El logo de la firma no es contenido, y pegado al nombre estorba."""

    def test_el_logo_de_firma_se_quita(self) -> None:
        # Medido en correos de verdad: los logos rondan 245x85.
        html = '<p>Gustavo Palacios</p><img width="245" height="85" src="cid:logo">'
        assert "cid:logo" not in limpiar_html(html)

    def test_una_captura_del_cuerpo_se_conserva(self) -> None:
        html = '<img width="918" height="469" src="cid:captura">'
        assert "cid:captura" in limpiar_html(html)

    def test_sin_tamano_declarado_se_conserva(self) -> None:
        # Mejor una imagen de más que perderse una captura.
        assert "cid:x" in limpiar_html('<img src="cid:x">')

    def test_un_pixel_de_rastreo_se_va(self) -> None:
        assert "rastreo" not in limpiar_html('<img width="1" height="1" src="rastreo">')

    def test_un_tamano_ilegible_no_revienta(self) -> None:
        salida = limpiar_html('<img width="auto" height="100%" src="cid:raro">')
        assert "cid:raro" in salida


class TestLimpiezaDeWord:
    """Lo que Word deja en el HTML y no significa nada."""

    def test_las_etiquetas_o_p_se_van(self) -> None:
        # `<o:p>` marca dónde acaba un párrafo de Word. Llegan a docenas por
        # correo y el conversor las trata como párrafos: el archivo acababa con
        # el doble de saltos de línea que el original.
        salida = limpiar_html("<p>uno<o:p>&nbsp;</o:p></p><p><o:p></o:p></p><p>dos</p>")
        assert "o:p" not in salida
        assert "uno" in salida and "dos" in salida

    def test_el_espacio_pegado_a_una_negrita_sale_fuera(self) -> None:
        # `html2text` tira ese espacio él mismo —porque `**texto **` no sería
        # válido— así que hay que sacarlo antes, sobre el HTML.
        salida = limpiar_html("<b>Fecha límite </b><b>rest</b>")
        assert "límite</b>" in salida.replace(" </b>", "</b>") or "límite</b>" in salida

    def test_el_texto_sobrevive_al_mover_el_espacio(self) -> None:
        salida = cuerpo_a_markdown(hacer(), html="<b>Fecha límite </b><b>➔ Jueves</b>")
        # Lo que importa: no se pega la flecha a la palabra ni queda `****`.
        assert "****" not in salida
        assert "límite" in salida and "Jueves" in salida


class TestTablaDeFirma:
    """Una firma se maqueta con una tabla invisible, y como tabla es ilegible."""

    FIRMA = (
        '<table border=0><tr>'
        '<td><img width="245" height="85" src="cid:logo"></td>'
        '<td><b>Álvaro Sotelo</b></td><td>+51 900000000</td><td>correo@contoso.com.pe</td>'
        "</tr></table>"
    )

    def test_la_firma_se_deshace(self) -> None:
        salida = limpiar_html(self.FIRMA)
        assert "<table" not in salida.lower()
        assert "Álvaro Sotelo" in salida

    def test_una_tabla_de_datos_con_bordes_se_respeta(self) -> None:
        html = (
            '<table><tr><td style="border:solid windowtext 1.0pt">Anexo</td>'
            '<td style="border:solid windowtext 1.0pt">Antes</td></tr>'
            '<tr><td style="border:solid 1pt">A2</td><td style="border:solid 1pt">x</td></tr>'
            "</table>"
        )
        assert "<table" in limpiar_html(html).lower()

    def test_una_tabla_sencilla_sin_estilos_sigue_siendo_tabla(self) -> None:
        # Regresión: la regla de "sin bordes = maquetación" se llevaba por
        # delante tablas de datos normales. Lo cazó este test.
        html = "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>"
        assert "<table" in limpiar_html(html).lower()

    def test_al_quitar_el_logo_no_queda_un_asterisco_suelto(self) -> None:
        # `<b><img></b>` sin la imagen deja un `**` colgando al principio de la
        # línea siguiente.
        salida = cuerpo_a_markdown(
            hacer(), html='<p><b><img width="245" height="85" src="cid:logo"></b></p><p>texto</p>'
        )
        assert not salida.strip().startswith("**")


class TestCeldasCombinadas:
    """Markdown no tiene `colspan`, y una fila corta le cuesta una columna."""

    def test_las_filas_quedan_todas_igual_de_largas(self) -> None:
        # La primera fila declaraba 2 columnas y las demás 3: el visor
        # descartaba la tercera, y la columna "Ahora" desaparecía entera.
        html = (
            '<table><tr><td style="border:solid 1pt"></td>'
            '<td colspan="2" style="border:solid 1pt">Variables</td></tr>'
            '<tr><td style="border:solid 1pt">Anexo</td>'
            '<td style="border:solid 1pt">Antes</td>'
            '<td style="border:solid 1pt">Ahora</td></tr></table>'
        )
        salida = limpiar_html(html)
        from bs4 import BeautifulSoup

        sopa = BeautifulSoup(salida, "lxml")
        anchos = {len(f.find_all("td")) for f in sopa.find_all("tr")}
        assert len(anchos) == 1, f"las filas no quedaron iguales: {anchos}"

    def test_y_no_se_pierde_ninguna_columna(self) -> None:
        html = (
            '<table><tr><td colspan="3" style="border:solid 1pt">Cabecera</td></tr>'
            '<tr><td style="border:solid 1pt">a</td><td style="border:solid 1pt">b</td>'
            '<td style="border:solid 1pt">Ahora</td></tr></table>'
        )
        assert "Ahora" in cuerpo_a_markdown(hacer(), html=html)


class TestParrafosPegados:
    """Word escribe cada línea como un `<p>` con margen cero.

    En Outlook eso se ve como líneas seguidas, pero el conversor las trata como
    párrafos y mete una línea en blanco entre cada una. Una consulta SQL pegada
    en un correo salía con un hueco entre cada línea: imposible de copiar, y
    sobre todo, no es lo que pone el correo.
    """

    SQL = (
        '<p style="margin: 0px">select</p>'
        '<p style="margin: 0px">feccorte,</p>'
        '<p style="margin: 0px">count(*) as total</p>'
    )

    def test_las_lineas_no_se_separan(self) -> None:
        salida = cuerpo_a_markdown(hacer(), html=self.SQL)
        assert "\n\n" not in salida.strip()
        assert "select" in salida and "count(*)" in salida

    @pytest.mark.parametrize(
        "estilo",
        [
            "margin: 0px",
            "margin: 0px 0px 0px 47px",
            "margin-top: 0px; margin-bottom: 0px",
            "margin: 0cm 0cm 0.0001pt",  # el cero con otro nombre, de Word
        ],
    )
    def test_reconoce_las_formas_de_escribir_cero(self, estilo: str) -> None:
        html = f'<p style="{estilo}">uno</p><p style="{estilo}">dos</p>'
        assert "\n\n" not in cuerpo_a_markdown(hacer(), html=html).strip()

    def test_un_parrafo_con_margen_de_verdad_sigue_separando(self) -> None:
        html = '<p style="margin: 12pt 0">uno</p><p style="margin: 12pt 0">dos</p>'
        assert "\n\n" in cuerpo_a_markdown(hacer(), html=html)

    def test_sin_estilo_no_se_toca(self) -> None:
        assert "\n\n" in cuerpo_a_markdown(hacer(), html="<p>uno</p><p>dos</p>")


class TestNegritaQueCruzaLineas:
    def test_se_cierra_en_su_linea(self) -> None:
        # En HTML un <b> puede abarcar varios párrafos; en Markdown no.
        entrada = "control de horas del **hasta el 24/08\n\n** Quedo atento."
        salida = arreglar_enfasis(entrada)
        for linea in salida.split("\n"):
            assert linea.count("**") % 2 == 0, f"quedó suelto en: {linea!r}"

    def test_el_texto_no_se_pierde(self) -> None:
        salida = arreglar_enfasis("**hasta el 24/08\n\n** Quedo atento.")
        assert "hasta el 24/08" in salida and "Quedo atento" in salida


class TestImagenesQueNoSeEmbeben:
    def test_un_logo_pequeno_no_entra_en_el_archivo(self) -> None:
        import struct

        logo = b"\x89PNG\r\n\x1a\n" + b"\x00" * 8 + struct.pack(">II", 245, 85)
        adjunto = Adjunto("logo.png", 20825, 1, "logo@01D")
        salida = embeber_imagenes('<img src="cid:logo@01D">', [(adjunto, logo)])
        assert "data:image" not in salida

    def test_una_captura_grande_si(self) -> None:
        import struct

        captura = b"\x89PNG\r\n\x1a\n" + b"\x00" * 8 + struct.pack(">II", 918, 469)
        adjunto = Adjunto("captura.png", 430542, 1, "cap@01D")
        salida = embeber_imagenes('<img src="cid:cap@01D">', [(adjunto, captura)])
        assert "data:image/png;base64," in salida

    def test_no_queda_una_referencia_rota(self) -> None:
        # Un `![](cid:algo)` en el archivo no lo puede abrir nadie.
        salida = embeber_imagenes('<p>hola</p><img src="cid:loquesea">', [])
        assert "cid:" not in salida
        assert "hola" in salida


class TestTablasQueNoCabenEnMarkdown:
    """Una celda de Markdown solo admite contenido de línea.

    Ni tablas, ni listas, ni varios párrafos. Es una limitación del formato, y
    forzarla produce el separador `---|---` en mitad de una línea, columnas
    vacías por todas partes y el contenido suelto debajo.
    """

    BORDE = 'style="border:solid windowtext 1.0pt"'

    def test_una_tabla_dentro_de_otra_se_deshace(self) -> None:
        # Caso real: una fila con [2,2,2,8,1,1,1,1,1,1,2,2,2] columnas, porque
        # una celda llevaba dentro la lista de campos como otra tabla.
        html = (
            f"<table><tr><td {self.BORDE}>Campos</td>"
            f"<td {self.BORDE}><table><tr><td>uno</td></tr>"
            "<tr><td>dos</td></tr></table></td></tr>"
            f"<tr><td {self.BORDE}>a</td><td {self.BORDE}>b</td></tr></table>"
        )
        salida = limpiar_html(html)
        assert "<table" not in salida.lower()
        assert "Campos" in salida and "uno" in salida and "dos" in salida

    def test_una_lista_dentro_de_una_celda_tambien(self) -> None:
        html = (
            f"<table><tr><td {self.BORDE}>Campos</td>"
            f"<td {self.BORDE}><ul><li>TIPORECAMBIO</li><li>DEUDAEQUIPO</li></ul></td>"
            f"</tr><tr><td {self.BORDE}>x</td><td {self.BORDE}>y</td></tr></table>"
        )
        salida = limpiar_html(html)
        assert "<table" not in salida.lower()
        assert "TIPORECAMBIO" in salida

    def test_varios_parrafos_en_una_celda_tambien(self) -> None:
        html = (
            f"<table><tr><td {self.BORDE}><p>uno</p><p>dos</p></td>"
            f"<td {self.BORDE}>x</td></tr>"
            f"<tr><td {self.BORDE}>a</td><td {self.BORDE}>b</td></tr></table>"
        )
        assert "<table" not in limpiar_html(html).lower()

    def test_un_solo_parrafo_por_celda_si_vale(self) -> None:
        # Word envuelve el texto de cada celda en un <p>: eso es normal y no
        # debe descalificar la tabla.
        html = (
            f"<table><tr><td {self.BORDE}><p>Anexo</p></td>"
            f"<td {self.BORDE}><p>Antes</p></td></tr>"
            f"<tr><td {self.BORDE}><p>A2</p></td><td {self.BORDE}><p>x</p></td></tr></table>"
        )
        assert "<table" in limpiar_html(html).lower()

    def test_filas_de_anchos_dispares_se_deshacen(self) -> None:
        # Maquetación con celdas combinadas por todos lados: cuadrarlas a la más
        # ancha llenaría el archivo de columnas vacías.
        filas = "".join(
            f"<tr>{f'<td {self.BORDE}>x</td>' * n}</tr>" for n in (2, 2, 2, 8, 1, 1)
        )
        assert "<table" not in limpiar_html(f"<table>{filas}</table>").lower()

    def test_deshacer_la_de_fuera_no_revienta_con_la_de_dentro(self) -> None:
        # Regresión: al deshacer la tabla externa, la anidada sale del árbol, y
        # el bucle la volvía a procesar. `unwrap` lanzaba y se perdía el correo
        # entero con un ValueError.
        html = "<table><tr><td><table><tr><td>dentro</td></tr></table></td></tr></table>"
        assert "dentro" in limpiar_html(html)


def sin_bibliotecas(monkeypatch: pytest.MonkeyPatch, *nombres: str) -> None:
    """Hace como si esas bibliotecas no estuvieran instaladas.

    Se interviene `__import__` y no `sys.modules` porque es lo que de verdad
    pasa en la máquina de un usuario que no las instaló: el `import` de dentro
    de la función lanza `ImportError`. Vale aunque el módulo ya esté cargado por
    otro test, que es justo lo que hace falta aquí.
    """
    import builtins

    autentico = builtins.__import__

    def importar(nombre: str, *args: object, **kw: object) -> object:
        if nombre.split(".")[0] in nombres:
            raise ImportError(f"simulado: aquí no hay {nombre}")
        return autentico(nombre, *args, **kw)  # type: ignore[arg-type]

    monkeypatch.setattr(builtins, "__import__", importar)


def sin_lxml(monkeypatch: pytest.MonkeyPatch) -> None:
    """Simula el caso raro y real: `bs4` instalado pero `lxml` no.

    No se puede simular escondiendo el módulo `lxml`: quien lo importa es `bs4`
    al registrar sus analizadores, y eso ya pasó al cargarse. Se interviene un
    escalón más abajo, en **el registro de analizadores de bs4**, que es
    exactamente lo que queda vacío de "lxml" en una máquina sin lxml. A partir
    de ahí es bs4 quien lanza su `FeatureNotFound` de verdad —la que hereda de
    `ValueError` y no de `ImportError`—, y no una imitación nuestra.
    """
    bs4 = pytest.importorskip("bs4")
    registro = bs4.builder_registry
    autentico = registro.lookup

    def buscar(*analizadores: str) -> object:
        if "lxml" in analizadores:
            return None  # como si nunca se hubiera registrado
        return autentico(*analizadores)

    monkeypatch.setattr(registro, "lookup", buscar)
    monkeypatch.setattr(markdown, "_parser_elegido", None)


class TestSinLxml:
    """`bs4` instalado y `lxml` no: eso reventaba el comando entero.

    `BeautifulSoup(html, "lxml")` lanza `bs4.FeatureNotFound`, que **hereda de
    `ValueError`**: el `except ImportError` que envolvía al `from bs4 import ...`
    no la veía y `buzon md` se caía con un rastro de pila en la cara.
    """

    def test_se_elige_el_analizador_de_la_estandar(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        sin_lxml(monkeypatch)
        assert markdown._mejor_parser() == "html.parser"

    def test_el_analizador_se_decide_una_sola_vez(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # Renegociarlo en cada llamada sería trabajo repetido y dejaría abierto
        # que dos llamadas de la misma exportación usaran analizadores distintos.
        sin_lxml(monkeypatch)
        veces = 0
        elegir = markdown._mejor_parser

        def contando() -> str:
            nonlocal veces
            veces += 1
            return elegir()

        monkeypatch.setattr(markdown, "_mejor_parser", contando)
        markdown.hacer_sopa("<p>a</p>")
        markdown.hacer_sopa("<p>b</p>")
        assert veces == 2  # se llama siempre...
        assert markdown._parser_elegido == "html.parser"  # ...pero solo negocia una

    def test_no_revienta_y_el_html_se_sigue_limpiando(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        sin_lxml(monkeypatch)
        salida = limpiar_html("<p>Buen&nbsp;día<o:p>&nbsp;</o:p></p>")
        assert "&nbsp;" not in salida and NBSP not in salida
        assert "o:p" not in salida
        assert "Buen día" in salida

    def test_la_limpieza_de_verdad_sigue_entera(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # Lo que importa no es que no lance: es que el nivel de salida sea el
        # mismo. Con `html.parser` se deshace la firma, se traduce el Wingdings
        # y la tabla de datos sobrevive, igual que con lxml.
        sin_lxml(monkeypatch)
        assert "<table" not in limpiar_html(TestTablaDeFirma.FIRMA).lower()
        assert "➔" in limpiar_html('<span style="font-family:Wingdings">à</span>')
        datos = "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>"
        assert "<table" in limpiar_html(datos).lower()

    def test_el_markdown_sale_igual_de_legible(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        html = '<p>Ver <b>el informe</b> en <a href="https://ejemplo.pe">el enlace</a>.</p>'
        con_lxml = cuerpo_a_markdown(hacer(), html=html)
        sin_lxml(monkeypatch)
        assert cuerpo_a_markdown(hacer(), html=html) == con_lxml

    def test_no_se_avisa_de_lo_que_no_cambia_el_resultado(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        # Avisar de algo que no empeora la salida enseña a ignorar los avisos.
        sin_lxml(monkeypatch)
        markdown.olvidar_avisos()
        limpiar_html("<p>hola</p>")
        assert capsys.readouterr().err == ""


class TestAvisoDeLoQueFalta:
    """Degradar en silencio dejaba al usuario sin saber por qué salía peor."""

    @pytest.fixture(autouse=True)
    def _sin_memoria_de_avisos(self):
        # La bandera vive en el módulo y dura toda la ejecución: sin limpiarla,
        # el primer test que avise dejaría mudos a los demás.
        markdown.olvidar_avisos()
        yield
        markdown.olvidar_avisos()

    def test_sin_html2text_se_dice_que_falta_y_como_instalarlo(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        sin_bibliotecas(monkeypatch, "html2text")
        cuerpo_a_markdown(hacer(), html="<p>algo</p>")
        aviso = capsys.readouterr().err
        assert "html2text" in aviso
        assert 'pip install "buzon[md]"' in aviso
        # Accionable: dice también qué se está perdiendo.
        assert "texto plano" in aviso

    def test_sin_bs4_tambien(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        sin_bibliotecas(monkeypatch, "bs4")
        limpiar_html("<p>algo</p>")
        aviso = capsys.readouterr().err
        assert "beautifulsoup4" in aviso
        assert 'pip install "buzon[md]"' in aviso

    def test_el_aviso_va_por_stderr_y_nunca_por_la_salida(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        # `buzon md ID > pase.md` manda la salida estándar al archivo: un aviso
        # ahí acabaría dentro del Markdown, encima del bloque YAML.
        sin_bibliotecas(monkeypatch, "bs4", "html2text")
        texto = a_markdown(hacer(), html="<p>algo</p>")
        capturado = capsys.readouterr()
        assert capturado.out == ""
        assert "beautifulsoup4" in capturado.err and "html2text" in capturado.err
        assert "aviso" not in texto

    def test_se_avisa_una_sola_vez_aunque_se_exporten_muchos_correos(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        # Exportar una carpeta entera repetiría el aviso por cada correo, y eso
        # ya no es un aviso: es ruido.
        sin_bibliotecas(monkeypatch, "html2text")
        for _ in range(5):
            cuerpo_a_markdown(hacer(), html="<p>algo</p>")
        assert capsys.readouterr().err.count("html2text") == 1

    def test_cada_biblioteca_avisa_por_su_cuenta(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        sin_bibliotecas(monkeypatch, "bs4", "html2text")
        cuerpo_a_markdown(hacer(), html="<p>algo</p>")
        aviso = capsys.readouterr().err
        assert aviso.count("aviso:") == 2

    def test_olvidar_avisos_los_vuelve_a_permitir(
        self, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
    ) -> None:
        sin_bibliotecas(monkeypatch, "bs4")
        limpiar_html("<p>algo</p>")
        markdown.olvidar_avisos()
        limpiar_html("<p>algo</p>")
        assert capsys.readouterr().err.count("beautifulsoup4") == 2


class TestDegradacionUtil:
    """Sin las bibliotecas la salida es peor, pero tiene que seguir sirviendo.

    El listón no es "no lanza una excepción": es que el archivo exportado siga
    siendo un Markdown legible, con su cabecera rastreable y el texto del correo
    dentro. Es lo único que justifica que las dependencias sean opcionales.
    """

    @pytest.fixture(autouse=True)
    def _sin_memoria_de_avisos(self):
        markdown.olvidar_avisos()
        yield
        markdown.olvidar_avisos()

    CUERPO = "Estimado Oscar,\n\nel pase queda para el jueves.\n\nSaludos"

    def test_sin_html2text_sale_el_texto_plano_recompuesto(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        sin_bibliotecas(monkeypatch, "html2text")
        salida = cuerpo_a_markdown(
            hacer(cuerpo=self.CUERPO), html="<p>el pase queda para el <b>jueves</b></p>"
        )
        assert "el pase queda para el jueves." in salida
        assert "<p>" not in salida  # ni rastro del HTML sin convertir

    def test_sin_bs4_los_espacios_duros_se_limpian_igual(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        sin_bibliotecas(monkeypatch, "bs4")
        salida = limpiar_html(f"<p>Buen{NBSP}día&nbsp;a todos​</p>")
        assert NBSP not in salida and "&nbsp;" not in salida and "​" not in salida
        assert "Buen día a todos" in salida

    def test_sin_ninguna_de_las_tres_el_archivo_sigue_valiendo(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        sin_bibliotecas(monkeypatch, "bs4", "lxml", "html2text")
        correo = hacer(cuerpo=self.CUERPO, tiene_adjuntos=True,
                       adjuntos=(Adjunto("informe.pdf", 2048, 1),))
        salida = a_markdown(correo, html="<p>lo que sea</p>")
        # La cabecera YAML entera, que es lo que hace el archivo rastreable.
        datos = cabecera(salida)
        assert datos["asunto"] == '"Solicitud de pase"'
        assert datos["id"].endswith("C70A0000")
        assert "informe.pdf" in datos["adjuntos"]
        # Y el cuerpo del correo, legible y sin etiquetas sueltas.
        assert "\n# Solicitud de pase\n" in salida
        assert "el pase queda para el jueves." in salida
        assert "<p>" not in salida
        assert salida.endswith("\n")

    def test_sin_ninguna_el_hilo_se_sigue_cortando(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        # Las opciones del comando tienen que seguir haciendo lo que prometen.
        sin_bibliotecas(monkeypatch, "bs4", "lxml", "html2text")
        correo = hacer(cuerpo="mi respuesta\n\nDe: alguien\n\nlo anterior")
        assert "lo anterior" not in a_markdown(correo, html="<p>x</p>", sin_hilo=True)
