"""La exportación a Markdown.

Lo que más se comprueba aquí es la cabecera YAML, porque es la parte que otro
programa va a leer: si un asunto con dos puntos o con comillas la rompe, el
archivo deja de ser procesable y nadie se entera hasta mucho después.
"""
from __future__ import annotations

from dataclasses import replace
from datetime import datetime

import pytest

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
