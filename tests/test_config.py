"""La carga de preferencias.

Es lógica pura sobre archivos, así que se prueba entera. Lo que más importa es
que un `buzon.toml` roto **lo diga**, en vez de arrancar en silencio con otros
valores: una configuración que no se aplica y no avisa es de lo más difícil de
diagnosticar.
"""
from __future__ import annotations

import pytest

from buzon.config import Config, cargar
from buzon.errores import ErrorDeConfiguracion


def escribir(ruta, texto: str):
    ruta.write_text(texto, encoding="utf-8")
    return ruta


class TestSinArchivo:
    def test_sin_nada_usa_los_valores_por_omision(self, tmp_path, monkeypatch) -> None:
        monkeypatch.chdir(tmp_path)
        monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "vacio"))
        ajustes = cargar()
        assert ajustes == Config(cuenta=None, carpeta=None, limite=25)

    def test_un_archivo_explicito_que_no_existe_es_un_error(self, tmp_path) -> None:
        with pytest.raises(ErrorDeConfiguracion, match="No existe"):
            cargar(tmp_path / "no-esta.toml")


class TestLectura:
    def test_lee_las_tres_preferencias(self, tmp_path) -> None:
        ruta = escribir(tmp_path / "buzon.toml", """
[buzon]
cuenta = "alvaro.sotelo@contoso.com.pe"
carpeta = "Bandeja de entrada/Pases"
limite = 50
""")
        ajustes = cargar(ruta)
        assert ajustes.cuenta == "alvaro.sotelo@contoso.com.pe"
        assert ajustes.carpeta == "Bandeja de entrada/Pases"
        assert ajustes.limite == 50

    def test_lo_que_falta_se_queda_en_su_valor_por_omision(self, tmp_path) -> None:
        ruta = escribir(tmp_path / "buzon.toml", '[buzon]\ncuenta = "a@b.pe"\n')
        ajustes = cargar(ruta)
        assert ajustes.cuenta == "a@b.pe"
        assert ajustes.carpeta is None
        assert ajustes.limite == 25

    def test_tambien_vale_sin_la_seccion(self, tmp_path) -> None:
        # Escribir las claves sueltas es un error fácil de cometer; se admite.
        ruta = escribir(tmp_path / "buzon.toml", 'cuenta = "a@b.pe"\nlimite = 7\n')
        ajustes = cargar(ruta)
        assert ajustes.cuenta == "a@b.pe" and ajustes.limite == 7

    def test_las_tildes_se_leen_bien(self, tmp_path) -> None:
        ruta = escribir(tmp_path / "buzon.toml", '[buzon]\ncarpeta = "Año/Diseño"\n')
        assert cargar(ruta).carpeta == "Año/Diseño"


class TestArchivoRoto:
    def test_un_toml_invalido_lo_dice_con_la_ruta(self, tmp_path) -> None:
        ruta = escribir(tmp_path / "buzon.toml", "[buzon\ncuenta = roto")
        with pytest.raises(ErrorDeConfiguracion, match="no es un TOML válido"):
            cargar(ruta)

    @pytest.mark.parametrize("valor", ["0", "-3", '"veinte"', "1.5"])
    def test_un_limite_imposible_lo_dice(self, tmp_path, valor: str) -> None:
        ruta = escribir(tmp_path / "buzon.toml", f"[buzon]\nlimite = {valor}\n")
        with pytest.raises(ErrorDeConfiguracion, match="entero de 1 o más"):
            cargar(ruta)

    def test_y_el_mensaje_dice_en_que_archivo(self, tmp_path) -> None:
        ruta = escribir(tmp_path / "buzon.toml", "[buzon]\nlimite = 0\n")
        with pytest.raises(ErrorDeConfiguracion, match=r"buzon\.toml"):
            cargar(ruta)


class TestOrdenDeBusqueda:
    def test_el_del_directorio_actual_gana_al_de_localappdata(
        self, tmp_path, monkeypatch
    ) -> None:
        trabajo = tmp_path / "trabajo"
        trabajo.mkdir()
        escribir(trabajo / "buzon.toml", '[buzon]\ncuenta = "el-de-aqui@contoso.com.pe"\n')

        appdata = tmp_path / "appdata"
        (appdata / "buzon").mkdir(parents=True)
        escribir(appdata / "buzon" / "buzon.toml", '[buzon]\ncuenta = "el-global@contoso.com.pe"\n')

        monkeypatch.chdir(trabajo)
        monkeypatch.setenv("LOCALAPPDATA", str(appdata))
        assert cargar().cuenta == "el-de-aqui@contoso.com.pe"

    def test_si_no_hay_local_se_usa_el_de_localappdata(
        self, tmp_path, monkeypatch
    ) -> None:
        trabajo = tmp_path / "trabajo"
        trabajo.mkdir()
        appdata = tmp_path / "appdata"
        (appdata / "buzon").mkdir(parents=True)
        escribir(appdata / "buzon" / "buzon.toml", '[buzon]\ncuenta = "el-global@contoso.com.pe"\n')

        monkeypatch.chdir(trabajo)
        monkeypatch.setenv("LOCALAPPDATA", str(appdata))
        assert cargar().cuenta == "el-global@contoso.com.pe"

    def test_el_explicito_gana_a_todo(self, tmp_path, monkeypatch) -> None:
        trabajo = tmp_path / "trabajo"
        trabajo.mkdir()
        escribir(trabajo / "buzon.toml", '[buzon]\ncuenta = "el-de-aqui@contoso.com.pe"\n')
        aparte = escribir(tmp_path / "otro.toml", '[buzon]\ncuenta = "el-pedido@contoso.com.pe"\n')

        monkeypatch.chdir(trabajo)
        assert cargar(aparte).cuenta == "el-pedido@contoso.com.pe"


class TestInmutabilidad:
    def test_la_configuracion_no_se_puede_modificar(self) -> None:
        # `frozen`: que nadie cambie las preferencias a mitad de una ejecución.
        from dataclasses import FrozenInstanceError

        with pytest.raises(FrozenInstanceError):
            Config().cuenta = "otra@contoso.com.pe"  # type: ignore[misc]
