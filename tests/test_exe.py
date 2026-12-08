"""Ejecutable de Windows: modo motor, nada de pip congelado, ícono de ventana y generador del
ícono. Nada de esto necesita PyInstaller: se simula `sys.frozen`."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

from test_gui import app, app_moderno  # noqa: E402,F401  (los fixtures de la ventana principal)

RAIZ = Path(__file__).resolve().parent.parent


# ------------------------------------------------------------- modo motor
def test_motor_se_despacha_sin_abrir_tkinter(pm, monkeypatch, tmp_path):
    motor = tmp_path / "motor_pdf.py"
    motor.write_text("import sys\nprint('hola', sys.argv[1:], __name__)\n", encoding="utf-8")
    llamadas = []
    monkeypatch.setattr(pm.tk, "Tk", lambda *a, **k: llamadas.append("Tk"))
    monkeypatch.setattr(pm, "App", lambda *a, **k: llamadas.append("App"))
    monkeypatch.setattr(sys, "argv", ["PDFMaster.exe"])
    assert pm.correr_motor(["PDFMaster.exe", "--motor", str(motor), "cfg.json"]) is True
    assert sys.argv == [str(motor), "cfg.json"]
    assert llamadas == []


def test_motor_imprime_en_la_salida(pm, monkeypatch, tmp_path, capsys):
    motor = tmp_path / "motor_pdf.py"
    motor.write_text("print('@@JSON@@{}')\n", encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["x"])
    pm.correr_motor(["x", "--motor", str(motor), "c"])
    assert "@@JSON@@{}" in capsys.readouterr().out


def test_motor_rechaza_otro_nombre_o_otra_carpeta(pm, monkeypatch, tmp_path, capsys):
    """--motor solo corre motor_pdf.py dentro de la carpeta temporal del sistema."""
    otro = tmp_path / "otro.py"
    otro.write_text("print('no debería correr')\n", encoding="utf-8")
    with pytest.raises(SystemExit) as e:
        pm.correr_motor(["x", "--motor", str(otro), "c"])
    assert e.value.code == 2
    assert "motor_pdf.py" in capsys.readouterr().err
    # nombre correcto pero fuera de la carpeta temporal
    monkeypatch.setattr(pm.tempfile, "gettempdir", lambda: str(tmp_path / "otra_carpeta"))
    motor = tmp_path / "motor_pdf.py"
    motor.write_text("print('no debería correr')\n", encoding="utf-8")
    with pytest.raises(SystemExit) as e:
        pm.correr_motor(["x", "--motor", str(motor), "c"])
    assert e.value.code == 2
    assert "no debería" not in capsys.readouterr().out


def test_sin_motor_no_despacha(pm):
    assert pm.correr_motor(["pdf_master.pyw"]) is False
    assert pm.correr_motor(["PDFMaster.exe", "--motor"]) is False
    assert pm.correr_motor(["PDFMaster.exe", "otra", "cosa"]) is False


def test_motor_sin_salida_estandar_usa_el_archivo(pm, monkeypatch, tmp_path):
    """Con --windowed el exe puede no tener stdout: escribe en PDFMASTER_SALIDA."""
    motor = tmp_path / "motor_pdf.py"
    motor.write_text("print('@@JSON@@{\"ok\": 1}')\n", encoding="utf-8")
    salida = tmp_path / "salida.txt"
    monkeypatch.setenv("PDFMASTER_SALIDA", str(salida))
    monkeypatch.setattr(sys, "argv", ["x"])
    monkeypatch.setattr(sys, "stdout", None)
    monkeypatch.setattr(sys, "stderr", None)
    assert pm.correr_motor(["x", "--motor", str(motor), "c"]) is True
    assert "@@JSON@@" in salida.read_text(encoding="utf-8")


def test_el_archivo_principal_despacha_el_motor_antes_que_la_ventana(tmp_path):
    """De punta a punta: ejecutar el .pyw con --motor corre el motor y no abre nada."""
    motor = tmp_path / "motor_pdf.py"
    motor.write_text("print('@@JSON@@{\"ok\": true}')\n", encoding="utf-8")
    r = subprocess.run([sys.executable, str(RAIZ / "pdf_master.pyw"), "--motor", str(motor), "c"],
                       capture_output=True, text=True, timeout=60)
    assert r.returncode == 0, r.stderr
    assert "@@JSON@@" in r.stdout


# ------------------------------------------------------------- congelado: sin pip
def test_congelado_no_instala_nada(pm, monkeypatch):
    llamadas = []
    monkeypatch.setattr(pm.subprocess, "run", lambda *a, **k: llamadas.append(a) or None)
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    mensajes = []
    r = pm.python_con(("pymupdf_que_no_existe",), lambda t, d: mensajes.append(d))
    assert r is None and llamadas == []
    assert mensajes and "falta" in mensajes[0]
    # y los módulos que sí hay devuelven el propio ejecutable, sin tocar subprocess
    assert pm.python_con(("json",), lambda *a: None) == Path(sys.executable)
    assert llamadas == []


@pytest.mark.parametrize("congelado", [True, False])
def test_arrastrar_y_soltar_no_se_instala_solo(pm, app, monkeypatch, congelado):
    """Sin tkinterdnd2 no se lanza pip ni hilo alguno, ni con Python ni congelado."""
    monkeypatch.setattr(sys, "frozen", congelado, raising=False)
    monkeypatch.setattr(pm, "HAY_DND", False)
    hilos, procesos = [], []
    monkeypatch.setattr(pm.threading, "Thread", lambda *a, **k: hilos.append(k) or None)
    monkeypatch.setattr(pm.subprocess, "run", lambda *a, **k: procesos.append(a) or None)
    pm.App._preparar_dnd(app)
    assert hilos == [] and procesos == []
    assert not hasattr(pm.App, "_instalar_dnd")


def test_ayuda_del_exe_no_manda_a_pip(pm):
    for imagenes in (False, True):
        assert "pip" not in pm.texto_ayuda(imagenes, exe=True)
        assert "pip install" in pm.texto_ayuda(imagenes, exe=False)


def test_subproceso_congelado_se_llama_a_si_mismo(pm, monkeypatch):
    visto = {}

    def falso_run(orden, **kw):
        visto["orden"], visto["env"] = orden, kw.get("env")
        return subprocess.CompletedProcess(orden, 0, '@@JSON@@{"info": {}}\n', "")

    monkeypatch.setattr(pm.subprocess, "run", falso_run)
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    r = pm.pdf_op({"op": "info", "rutas": []}, lambda *a: None)
    assert r == {"info": {}}
    orden = visto["orden"]
    assert orden[0] == sys.executable and orden[1] == "--motor"
    assert orden[2].endswith("motor_pdf.py") and orden[3].endswith("cfg.json")
    assert "PDFMASTER_SALIDA" in visto["env"]


def test_subproceso_sin_congelar_usa_un_python(pm, monkeypatch):
    visto = {}

    def falso_run(orden, **kw):
        visto["orden"] = orden
        return subprocess.CompletedProcess(orden, 0, '@@JSON@@{"info": {}}\n', "")

    monkeypatch.setattr(pm.subprocess, "run", falso_run)
    monkeypatch.setattr(pm, "python_con", lambda *a, **k: Path("/usr/bin/python3"))
    monkeypatch.delattr(sys, "frozen", raising=False)
    assert pm.pdf_op({"op": "info", "rutas": []}, lambda *a: None) == {"info": {}}
    assert "--motor" not in visto["orden"]


def test_subproceso_congelado_lee_el_resultado_del_archivo(pm, monkeypatch):
    def falso_run(orden, **kw):
        Path(kw["env"]["PDFMASTER_SALIDA"]).write_text('@@JSON@@{"info": {"a": 1}}\n',
                                                       encoding="utf-8")
        return subprocess.CompletedProcess(orden, 0, "", "")

    monkeypatch.setattr(pm.subprocess, "run", falso_run)
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    assert pm.pdf_op({"op": "info", "rutas": []}, lambda *a: None) == {"info": {"a": 1}}


def test_no_hay_consola_negra_en_el_subproceso(pm):
    if pm.ES_WINDOWS:
        assert pm.NO_WINDOW == 0x08000000
    else:
        assert pm.NO_WINDOW == 0  # CREATE_NO_WINDOW solo existe en Windows


# ------------------------------------------------------------- ícono de ventana
def test_el_icono_de_la_ventana_cambia_con_el_tema(app_moderno):
    a = app_moderno
    a.update()
    assert a.icono_actual == "moderno" and a.tema == "moderno"
    a.cambiar_tema("retro")
    a.update()
    assert a.icono_actual == "retro"
    a.cambiar_tema("moderno")
    a.update()
    assert a.icono_actual == "moderno"


def test_iconphoto_se_aplica_a_la_ventana(app_moderno, monkeypatch):
    a = app_moderno
    llamadas = []
    monkeypatch.setattr(type(a), "iconphoto", lambda self, *x: llamadas.append(x), raising=False)
    a._poner_icono()
    por_defecto, *imagenes = llamadas[-1]
    assert por_defecto is True and len(imagenes) == 2
    assert sorted(i.width() for i in imagenes) == [32, 64]


def test_iconos_incrustados_son_png_del_tamano_indicado(pm):
    import base64
    import struct
    assert set(pm.ICONOS_B64) == {"moderno_64", "moderno_32", "retro_64", "retro_32"}
    for clave, datos in pm.ICONOS_B64.items():
        raw = base64.b64decode(datos)
        assert raw[:8] == b"\x89PNG\r\n\x1a\n"
        ancho, alto = struct.unpack(">II", raw[16:24])
        assert ancho == alto == int(clave.split("_")[1])


def test_app_user_model_id_no_rompe_fuera_de_windows(pm, monkeypatch):
    if not pm.ES_WINDOWS:
        assert pm.declarar_app_id() is False
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    assert pm.declarar_app_id() in (True, False)  # en Linux ctypes.windll no existe: no tira


def test_app_user_model_id_usa_el_identificador_del_programa(pm, monkeypatch):
    import types
    visto = []
    falso = types.SimpleNamespace(windll=types.SimpleNamespace(shell32=types.SimpleNamespace(
        SetCurrentProcessExplicitAppUserModelID=lambda i: visto.append(i))))
    monkeypatch.setitem(sys.modules, "ctypes", falso)
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    assert pm.declarar_app_id() is True and visto == ["PDFMaster.App"]


# ------------------------------------------------------------- generador del ícono
def test_icono_genera_ico_con_todos_los_tamanos(tmp_path):
    from PIL import Image
    sys.path.insert(0, str(RAIZ / "herramientas"))
    try:
        import icono
    finally:
        sys.path.remove(str(RAIZ / "herramientas"))
    icono.generar(tmp_path)
    ico = Image.open(tmp_path / "pdf_master.ico")
    assert sorted(ico.ico.sizes()) == [(t, t) for t in (16, 20, 24, 32, 40, 48, 64, 128, 256)]
    assert Image.open(tmp_path / "pdf_master.png").size == (256, 256)
    retro = Image.open(tmp_path / "pdf_master_retro.png")
    assert retro.size == (64, 64)
    assert any(g > 200 and r < 100 for r, g, b in retro.convert("RGB").getdata())  # verde fósforo
    for t in (16, 32, 256):  # no está vacío ni transparente
        assert ico.ico.getimage((t, t)).convert("RGBA").getextrema()[3][1] == 255


def test_los_iconos_del_repositorio_estan_al_dia():
    """docs/icono/pdf_master.ico existe y trae todos los tamaños (lo usa el build)."""
    from PIL import Image
    ico = Image.open(RAIZ / "docs" / "icono" / "pdf_master.ico")
    assert len(ico.ico.sizes()) == 9


def test_la_lista_de_reglas_abrevia_la_ruta_como_la_ventana_principal(app_moderno):
    larga = str(Path("/Users/runneradmin/AppData/Local/Temp/tmpab12cd34/Facultad/Física II"))
    texto = app_moderno._texto_regla({"carpeta": larga, "accion": "fusionar"})
    assert "tmpab12cd34" not in texto and "Facultad" in texto and "…" in texto


# ------------------------------------------------------------- configuración y verificación
def test_guardar_config_registra_el_fallo_sin_cartel(pm, monkeypatch, tmp_path, carteles_sin_bloquear):
    monkeypatch.setattr(pm, "CONFIG", tmp_path / "no_existe" / "cfg.json")
    monkeypatch.setattr(pm, "LOG_ERRORES", tmp_path / "pdf_master_error.log")
    pm.guardar_config({"a": 1})
    assert "No se pudo guardar la configuración" in (tmp_path / "pdf_master_error.log").read_text(
        encoding="utf-8")
    assert carteles_sin_bloquear == []


def test_pip_con_versiones_acotadas(pm):
    assert pm.PAQUETES_PIP["pymupdf"] == "pymupdf>=1.24,<3"
    assert pm.PAQUETES_PIP["PIL"] == "pillow>=10,<14"


class _Resp:
    def __init__(self, datos, largo=None):
        self._d, self.headers = datos, {"Content-Length": str(len(datos))}

    def read(self, n=-1):
        d, self._d = self._d, b""
        return d

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def _simular_descarga(pm, monkeypatch, sha_texto):
    """Descarga falsa de 101 MB; el .sha256 devuelve sha_texto (o falla si es None)."""
    contenido = b"x" * (101 * 2**20)
    pedidos, instalados = [], []

    def pedir(url, timeout=60):
        pedidos.append(url)
        if url.endswith(".sha256"):
            if sha_texto is None:
                raise pm.urllib.error.URLError("sin red")
            return _Resp(sha_texto.encode())
        return _Resp(contenido)

    monkeypatch.setattr(pm, "_pedir", pedir)
    monkeypatch.setattr(pm, "_versiones_disponibles", lambda: ["25.8.0"])
    monkeypatch.setattr(pm, "_arquitectura", lambda: ("x86_64", "Win_x86-64"))
    monkeypatch.setattr(pm, "_instalar_msi", lambda msi, emit: instalados.append(msi) or "ok")
    import hashlib
    return hashlib.sha256(contenido).hexdigest(), instalados


def _emisor(respuesta, eventos):
    def emit(tipo, dato):
        eventos.append((tipo, dato))
        if tipo == "confirmar":
            dato[2].append(respuesta)
            dato[3].set()
    return emit


def test_msi_sin_hash_y_usuario_dice_no_no_se_ejecuta(pm, monkeypatch):
    _, instalados = _simular_descarga(pm, monkeypatch, None)
    eventos = []
    assert pm._por_msi(_emisor(False, eventos)) == "rechazado"
    assert instalados == []
    assert [t for t, _ in eventos].count("confirmar") == 1


def test_msi_sin_hash_y_usuario_dice_si_se_instala(pm, monkeypatch):
    _, instalados = _simular_descarga(pm, monkeypatch, None)
    assert pm._por_msi(_emisor(True, [])) == "ok"
    assert len(instalados) == 1


def test_msi_con_hash_correcto_no_pregunta(pm, monkeypatch):
    sha, instalados = _simular_descarga(pm, monkeypatch, "")
    monkeypatch.setattr(pm, "_pedir", lambda url, timeout=60: (
        _Resp((sha + "  x.msi").encode()) if url.endswith(".sha256") else _Resp(b"x" * (101 * 2**20))))
    eventos = []
    assert pm._por_msi(_emisor(False, eventos)) == "ok"
    assert len(instalados) == 1 and "confirmar" not in [t for t, _ in eventos]


def test_msi_con_hash_incorrecto_no_se_ejecuta(pm, monkeypatch):
    _, instalados = _simular_descarga(pm, monkeypatch, "0" * 64)
    eventos = []
    with pytest.raises(RuntimeError):
        pm._por_msi(_emisor(True, eventos))
    assert instalados == [] and "confirmar" not in [t for t, _ in eventos]


def test_instalar_libreoffice_rechazado_avisa_y_abre_la_web(pm, monkeypatch):
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    monkeypatch.setattr(pm, "_por_msi", lambda emit: "rechazado")
    monkeypatch.setattr(pm, "_por_winget", lambda emit: pytest.fail("no debe seguir con winget"))
    eventos = []
    assert pm.instalar_libreoffice(lambda t, d: eventos.append((t, d))) is False
    assert ("abrir_web", pm.URL_PAGINA) in eventos
