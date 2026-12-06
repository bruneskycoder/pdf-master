"""Los dos temas: moderno (por defecto, el que se muestra) y retro (escondido), el cambio entre
ellos, el contraste de las paletas y las ventanas secundarias en moderno.
Se saltea si no hay pantalla (en Linux, correr con xvfb-run)."""
import json
import sys
import time
import types

import pytest

tk = pytest.importorskip("tkinter")
from test_gui import app, app_moderno  # noqa: E402,F401  (los fixtures de la ventana principal)


@pytest.fixture(autouse=True)
def paleta_de_origen(pm):
    yield
    pm.cargar_tema({"tema": "retro"})


def _esperar(app, condicion, segundos=6):
    fin = time.time() + segundos
    while time.time() < fin and not condicion():
        app.update()
        time.sleep(0.02)
    return condicion()


def _tipear(app, teclas):
    """Simula teclas sobre la ventana principal (llama al manejador, como lo haría Tk)."""
    for k in teclas:
        app._tecla_secreta(types.SimpleNamespace(keysym=k, widget=app))


KONAMI = ["Up", "Up", "Down", "Down", "Left", "Right", "Left", "Right", "b", "a"]


def _crear_archivos(tmp_path, nombres=("TP 2.pdf", "TP 10.pdf", "Apunte.docx")):
    carpeta = tmp_path / "Año 2026"
    carpeta.mkdir()
    for n in nombres:
        (carpeta / n).write_bytes(b"x")
    return [str(carpeta / n) for n in nombres]


# ------------------------------------------------------------------ el tema por defecto
def test_el_tema_por_defecto_es_moderno(pm, app_moderno):
    assert pm.tema_de({}) == "moderno"
    assert pm.tema_de({"tema": "cualquier cosa"}) == "moderno"
    assert pm.tema_de({"tema": "retro"}) == "retro"
    assert app_moderno.tema == "moderno"
    assert pm.BG == pm.PALETAS["claro"]["BG"]  # en Linux, la apariencia automática es clara
    assert app_moderno.fam == app_moderno.fam_titulo != "VT323"
    assert "Share Tech Mono" not in (app_moderno.fam, app_moderno.fam_mono)


def test_moderno_no_tiene_nada_de_lo_satirico(app_moderno):
    a = app_moderno
    assert (a.teatro, a.hackeo, a.arranque, a.crt, a.doctor, a.guion) == (None,) * 6
    assert a.efectos == "apagados"
    assert not hasattr(a, "enc") and not hasattr(a, "lbl_sis")
    # no hay tareas programadas de la sátira (reposo, reloj, latido del doctor, ataques)
    tareas = []
    for t in a.tk.splitlist(a.tk.call("after", "info")):
        tareas.append(str(a.tk.call("after", "info", t)))
    for prohibida in ("reposo", "_tic", "latido", "ataque", "falla", "saludar", "Arranque"):
        assert not any(prohibida in t for t in tareas), (prohibida, tareas)
    a.update()
    a._iniciar(lambda emit: None, ())  # trabajar tampoco levanta pantallas de efectos
    a.update()
    assert a.teatro is None and a.hackeo is None


def test_convertir_en_moderno_arranca_directo(app_moderno, pm, tmp_path, monkeypatch):
    a = app_moderno
    a.agregar_rutas(_crear_archivos(tmp_path, ("A.pdf", "B.pdf")))
    a.v_fusionar.set(True)
    llamadas = []
    monkeypatch.setattr(a, "_iniciar", lambda f, args: llamadas.append((f, args)))
    monkeypatch.setattr(pm, "Hackeo", lambda *x, **k: pytest.fail("no hay modo intrusión"))
    a.convertir()
    assert len(llamadas) == 1 and llamadas[0][0] is pm.trabajo
    assert a.hackeo is None
    assert a.v_status.get() == "Trabajando…"


# ------------------------------------------------------------------------- contraste
def _luz(h):
    c = [int(h[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


def _contraste(a, b):
    la, lb = sorted((_luz(a), _luz(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


# (texto, fondo): todos los pares en los que el programa pone texto
PARES = [("FG", "BG"), ("FG", "PANEL"), ("FG", "PANEL2"), ("FG", "ACENTO_OSC"), ("FG", "RESALTE"),
         ("GRIS", "BG"), ("GRIS", "PANEL"), ("GRIS", "PANEL2"),
         ("ACENTO", "BG"), ("ACENTO", "PANEL"), ("ACENTO", "ACENTO_OSC"),
         ("ACENTO2", "BG"), ("ACENTO2", "PANEL"),
         ("TINTA", "ACENTO"), ("TINTA", "ACENTO2"), ("TINTA", "ACENTO3"), ("TINTA", "AMBAR"),
         ("ROJO", "BG"), ("ROJO", "PANEL"), ("VERDE", "BG"), ("VERDE", "PANEL"),
         ("AMBAR", "BG"), ("AMBAR", "PANEL")]


@pytest.mark.parametrize("paleta", ["claro", "oscuro"])
def test_contraste_wcag_de_las_paletas_modernas(pm, paleta):
    p = pm.PALETAS[paleta]
    fallan = {f"{t} sobre {f}": round(_contraste(p[t], p[f]), 2) for t, f in PARES
              if _contraste(p[t], p[f]) < 4.5}
    assert not fallan, fallan


def test_contraste_del_tema_retro(pm):
    p = pm.PALETAS["retro"]
    for t, f in (("FG", "BG"), ("GRIS", "BG"), ("ACENTO", "BG"), ("VERDE", "BG"), ("ROJO", "BG"),
                 ("AMBAR", "BG"), ("TINTA", "ACENTO")):
        assert _contraste(p[t], p[f]) >= 4.5, (t, f)


def test_las_paletas_tienen_todos_los_nombres(pm):
    for nombre, paleta in pm.PALETAS.items():
        assert set(paleta) == set(pm.NOMBRES_PALETA), nombre


# --------------------------------------------------------------------- claro u oscuro
def _falso_winreg(monkeypatch, pm, valor):
    fake = types.ModuleType("winreg")
    fake.HKEY_CURRENT_USER = 1
    fake.OpenKey = lambda *a: "clave"
    fake.QueryValueEx = lambda clave, nombre: (valor, 4) if nombre == "AppsUseLightTheme" else 1 / 0
    fake.CloseKey = lambda clave: None
    monkeypatch.setitem(sys.modules, "winreg", fake)
    monkeypatch.setattr(pm, "ES_WINDOWS", True)


def test_apariencia_automatica_sigue_a_windows(pm, monkeypatch):
    _falso_winreg(monkeypatch, pm, 0)
    assert pm.paleta_de({}) == "oscuro"
    assert pm.paleta_de({"apariencia": "auto"}) == "oscuro"
    assert pm.paleta_de({"apariencia": "claro"}) == "claro"
    pm.cargar_tema({})
    assert pm.BG == pm.PALETAS["oscuro"]["BG"] and pm.TEMA_OSCURO is True
    _falso_winreg(monkeypatch, pm, 1)
    assert pm.paleta_de({}) == "claro"
    assert pm.paleta_de({"apariencia": "oscuro"}) == "oscuro"
    pm.cargar_tema({})
    assert pm.BG == pm.PALETAS["claro"]["BG"] and pm.TEMA_OSCURO is False
    assert pm.paleta_de({"tema": "retro"}) == "retro"  # retro no depende de Windows


def test_apariencia_si_falla_el_registro_o_no_es_windows(pm, monkeypatch):
    monkeypatch.setattr(pm, "ES_WINDOWS", False)
    assert pm.paleta_de({}) == "claro"
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    monkeypatch.setitem(sys.modules, "winreg", None)  # import falla
    assert pm.windows_usa_tema_oscuro() is False


def test_apariencia_desde_el_menu(app_moderno, pm):
    a = app_moderno
    a.v_apariencia.set("oscuro")
    a._cambiar_apariencia()
    a.update()
    assert pm.BG == pm.PALETAS["oscuro"]["BG"] and a.tema == "moderno"
    assert str(a.cget("background")).lower() == pm.PALETAS["oscuro"]["BG"].lower()
    assert json.loads(pm.CONFIG.read_text(encoding="utf-8"))["apariencia"] == "oscuro"
    a.v_apariencia.set("claro")
    a._cambiar_apariencia()
    assert pm.BG == pm.PALETAS["claro"]["BG"]


# ---------------------------------------------------------------------- textos del tema
def test_tx_saca_corchetes_y_mayusculas_solo_en_moderno(pm):
    antes = pm.TEMA_ACTUAL[0]
    try:
        pm.TEMA_ACTUAL[0] = "retro"
        assert pm.tx("[ + AGREGAR FOTOS ]") == "[ + AGREGAR FOTOS ]"
        pm.TEMA_ACTUAL[0] = "moderno"
        for original, esperado in (("[ + AGREGAR FOTOS ]", "Agregar fotos"),
                                   ("[ CONVERTIR A PDF ]", "Convertir a PDF"),
                                   ("[Quitar regla]", "Quitar regla"), ("[A+]", "A+"),
                                   ("LECTOR DE MARKDOWN", "Lector de Markdown"),
                                   ("ESCÁNER DE DOCUMENTOS", "Escáner de documentos"),
                                   ("[ ABRIR… ]", "Abrir…")):
            assert pm.tx(original) == esperado
    finally:
        pm.TEMA_ACTUAL[0] = antes


# ------------------------------------------------------------------ el código escondido
def test_konami_activa_el_modo_retro(app_moderno, pm):
    a = app_moderno
    _tipear(a, KONAMI)
    assert a.tema == "retro" and a.transicion is not None  # empieza el encendido de CRT
    assert pm.BG == pm.PALETAS["retro"]["BG"]
    assert _esperar(a, lambda: a.transicion is None)
    assert a.doctor is not None and a.guion is not None
    assert json.loads(pm.CONFIG.read_text(encoding="utf-8"))["tema"] == "retro"


def test_konami_acepta_mayusculas(app_moderno):
    _tipear(app_moderno, KONAMI[:8] + ["B", "A"])
    assert app_moderno.tema == "retro"


def test_konami_con_eventos_reales(app_moderno):
    a = app_moderno
    a.deiconify()
    a.focus_force()
    a.update()
    if a.focus_get() is None:
        pytest.skip("este entorno no da foco a la ventana")
    for k in KONAMI:
        a.event_generate("<KeyPress>", keysym=k)
        a.update()
    assert a.tema == "retro"


@pytest.mark.parametrize("palabra", [["f", "o", "s", "f", "o", "r", "o"],
                                     ["F", "oacute", "s", "f", "oacute", "r", "o"]])
def test_la_palabra_fosforo_activa_retro(app_moderno, palabra):
    a = app_moderno
    _tipear(a, ["x", "q"] + palabra)  # con teclas de más antes
    assert a.tema == "retro"


def test_una_palabra_incompleta_o_en_un_campo_no_hace_nada(app_moderno):
    a = app_moderno
    _tipear(a, list("fosfor"))
    assert a.tema == "moderno"
    entrada = tk.Entry(a)
    for k in list("fosforo"):
        a._tecla_secreta(types.SimpleNamespace(keysym=k, widget=entrada))
    assert a.tema == "moderno"
    entrada.destroy()


def test_el_codigo_no_se_activa_mientras_se_trabaja(app_moderno):
    a = app_moderno
    a.trabajando = True
    _tipear(a, KONAMI)
    assert a.tema == "moderno"


def test_en_retro_el_codigo_y_la_palabra_moderno_vuelven(app, pm):
    assert app.tema == "retro"
    _tipear(app, KONAMI)
    assert app.tema == "moderno" and app.transicion is None  # sin animación
    assert (app.teatro, app.hackeo, app.arranque, app.crt, app.doctor) == (None,) * 5
    app.cambiar_tema("retro")
    _tipear(app, list("moderno"))
    assert app.tema == "moderno"
    assert json.loads(pm.CONFIG.read_text(encoding="utf-8"))["tema"] == "moderno"


def test_en_retro_el_menu_tiene_volver_al_modo_normal(app):
    etiquetas = [app.menu_mas.entrycget(i, "label").strip()
                 for i in range(app.menu_mas.index("end") + 1)
                 if app.menu_mas.type(i) in ("command", "cascade")]
    assert "Volver al modo normal" in etiquetas
    app.menu_mas.invoke([i for i in range(app.menu_mas.index("end") + 1)
                         if app.menu_mas.type(i) == "command"
                         and "Volver al modo normal" in app.menu_mas.entrycget(i, "label")][0])
    assert app.tema == "moderno"


def test_el_menu_moderno_no_da_pistas(app_moderno):
    m = app_moderno.menu_mas
    textos = " ".join(m.entrycget(i, "label").lower() for i in range(m.index("end") + 1)
                      if m.type(i) in ("command", "cascade"))
    for pista in ("retro", "fósforo", "fosforo", "konami", "efectos", "secreto", "oculto"):
        assert pista not in textos


def test_el_doctor_celebra_que_lo_encontraron(app_moderno, pm):
    a = app_moderno
    a.v_doctor.set(True)
    _tipear(a, list("fosforo"))
    assert a.doctor.hallazgo is True
    assert _esperar(a, lambda: a.transicion is None)
    a.doctor.saludar()
    assert _esperar(a, lambda: a.v_sis.get() in pm.GuionDoctor.HALLAZGO, 10)
    assert a.lbl_pref.cget("text") == "DR.FÓSFORO>"


def test_las_frases_nuevas_del_doctor_cumplen_el_formato(pm):
    assert len(pm.GuionDoctor.HALLAZGO) >= 3
    assert all(len(f) <= 96 and "{" not in f for f in pm.GuionDoctor.HALLAZGO)


# ------------------------------------------------------------------- cambio de tema
def test_cambiar_de_tema_conserva_archivos_y_opciones(app_moderno, pm, tmp_path):
    a = app_moderno
    rutas = _crear_archivos(tmp_path)
    a.agregar_rutas(rutas)
    pdf = a.archivos[0]
    a.rangos[pdf] = "1-2"
    a.v_fusionar.set(True)
    a.v_nombre.set("Mi unión")
    a.v_salida_modo.set("subcarpeta")
    a.v_blanco.set(False)
    a.tabla.selection_set(["0", "2"])
    a.v_status.set("Trabajando…")
    a._log("OK  uno.docx")
    antes = list(a.archivos)
    a._alternar_log()
    for destino in ("retro", "moderno", "retro"):
        a.cambiar_tema(destino)
        a.update()
        assert a.tema == destino
        assert a.archivos == antes and a.rangos == {pdf: "1-2"}
        assert (a.v_fusionar.get(), a.v_nombre.get(), a.v_salida_modo.get(), a.v_blanco.get()) \
            == (True, "Mi unión", "subcarpeta", False)
        assert len(a.tabla.get_children()) == 3 and a._marcados_idx() == [0, 2]
        assert a.fr_fusion.winfo_ismapped()
        assert a.log_visible and "OK  uno.docx" in a.log.get("1.0", "end")
        assert "Se guardan en" in a.v_destino.get() and "Mi unión.pdf" in a.v_destino.get()
        assert str(a.cget("background")).lower() == pm.BG.lower()


def test_cambiar_de_tema_cierra_las_ventanas_secundarias(app_moderno):
    a = app_moderno
    a.abrir_herramientas()
    a.abrir_auto()
    a.update()
    ventanas = [a._win_herr, a._win_auto]
    a.cambiar_tema("retro")
    assert not any(v.winfo_exists() for v in ventanas)
    assert a._win_herr is None and a._win_auto is None
    a.abrir_herramientas()  # y se pueden volver a abrir
    a.update()
    assert a._win_herr.winfo_exists()


def test_la_eleccion_se_guarda_y_se_lee_al_abrir(app_moderno, pm):
    app_moderno.cambiar_tema("retro")
    assert json.loads(pm.CONFIG.read_text(encoding="utf-8"))["tema"] == "retro"
    assert pm.tema_de(pm.cargar_config()) == "retro"
    app_moderno.cambiar_tema("moderno")
    assert pm.tema_de(pm.cargar_config()) == "moderno"
    app_moderno.cambiar_tema("inventado")  # se ignora
    assert app_moderno.tema == "moderno"


def test_cambiar_de_tema_durante_un_trabajo_conserva_el_estado(app_moderno):
    a = app_moderno
    a.trabajando = True
    a.barra.config(maximum=5, value=3)
    a.cambiar_tema("retro")
    assert str(a.btn_conv.cget("state")) == "disabled"
    assert (a.barra.cget("maximum"), a.barra.cget("value")) == (5, 3)
    a.trabajando = False


# ------------------------------------------------- ventanas secundarias en moderno
def test_ventanas_secundarias_abren_en_moderno(app_moderno, pm, hacer_pdf, tmp_path):
    from test_escaner import hoja_sintetica
    a = app_moderno
    a.abrir_herramientas()
    a.abrir_auto()
    a.update()
    assert a._win_herr.winfo_exists() and a._win_auto.winfo_exists()
    md = tmp_path / "nota.md"
    md.write_text("# Título\n\nTexto con `código` y **negrita**.\n\n```\nx = 1\n```\n",
                  encoding="utf-8")
    a.abrir_markdown(str(md))
    a.update()
    lector = a._win_md
    assert _esperar(a, lambda: "Título" in lector.caja.get("1.0", "end"))
    fuentes = lector.f
    assert fuentes["base"].actual("family") != a.fam_mono or a.fam == a.fam_mono
    assert fuentes["code"].actual("size") <= fuentes["base"].actual("size")
    assert fuentes["h1"].actual("size") > fuentes["base"].actual("size")
    a.abrir_escaner()
    a.update()
    esc = a._win_esc
    esc.agregar_fotos([str(hoja_sintetica(tmp_path / "f.png"))])
    assert _esperar(a, lambda: len(esc.fotos) == 1)
    esc.crear_pdf()
    a.update()
    assert esc.dialogo.winfo_exists()
    esc.dialogo.destroy()
    esc.destroy()
    pdf = hacer_pdf("doc.pdf", 3)
    pm.DialogoPaginas(a, pdf)
    a.update()
    for w in a.winfo_children():
        if isinstance(w, tk.Toplevel):
            w.destroy()


def test_las_ventanas_secundarias_no_tienen_corchetes_en_moderno(app_moderno):
    a = app_moderno
    a.abrir_herramientas()
    a.abrir_auto()
    a.update()
    for raiz in (a, a._win_herr, a._win_auto):
        for w in _todos(raiz):
            if isinstance(w, tk.Widget) and w.winfo_class() == "TButton":
                texto = str(w.cget("text"))
                assert not texto.startswith("[") and texto != texto.upper() or len(texto) <= 3, texto


def _todos(w):
    yield w
    for h in w.winfo_children():
        yield from _todos(h)


def test_el_boton_primario_es_el_unico_con_acento(app_moderno):
    a = app_moderno
    acentuados = [w for w in _todos(a) if w.winfo_class() == "TButton"
                  and str(w.cget("style")) == "Accent.TButton"]
    assert acentuados == [a.btn_conv]
    assert a.btn_conv.cget("text") == "Convertir a PDF"
    textos = [str(w.cget("text")) for w in _todos(a) if w.winfo_class() in ("TButton", "TCheckbutton")]
    assert textos and not any(t.startswith("[") for t in textos)
    assert not any(t == t.upper() and len(t) > 3 for t in textos)


def test_el_registro_esta_oculto_y_se_muestra_con_ver_detalles(app_moderno):
    a = app_moderno
    a.update()
    assert not a.log_visible and not a.fr_log.winfo_ismapped()
    assert a.btn_detalles.cget("text") == "Ver detalles"
    a.btn_detalles.invoke()
    a.update()
    assert a.log_visible and a.fr_log.winfo_ismapped()
    assert a.btn_detalles.cget("text") == "Ocultar detalles"


def test_zona_vacia_y_lista_en_moderno(app_moderno, tmp_path):
    a = app_moderno
    a.update()
    assert a.vacio.winfo_ismapped() and not a.fr_lista.winfo_ismapped()
    a.agregar_rutas(_crear_archivos(tmp_path))
    a.update()
    assert a.fr_lista.winfo_ismapped() and not a.vacio.winfo_ismapped()
    assert a.v_estado.get() == "3 de 3 marcados"
    a.vaciar()
    a.update()
    assert a.vacio.winfo_ismapped()


# ----------------------------------------------------------- layout de la ventana principal
@pytest.mark.parametrize("app_moderno", [1.0], indirect=True)
@pytest.mark.parametrize("alto,minimo", [(790, 5), (700, 4)])
def test_layout_moderno_filas_enteras_y_acciones_visibles(app_moderno, tmp_path, alto, minimo):
    a = app_moderno
    a.geometry(f"920x{alto}")
    a.update()
    a.agregar_rutas(_crear_archivos(tmp_path, tuple(f"Doc {i}.docx" for i in range(9))))
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    zona = a.fr_lista.master.master  # el marco de la tarjeta de archivos
    assert a.fr_acciones.winfo_ismapped()
    assert a.fr_acciones.winfo_rooty() + a.fr_acciones.winfo_height() <= \
        zona.winfo_rooty() + zona.winfo_height()
    filas = int(a.tabla.cget("height"))
    assert filas >= minimo, filas
    assert (a.cuerpo_tabla.winfo_height() - a._alto_cabecera) % a._alto_fila == 0
    assert a.cuerpo_tabla.winfo_height() <= a.fr_tabla.winfo_height()
    fondo = a.winfo_rooty() + a.winfo_height()
    for w in _todos(a):
        if isinstance(w, tk.Toplevel) or not w.winfo_ismapped():
            continue
        assert w.winfo_rooty() + w.winfo_height() <= fondo, (w, w.winfo_class())
    # las tarjetas de guardar y unir van lado a lado, iguales, con 16 px entre ellas
    izq, der = a.btn_abrir.master.master.master.master, a.chk_fusion.master.master
    assert abs(izq.winfo_width() - der.winfo_width()) <= 1
    assert izq.winfo_rooty() == der.winfo_rooty()
    assert der.winfo_rootx() - (izq.winfo_rootx() + izq.winfo_width()) == 16


def test_la_barra_de_progreso_solo_se_ve_trabajando(app_moderno):
    a = app_moderno
    a.update()
    assert a.barra.visible is False and not a.barra.find_all()
    a._iniciar(lambda emit: None, ())
    a.update()
    assert a.barra.visible is True and a.barra.find_all()
    a.cola.put(("fin", "Listo."))
    assert _esperar(a, lambda: not a.trabajando)
    assert a.barra.visible is False and not a.barra.find_all()


def test_estado_de_trabajo_en_moderno(app_moderno):
    a = app_moderno
    a._iniciar(lambda emit: None, ())
    for ev in (("max", 5), ("prog", 3), ("log", "OK  TP 2 - Señales y sistemas.docx")):
        a.cola.put(ev)
    esperado = "Convirtiendo 3 de 5 · TP 2 - Señales y sistemas.docx"
    assert _esperar(a, lambda: a.v_status.get() == esperado), a.v_status.get()
    a.cola.put(("fin", "Listo."))
    assert _esperar(a, lambda: not a.trabajando)
    assert a.v_status.get().startswith("Listo: 1 PDF en ") and a.v_status.get().endswith(" s")
    assert str(a.lbl_status.cget("style")) == "Muted.TLabel"
    a._iniciar(lambda emit: None, ())
    a.cola.put(("log", "ERROR  x.docx: dañado"))
    a.cola.put(("fin", "Listo."))
    assert _esperar(a, lambda: not a.trabajando)
    assert a.v_status.get() == "Terminó con errores: mirá los detalles"
    assert str(a.lbl_status.cget("style")) == "Error.TLabel"


def test_barras_de_desplazamiento_finas_y_sin_flechas(app_moderno):
    st = tk.ttk.Style(app_moderno)
    assert int(st.lookup("Vertical.TScrollbar", "arrowsize")) <= 10
    assert "arrow" not in str(st.layout("Vertical.TScrollbar")).lower()


def test_resaltado_del_lector_en_moderno(app_moderno, pm, tmp_path):
    a = app_moderno
    md = tmp_path / "n.md"
    md.write_text("# Hola\n\nhola mundo hola\n", encoding="utf-8")
    a.abrir_markdown(str(md))
    a.update()
    w = a._win_md
    assert _esperar(a, lambda: "mundo" in w.caja.get("1.0", "end"))
    assert w.caja.tag_cget("hallazgo", "background") == pm.PALETAS["claro"]["RESALTE"]
    assert w.caja.tag_cget("actual", "foreground") == pm.PALETAS["claro"]["ACENTO"]


# ------------------------------------------------------------- escala de pantalla (DPI)
def _revisar_layout(a, minimo_filas):
    zona = a.fr_lista.master.master
    assert a.fr_acciones.winfo_ismapped()
    assert a.fr_acciones.winfo_rooty() + a.fr_acciones.winfo_height() <= \
        zona.winfo_rooty() + zona.winfo_height()
    filas = int(a.tabla.cget("height"))
    assert filas >= minimo_filas, (filas, a.winfo_height(), a.winfo_screenheight())
    assert (a.cuerpo_tabla.winfo_height() - a._alto_cabecera) % a._alto_fila == 0
    assert a.cuerpo_tabla.winfo_height() <= a.fr_tabla.winfo_height()
    fondo, derecha = a.winfo_rooty() + a.winfo_height(), a.winfo_rootx() + a.winfo_width()
    # la página (tarjetas) puede desplazarse: ahí se pide que se pueda llegar a todo
    pagina = set(_todos(a.medio))
    region = [float(v) for v in a.lienzo.cget("scrollregion").split()]
    pedido = a.medio.winfo_reqheight()
    assert region[3] - region[1] >= pedido, (region, pedido)
    assert a._barra_visible == (pedido > a.lienzo.winfo_height())
    assert a.barra_pagina.winfo_ismapped() == a._barra_visible
    for w in _todos(a):
        if isinstance(w, tk.Toplevel) or not w.winfo_ismapped():
            continue
        if w in pagina:
            assert w.winfo_rooty() - a.medio.winfo_rooty() + w.winfo_height() <= region[3], (
                w, w.winfo_class())
            if not a._barra_visible:  # sin barra, todo tiene que estar a la vista
                assert w.winfo_rooty() + w.winfo_height() <= fondo, (w, w.winfo_class())
            continue
        assert w.winfo_rooty() + w.winfo_height() <= fondo, (w, w.winfo_class())
        assert w.winfo_rootx() + w.winfo_width() <= derecha, (w, w.winfo_class())
    # la fila de acciones (Ver detalles / Convertir) siempre a la vista
    for b in (a.btn_conv, a.btn_detalles):
        assert b.winfo_ismapped()
        assert b.winfo_rooty() + b.winfo_height() <= fondo
    assert filas >= 2  # nunca menos de dos filas
    return filas


def filas_exigidas(a):
    """Criterio por alto lógico de la pantalla (alto / escala): desde 860, cinco filas; desde
    600, tres; por debajo, dos. Lo que no entre se resuelve desplazando la página."""
    logico = a.winfo_screenheight() / a.escala
    return 5 if logico >= 860 else 3 if logico >= 600 else 2


def _con_archivos(a, tmp_path):
    a.agregar_rutas(_crear_archivos(tmp_path, tuple(f"Doc {i}.docx" for i in range(9))))
    for _ in range(3):
        a.update()
        time.sleep(0.05)


@pytest.mark.parametrize("app_moderno", [1.0, 1.25, 1.5], indirect=True)
def test_layout_moderno_a_cada_escala_con_el_tamano_por_defecto(app_moderno, pm, tmp_path):
    import tkinter.font as tkfont
    a = app_moderno
    assert a.escala == pm.ESCALA[0] == float(a.tk.call("tk", "scaling")) / (96 / 72) or \
        abs(a.escala - float(a.tk.call("tk", "scaling")) * 72 / 96) < 0.01
    _con_archivos(a, tmp_path)
    _revisar_layout(a, filas_exigidas(a))
    linea = tkfont.Font(root=a, family=a.fam, size=10).metrics("linespace")
    assert a._alto_fila >= linea + 8
    izq, der = a.btn_abrir.master.master.master.master, a.chk_fusion.master.master
    assert abs(izq.winfo_width() - der.winfo_width()) <= 1
    assert izq.winfo_rooty() == der.winfo_rooty()
    assert der.winfo_rootx() - (izq.winfo_rootx() + izq.winfo_width()) == pm.px(16)
    assert a.barra.winfo_reqheight() == pm.px(4)


@pytest.mark.parametrize("app_moderno", [1.0, 1.25, 1.5], indirect=True)
def test_el_minimo_de_la_ventana_garantiza_tres_filas_y_las_acciones(app_moderno, tmp_path):
    a = app_moderno
    _con_archivos(a, tmp_path)
    ancho, alto = a.minsize()
    a.geometry(f"{ancho}x{alto}")
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    _revisar_layout(a, min(3, filas_exigidas(a)))


@pytest.mark.parametrize("app_moderno", [1.0, 1.25, 1.5], indirect=True)
def test_desplegar_unir_agranda_la_ventana_y_todo_sigue_a_la_vista(app_moderno, tmp_path):
    a = app_moderno
    _con_archivos(a, tmp_path)
    alto0 = a.winfo_height()
    a.v_fusionar.set(True)
    a._alternar_fusion()
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    assert a.winfo_height() >= alto0
    _revisar_layout(a, filas_exigidas(a))  # Unir abierto: mismo criterio, la página se desplaza
    a.v_fusionar.set(False)
    a._alternar_fusion()
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    assert a.winfo_height() == alto0
    _revisar_layout(a, filas_exigidas(a))


@pytest.mark.parametrize("app_moderno", [1.5], indirect=True)
def test_los_indicadores_y_la_zona_vacia_se_escalan(app_moderno, pm):
    a = app_moderno
    assert a.vacio.winfo_reqheight() == pm.px(190)
    assert all(int(i.width()) == round(26 * 1.5) for i in a._imgs_ind)


def test_retro_no_se_escala(app, pm):
    assert app.escala == 1.0 and pm.ESCALA[0] == 1.0 and pm.px(32) == 32
    assert abs(float(app.tk.call("tk", "scaling")) - 96 / 72) < 0.01


def test_la_ventana_declara_dpi_en_windows_y_no_rompe_fuera(pm, monkeypatch):
    llamadas = []
    falso = types.ModuleType("ctypes")
    falso.windll = types.SimpleNamespace(
        shcore=types.SimpleNamespace(SetProcessDpiAwareness=lambda v: llamadas.append(("shcore", v))),
        user32=types.SimpleNamespace(SetProcessDPIAware=lambda: llamadas.append("user32")))
    monkeypatch.setitem(sys.modules, "ctypes", falso)
    monkeypatch.setattr(pm, "ES_WINDOWS", False)
    assert pm.declarar_dpi() is False and llamadas == []
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    assert pm.declarar_dpi() is True and llamadas == [("shcore", 1)]
    llamadas.clear()

    def falla(v):
        raise OSError("sin shcore")
    falso.windll.shcore.SetProcessDpiAwareness = falla
    assert pm.declarar_dpi() is True and llamadas == ["user32"]  # reserva
    falso.windll.user32.SetProcessDPIAware = lambda: 1 / 0
    assert pm.declarar_dpi() is False  # ninguna sirve: no se rompe
    monkeypatch.setitem(sys.modules, "ctypes", None)  # ni ctypes
    assert pm.declarar_dpi() is False


def test_la_app_declara_dpi_antes_de_crear_la_ventana(pm, tmp_path, monkeypatch):
    from test_gui import _crear_app
    llamadas = []
    monkeypatch.setattr(pm, "declarar_dpi", lambda: llamadas.append(1))
    a = _crear_app(pm, tmp_path, monkeypatch, "{}")
    try:
        assert llamadas == [1]
    finally:
        a.destroy()
        pm.ESCALA[0] = 1.0


@pytest.mark.parametrize("app_moderno", [1.5], indirect=True)
def test_la_pagina_se_desplaza_cuando_no_entra_y_la_rueda_respeta_la_tabla(app_moderno, tmp_path):
    a = app_moderno
    _con_archivos(a, tmp_path)
    a.v_fusionar.set(True)
    a._alternar_fusion()
    a.geometry(f"{a.winfo_width()}x{a.minsize()[1]}")  # chica: no puede entrar todo
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    pedido = a.medio.winfo_reqheight()
    if pedido <= a.lienzo.winfo_height():
        pytest.skip("la pantalla es lo bastante alta como para que todo entre")
    assert a._barra_visible and a.barra_pagina.winfo_ismapped()
    assert a.lienzo.yview()[0] == 0.0 and a.lienzo.yview()[1] < 1.0

    def rueda(w, delta):
        return types.SimpleNamespace(x_root=w.winfo_rootx() + 5, y_root=w.winfo_rooty() + 5,
                                     delta=delta, num=None)
    a._rueda_pagina(rueda(a.tabla, -120))   # sobre la tabla: no desplaza la página
    assert a.lienzo.yview()[0] == 0.0
    a._rueda_pagina(rueda(a.chk_fusion, -120))  # sobre una tarjeta: sí
    assert a.lienzo.yview()[0] > 0.0
    a.lienzo.yview_moveto(1.0)
    a.update()
    ultimo = a.btn_abrir if a.btn_abrir.winfo_ismapped() else a.chk_fusion
    assert ultimo.winfo_rooty() + ultimo.winfo_height() <= a.lienzo.winfo_rooty() + a.lienzo.winfo_height()
    # con todo a la vista no hay barra
    a.geometry(f"{a.winfo_width()}x{a.winfo_screenheight()}")
    a.v_fusionar.set(False)
    a._alternar_fusion()
    for _ in range(3):
        a.update()
        time.sleep(0.05)
    if a.medio.winfo_reqheight() <= a.lienzo.winfo_height():
        assert not a._barra_visible and not a.barra_pagina.winfo_ismapped()


# ------------------------------------------------- tabla sin hueco y área de trabajo
@pytest.mark.parametrize("app_moderno", [1.0, 1.25, 1.5], indirect=True)
def test_las_acciones_quedan_pegadas_debajo_de_la_ultima_fila(app_moderno, pm, tmp_path):
    a = app_moderno
    _con_archivos(a, tmp_path)
    fin_tabla = a.cuerpo_tabla.winfo_rooty() + a.cuerpo_tabla.winfo_height()
    hueco = a.fr_acciones.winfo_rooty() - fin_tabla
    assert 0 <= hueco <= pm.px(4), hueco
    assert a.fr_acciones.winfo_height() >= pm.px(24), a.fr_acciones.winfo_height()
    assert all(b.winfo_height() > 1 for b in a.fr_acciones.winfo_children())
    zona = a.fr_lista.master.master
    assert a.fr_acciones.winfo_rooty() + a.fr_acciones.winfo_height() <= \
        zona.winfo_rooty() + zona.winfo_height()


@pytest.mark.parametrize("app_moderno", [1.0, 1.5], indirect=True)
def test_ninguna_ventana_secundaria_se_sale_del_area_de_trabajo(app_moderno, pm, hacer_pdf,
                                                                 tmp_path, monkeypatch):
    from test_escaner import hoja_sintetica
    a = app_moderno
    area = (0, 0, 900, 560)
    monkeypatch.setattr(pm, "area_trabajo", lambda w: area)
    ancho_max, alto_max = area[2] - pm.px(20), area[3] - pm.px(pm.MARCO_VENTANA)
    md = tmp_path / "nota.md"
    md.write_text("# Título\n\nTexto.\n", encoding="utf-8")
    a.abrir_herramientas()
    a.abrir_auto()
    a.abrir_markdown(str(md))
    a.abrir_escaner()
    a._win_esc.agregar_fotos([str(hoja_sintetica(tmp_path / "f.png"))])
    pm.DialogoPaginas(a, hacer_pdf("doc.pdf", 3))
    a.update()
    ventanas = [w for w in a.winfo_children() if isinstance(w, tk.Toplevel)]
    assert len(ventanas) >= 5
    for w in ventanas:
        w.update()
        assert w.winfo_width() <= ancho_max, (w.title(), w.winfo_width())
        assert w.winfo_height() <= alto_max, (w.title(), w.winfo_height())
        # rectángulo EXTERIOR completo (con la decoración real medida) dentro del área
        arriba = w.winfo_rooty() - w.winfo_y()
        lado = w.winfo_rootx() - w.winfo_x()
        assert w.winfo_x() >= area[0] and w.winfo_y() >= area[1], w.title()
        assert w.winfo_y() + w.winfo_height() + arriba + lado <= area[1] + area[3], w.title()
        assert w.winfo_x() + w.winfo_width() + 2 * lado <= area[0] + area[2], w.title()
    for w in ventanas:
        w.destroy()


def test_geo_ventana_respeta_el_area_de_trabajo(app_moderno, pm, monkeypatch):
    a = app_moderno
    monkeypatch.setattr(pm, "area_trabajo", lambda w: (0, 0, 1024, 720))
    w = tk.Toplevel(a)
    pm.geo_ventana(w, 1110, 900)
    w.update()
    assert w.winfo_width() == 1024 - pm.px(20)
    assert w.winfo_height() == 720 - pm.px(pm.MARCO_VENTANA)
    w.destroy()


def test_el_area_de_trabajo_no_rompe_fuera_de_windows(app_moderno, pm, monkeypatch):
    a = app_moderno
    monkeypatch.setattr(pm, "ES_WINDOWS", False)
    assert pm.area_trabajo(a) == (0, 0, a.winfo_screenwidth(), a.winfo_screenheight())
    # "Windows" con un ctypes falso sin windll: respaldo con la pantalla menos la barra de tareas
    monkeypatch.setattr(pm, "ES_WINDOWS", True)
    monkeypatch.setitem(sys.modules, "ctypes", types.ModuleType("ctypes"))
    x, y, ancho, alto = pm.area_trabajo(a)
    assert (x, y, ancho) == (0, 0, a.winfo_screenwidth())
    assert alto == a.winfo_screenheight() - pm.px(48)
    monkeypatch.setitem(sys.modules, "ctypes", None)  # ni ctypes
    assert pm.area_trabajo(a)[3] == a.winfo_screenheight() - pm.px(48)


@pytest.mark.skipif(sys.platform != "win32", reason="usa la API real de Windows")
def test_el_area_de_trabajo_real_en_windows(app_moderno, pm):
    a = app_moderno
    x, y, ancho, alto = pm.area_trabajo(a)
    assert 200 < alto <= a.winfo_screenheight()
    assert 200 < ancho <= a.winfo_screenwidth()


def test_encajar_en_area_achica_y_mueve_la_ventana(app_moderno, pm, monkeypatch):
    a = app_moderno
    monkeypatch.setattr(pm, "area_trabajo", lambda w: (0, 0, 800, 500))
    w = tk.Toplevel(a)
    w.geometry("900x700+300+300")
    w.update()
    pm.encajar_en_area(w)
    w.update()
    arriba = w.winfo_rooty() - w.winfo_y()
    lado = w.winfo_rootx() - w.winfo_x()
    assert w.winfo_x() >= 0 and w.winfo_y() >= 0
    assert w.winfo_x() + w.winfo_width() + 2 * lado <= 800
    assert w.winfo_y() + w.winfo_height() + arriba + lado <= 500
    w.destroy()


def test_encajar_corre_cuando_la_ventana_se_mapea(app_moderno, pm, monkeypatch):
    a = app_moderno
    llamadas = []
    monkeypatch.setattr(pm, "encajar_en_area", lambda w: llamadas.append(w))
    w = tk.Toplevel(a)
    w.withdraw()  # todavía no está mapeada, como en Windows al crearla
    pm.geo_ventana(w, 400, 300)
    w.update()
    assert not w.winfo_ismapped() and w not in llamadas
    w.deiconify()
    w.update()
    time.sleep(0.2)
    w.update()
    assert w.winfo_ismapped() and w in llamadas
    w.destroy()
