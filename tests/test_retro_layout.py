"""El tema retro se adapta a pantallas bajas: filas enteras en la tabla, el área central se
desplaza si no entra y lo de abajo (CONVERTIR, progreso, registro) queda siempre a la vista."""
from pathlib import Path

import pytest

tk = pytest.importorskip("tkinter")

from test_gui import _crear_app  # noqa: E402


def _minimo_esperado(a):
    alto = a.winfo_screenheight()
    return 5 if alto >= 860 else 3 if alto >= 600 else 2


@pytest.fixture(params=[None, 720, 560], ids=["real", "area720", "area560"])
def retro(request, pm, tmp_path, monkeypatch):
    if request.param:
        monkeypatch.setattr(pm, "area_trabajo", lambda v: (0, 0, 1024, request.param))
    a = _crear_app(pm, tmp_path, monkeypatch, '{"doctor": false, "tema": "retro"}')
    a.update()
    a.update()
    yield a, request.param
    a.destroy()
    pm.cargar_tema({"tema": "retro"})
    pm.ESCALA[0] = 1.0


def _cargar(a, n):
    a.archivos = [Path(f"doc{i}.docx") for i in range(n)]
    for i in range(n):
        a.tabla.insert("", "end", iid=str(i), values=(f"doc{i}.docx", "Word", "1", "1 KB", ""))
    a._mostrar_vacio(False)
    a.update()
    a.update()


def _dentro(a, w):
    """El widget queda dentro de la ventana."""
    return (w.winfo_rooty() >= a.winfo_rooty() - 1
            and w.winfo_rooty() + w.winfo_height() <= a.winfo_rooty() + a.winfo_height() + 1)


def _descendientes(w):
    for h in w.winfo_children():
        yield h
        yield from _descendientes(h)


def test_filas_enteras_y_acciones_visibles(retro):
    a, area = retro
    assert a.tema == "retro" and a.escala == 1.0
    if area:
        assert a.winfo_height() <= area
    for hay in (0, 12):
        if hay:
            _cargar(a, hay)
        for w in (a.btn_conv, a.barra, a.lbl_status):
            assert w.winfo_viewable() and _dentro(a, w), w
        fila, cab = a._medidas_tabla_retro()
        n = int(a.tabla.cget("height"))
        assert n >= _minimo_esperado(a)
        # la tabla mide exactamente cabecera + n filas enteras y entra en su marco
        assert a.cuerpo_tabla.winfo_height() == 2 + cab + n * fila
        assert a.cuerpo_tabla.winfo_height() <= a.fr_tabla.winfo_height()


def test_nada_fuera_de_la_ventana_salvo_el_area_desplazable(retro):
    a, _ = retro
    _cargar(a, 12)
    a.v_fusionar.set(True)
    a._alternar_fusion()
    a.update()
    a.update()
    for hijo in _descendientes(a):
        if str(hijo).startswith(str(a.lienzo)):  # el área desplazable puede salirse
            continue
        if hijo.winfo_viewable() and hijo.winfo_height() > 1 and hijo.winfo_toplevel() is a:
            assert _dentro(a, hijo), hijo
    # la región desplazable cubre todo el contenido y hay barra solo si hace falta
    _, y0, _, y1 = (int(float(v)) for v in a.lienzo.cget("scrollregion").split())
    assert y1 - y0 >= a.medio.winfo_reqheight()
    assert a._barra_visible == (a.medio.winfo_reqheight() > a.lienzo.winfo_height())
    assert a.btn_conv.winfo_viewable() and _dentro(a, a.btn_conv)


def test_con_el_registro_abierto_convertir_sigue_visible(retro):
    a, area = retro
    _cargar(a, 12)
    a._alternar_log()
    a.update()
    a.update()
    assert a.btn_conv.winfo_viewable() and _dentro(a, a.btn_conv)
    assert _dentro(a, a.barra)
    if area == 560:
        assert a._barra_visible
        a.lienzo.yview_moveto(1.0)
        a.update()
        assert a.lienzo.yview()[1] == pytest.approx(1.0)
