"""Prueba de humo: el tablero carga con los datos de demostración y todas sus opciones funcionan sin errores.
Uso:  pytest -q"""
from pathlib import Path

from streamlit.testing.v1 import AppTest

APP = str(Path(__file__).resolve().parents[1] / "app" / "app.py")


def sin_errores(at):
    errores = [e.value for e in at.exception] + [e.value for e in at.error]
    assert not errores, errores


def test_carga_con_datos_demo():
    at = AppTest.from_file(APP, default_timeout=180).run()
    sin_errores(at)
    assert len(at.metric) > 0 and len(at.get("plotly_chart")) > 0


def test_todas_las_opciones():
    at = AppTest.from_file(APP, default_timeout=180).run()
    for i, radio in enumerate(at.radio):
        for opcion in radio.options:
            at.radio[i].set_value(opcion).run()
            sin_errores(at)
    for i, selector in enumerate(at.selectbox):
        for opcion in list(selector.options)[:2]:
            at.selectbox[i].set_value(opcion).run()
            sin_errores(at)
