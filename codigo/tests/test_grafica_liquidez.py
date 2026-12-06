"""Diapositiva de liquidez cuando el Excel solo deja ver dos meses (columnas de los meses intermedios
ocultas). La gráfica no lleva tendencia (sería la misma recta) y la lectura no habla de un
«punto más bajo del año» con el cierre del año anterior."""
from pptx import Presentation

from revisoria.narrativa import texto_liquidez


def _m(serie, total, cierre, periodo="2026-10"):
    return {"liquidez": {"total": total, "total_cierre": cierre, "serie": serie},
            "meta": {"periodo": periodo, "periodo_etiqueta": "Octubre 2026", "cierre_corto": "dic-25"}}


def test_dos_meses_sin_punto_mas_bajo():
    serie = [{"periodo": "2025-12", "valor": -50000000.0}, {"periodo": "2026-10", "valor": 12000000.0}]
    t = texto_liquidez(_m(serie, 12000000.0, -50000000.0))
    assert "punto más bajo" not in t and "$12.000.000" in t


def test_serie_completa_punto_mas_bajo_dentro_del_anio():
    serie = [{"periodo": "2025-12", "valor": -90.0e6}, {"periodo": "2026-03", "valor": -8000000.0},
             {"periodo": "2026-07", "valor": 11000000.0}, {"periodo": "2026-08", "valor": 9000000.0}]
    t = texto_liquidez(_m(serie, 9000000.0, -90.0e6, "2026-08"))
    assert "punto más bajo del año fue -$8.000.000 en mar-26" in t


def test_total_negativo_con_dos_meses():
    serie = [{"periodo": "2025-12", "valor": 5.0e6}, {"periodo": "2026-10", "valor": -3.0e6}]
    t = texto_liquidez(_m(serie, -3.0e6, 5.0e6))
    assert "superan el disponible" in t and "punto más bajo" not in t


def _tendencias(cats):
    from revisoria.generador_pptx import Informe
    g = Informe.__new__(Informe)
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    Informe.grafico_linea(g, s, 0, 0, 4, 3, cats, [("Serie", [float(i - 1) for i in range(len(cats))])],
                            "T", tendencia=0)
    return len(s.shapes[-1].chart._chartSpace.xpath(".//c:trendline"))


def test_tendencia_solo_desde_tres_meses():
    assert _tendencias(["dic-25", "oct-26"]) == 0
    assert _tendencias(["dic-25", "mar-26", "oct-26"]) == 1


def _libro_con_grafica(tmp_path, ocultar=None):
    from datetime import datetime
    import openpyxl
    from openpyxl.chart import LineChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CUADRO EFECTIVO"
    meses = [datetime(2025, 12, 1)] + [datetime(2026, m, 1) for m in range(1, 11)]
    for i, (f, v) in enumerate(zip(meses, range(-11, 0)), start=5):
        ws.cell(i, 15, f)
        ws.cell(i, 16, v * 1.0e6)
    ch = LineChart()
    ch.add_data(Reference(ws, min_col=16, min_row=5, max_row=15))
    ch.set_categories(Reference(ws, min_col=15, min_row=5, max_row=15))
    ws.add_chart(ch, "R2")
    if ocultar:
        ws.column_dimensions[ocultar].hidden = True
    ruta = tmp_path / "l.xlsx"
    wb.save(ruta)
    return ruta


def test_serie_de_la_grafica_del_excel(tmp_path):
    from revisoria.excel import Libro, Periodo
    from revisoria.extractor import _liquidez_con_grafica
    lib = Libro(str(_libro_con_grafica(tmp_path)))
    L = {"_hoja": "CUADRO EFECTIVO", "total": 5.0e6, "serie": [{"periodo": "2025-12", "valor": -11.0e6},
                                                               {"periodo": "2026-10", "valor": 5.0e6}]}
    r = _liquidez_con_grafica(lib, L, Periodo(2026, 10))
    assert [x["periodo"] for x in r["serie"]][:2] == ["2025-12", "2026-01"] and len(r["serie"]) == 11
    assert r["serie"][-1]["valor"] == -1.0e6 and "otra fila" in r["aviso_serie"]
    assert "P$5:$P$15" in r["fuente_serie"]


def test_grafica_sobre_celdas_ocultas_no_se_usa(tmp_path):
    from revisoria.excel import Libro, Periodo
    from revisoria.extractor import _liquidez_con_grafica
    lib = Libro(str(_libro_con_grafica(tmp_path, ocultar="P")))
    L = {"_hoja": "CUADRO EFECTIVO", "total": 1.0, "serie": []}
    assert _liquidez_con_grafica(lib, L, Periodo(2026, 10)) is L
