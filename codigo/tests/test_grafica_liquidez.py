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
