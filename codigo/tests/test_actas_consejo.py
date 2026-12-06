"""Actas de consejo: se leen por encabezado, estén en su propia hoja o en un bloque de otra hoja
(p. ej. una hoja «ACTAS» con asamblea y consejo, o una hoja de revisión documental)."""
from datetime import datetime

import openpyxl
import pytest

from revisoria.documental import extraer_actas_consejo
from revisoria.excel import Libro, Periodo

P = Periodo(2026, 10)


def _libro(tmp_path, armar, mapa=None) -> Libro:
    wb = openpyxl.Workbook()
    armar(wb)
    ruta = tmp_path / "x.xlsx"
    wb.save(ruta)
    return Libro(str(ruta), mapa or {})


def _hoja_combinada(wb):
    ws = wb.active
    ws.title = "ACTAS"
    ws["C1"] = "ACTAS DE ASAMBLEA"
    for c, v in zip("CDEF", ("No Acta", "Fecha", "Decisiones Relevantes", "Firma Presidente")):
        ws[f"{c}2"] = v
    ws.append([None, None, 1, datetime(2026, 3, 12), "Aprobación de estados financieros", "SI"])
    ws["C9"] = "ACTAS DE REUNIÓN CONSEJO 2026"
    for c, v in zip("CDEFGH", ("No ACTA", "FECHA", "TEMAS", "Firma Presidente", "Firma Secretario", "Observación")):
        ws[f"{c}10"] = v
    ws["C11"], ws["D11"], ws["E11"], ws["F11"] = 2, datetime(2025, 9, 22), "Informe agosto 2025", "Firmada"
    ws["C12"], ws["D12"], ws["E12"], ws["F12"] = 4, datetime(2026, 3, 11), "Bróker de seguros", "Firmada"
    ws["C13"], ws["D13"], ws["E13"], ws["F13"] = 5, "enero de 2026", "No se citó", "Sin firmas"
    ws["C14"], ws["D14"] = 11, "Sin evidencia"                     # sin temas: no es acta para el informe
    ws["C15"], ws["E15"], ws["F15"], ws["G15"] = 16, "Reunión financiera", "Firmada", "Firmada"
    ws["C20"] = "Nota del auditor sobre la numeración de las actas."
    wb.create_sheet("CE")["B2"] = "Egresos"


def test_bloque_de_consejo_en_hoja_compartida_sin_mapa(tmp_path):
    lib = _libro(tmp_path, _hoja_combinada, {"hojas": {"ACTAS DE CONSEJO": None, "ACTA ASAMBLEA": "ACTAS"}})
    A = extraer_actas_consejo(lib, P)
    assert [a["numero"] for a in A["actas"]] == ["4", "5", "16"]   # la de 2025 y la de asamblea no
    assert A["actas"][0]["fecha"] == "11/03/2026" and A["actas"][0]["fuente"] == "ACTAS!C12"
    assert A["actas"][2]["firma_administracion"] == "Firmada"
    assert [a["numero"] for a in A["sin_firma"]] == ["5"]


def test_bloque_en_hoja_de_revision_documental(tmp_path):
    def armar(wb):
        ws = wb.active
        ws.title = "REV DOC CONTABLE"
        ws["B2"] = "Campo auditado"
        ws["B10"] = "Actas de consejo de administración"
        for c, v in zip("BCDE", ("No. Acta", "Fecha de reunión", "Observación", "Firmas")):
            ws[f"{c}11"] = v
        ws["B12"], ws["C12"], ws["D12"], ws["E12"] = "018", "20/06/2026", "Reunión extraordinaria", "Firman 5"
    A = extraer_actas_consejo(_libro(tmp_path, armar), P)
    assert [(a["numero"], a["anio"], a["firma_presidente"]) for a in A["actas"]] == [("018", 2026, "Firman 5")]


def test_sin_actas_en_ninguna_hoja_sigue_siendo_faltante(tmp_path):
    def armar(wb):
        wb.active.title = "CE"
    with pytest.raises(KeyError):
        extraer_actas_consejo(_libro(tmp_path, armar), P)


def test_firmas_combinadas_sobre_dos_columnas(tmp_path):
    def armar(wb):
        ws = wb.active
        ws.title = "ACTAS DE CONSEJO 2026"
        ws["C2"] = "Relación de actas de consejo"
        ws["C3"], ws["D3"], ws["E3"] = "N. acta y fecha", "Temas", "Firmas"
        ws["C4"], ws["D4"], ws["E4"], ws["F4"] = "71\n24/06/2026", "Informe", "Presidente", "Administrador"
    a = extraer_actas_consejo(_libro(tmp_path, armar), P)["actas"][0]
    assert (a["numero"], a["firma_presidente"], a["firma_administracion"]) == ("71", "Presidente", "Administrador")
