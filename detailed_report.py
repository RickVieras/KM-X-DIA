"""Exporta os valores por linha já calculados para uma data e uma fonte."""
from collections import defaultdict
from datetime import date
from io import BytesIO
from math import isfinite

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

LABELS = {"custo_variavel": "Custo Variável", "quilometragem": "Quilometragem"}
FIELDS = ("frota", "viagens", "km_operacional", "km_morta")


def detailed_report(payload, day, source_key):
    try:
        selected = date.fromisoformat(day)
    except (ValueError, TypeError):
        raise ValueError("Escolha um dia válido para o resumo detalhado.") from None
    if source_key not in LABELS:
        raise ValueError("Escolha a planilha de referência.")
    sources = payload.get("sources") or {payload.get("source_type", "custo_variavel"): payload}
    source = sources.get(source_key)
    if source is None:
        raise ValueError("A planilha de referência não está disponível neste mês.")
    if "line_daily" not in source:
        raise ValueError("Esta fonte ainda não tem detalhes por linha. Reprocesse o arquivo salvo na Administração ou envie a planilha novamente.")
    rows = [r for r in source["line_daily"] if r.get("data") == selected.isoformat()]
    if not rows:
        raise ValueError("Não há dados por linha para o dia escolhido nesta planilha.")
    grouped = defaultdict(lambda: [0.0] * 4)
    for row in rows:
        company, line = str(row.get("empresa") or "").strip(), str(row.get("linha") or "").strip()
        if not company or not line:
            raise ValueError("Há registros sem empresa ou linha nesta data. Reprocesse a fonte.")
        for i, key in enumerate(FIELDS):
            try:
                value = float(row[key])
            except (KeyError, ValueError, TypeError):
                raise ValueError(f"Valor inválido de {key} em {company}, linha {line}.") from None
            if not isfinite(value):
                raise ValueError(f"Valor inválido de {key} em {company}, linha {line}.")
            grouped[company, line][i] += value
    book = Workbook()
    sheet = book.active
    sheet.title = "Resumo detalhado"
    sheet.append(["Resumo detalhado das garagens"])
    sheet.merge_cells("A1:F1")
    sheet.append([f"Data: {selected:%d/%m/%Y} | Referência: {LABELS[source_key]}"])
    sheet.merge_cells("A2:F2")
    sheet.append(["Empresa", "Linha", "Frota", "Viagens", "KM operacional", "KM morta"])
    for (company, line), values in sorted(grouped.items()):
        sheet.append([company, line, *values])
        sheet.cell(sheet.max_row, 1).data_type = "s"
        sheet.cell(sheet.max_row, 2).data_type = "s"
        sheet.cell(sheet.max_row, 2).number_format = "@"
    last_detail = sheet.max_row
    sheet.auto_filter.ref = f"A3:F{last_detail}"
    sheet.append([])
    sheet.append(["Totais por empresa", "", "Frota", "Viagens", "KM operacional", "KM morta"])
    summary_header = sheet.max_row
    for company in sorted({key[0] for key in grouped}):
        sheet.append([company, "", *[sum(v[i] for (c, _), v in grouped.items() if c == company) for i in range(4)]])
        sheet.cell(sheet.max_row, 1).data_type = "s"
    sheet.append(["TOTAL GERAL", "", *[sum(v[i] for v in grouped.values()) for i in range(4)]])
    for row in sheet:
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(vertical="center")
            if cell.column >= 3 and isinstance(cell.value, (float, int)):
                cell.number_format = '#,##0.##' if cell.column <= 4 else '#,##0.00'
    for n in (3, summary_header, sheet.max_row):
        for cell in sheet[n]:
            cell.font = Font(name="Arial", size=10, bold=True)
            cell.fill = PatternFill("solid", fgColor="E8EEF4")
        sheet.row_dimensions[n].height = 24
    sheet["A1"].font = Font(name="Arial", size=14, bold=True)
    sheet.row_dimensions[1].height = 25
    for i, width in enumerate((26, 15, 14, 14, 22, 20), 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
    sheet.freeze_panes = "C4"
    sheet.sheet_view.showGridLines = False
    sheet.print_title_rows = "1:3"
    sheet.print_area = f"A1:F{sheet.max_row}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    output = BytesIO()
    book.save(output)
    output.seek(0)
    return output, f"Resumo detalhado {selected:%d-%m-%Y} - {LABELS[source_key]}.xlsx"
