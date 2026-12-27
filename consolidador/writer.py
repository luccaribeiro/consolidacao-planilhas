from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, TYPE_STRING
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from .consolidation import TOTAL_LABEL

EXCEL_FORMATS = {"date": "dd/mm/yyyy", "month": "mm/yyyy", "currency": '"R$" #,##0.00'}
MAX_WIDTH = 80


def column_format(name: str) -> str | None:
    if name == "Data":
        return "date"
    if name == "Mês":
        return "month"
    if "(R$)" in name:
        return "currency"
    return None


def write_excel(tabs: dict[str, pd.DataFrame], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        writer = pd.ExcelWriter(path, engine="openpyxl")
    except PermissionError:
        raise PermissionError(f"Não foi possível gravar {path}. Se o arquivo estiver aberto no Excel, feche-o.") from None

    with writer:
        for tab, df in tabs.items():
            # Caracteres de controle são inválidos em .xlsx.
            df = df.apply(lambda column: column.map(_remove_control_chars) if column.dtype == object else column)
            df.to_excel(writer, sheet_name=tab, index=False)
            sheet = writer.sheets[tab]
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):  # impede que texto iniciado por "=" vire fórmula
                        cell.data_type = TYPE_STRING
                if row[0].row == 1 or row[0].value == TOTAL_LABEL:
                    for cell in row:
                        cell.font = Font(bold=True)
            for index, column in enumerate(df.columns, start=1):
                letter = get_column_letter(index)
                fmt = column_format(column)
                if fmt:
                    for cell in sheet[letter][1:]:
                        cell.number_format = EXCEL_FORMATS[fmt]
                sheet.column_dimensions[letter].width = _width(column, df[column], fmt)


def _remove_control_chars(value):
    return ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value


def _width(header: str, values: pd.Series, fmt: str | None) -> float:
    # Mede o texto exibido (R$ 1.234,56), não o valor bruto; folga para negrito e seta do filtro.
    content = max((len(_display(value, fmt)) for value in values), default=0)
    return min(max(len(header) * 1.2 + 4, content * 1.1 + 2), MAX_WIDTH)


def _display(value, fmt: str | None) -> str:
    if value is None or (not isinstance(value, (str, date)) and pd.isna(value)):
        return ""
    if fmt == "currency":
        return "R$ " + f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if fmt == "date":
        return "00/00/0000"
    if fmt == "month":
        return "00/0000"
    return str(value)
