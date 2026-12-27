from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from consolidador.consolidation import check_totals, consolidate
from consolidador.reader import FileResult, load_column_map, read_file

COLUMN_MAP = load_column_map(Path(__file__).resolve().parent.parent / "colunas.toml")
REQUIRED = COLUMN_MAP.required


def sale(line, order, value=100.0, day=date(2026, 10, 5), product="Boné"):
    return {"arquivo": "x", "linha": line, "pedido": order, "data": day, "valor": value, "produto": product}


def file_with(name, *rows, error=None):
    rows = [dict(row, arquivo=name) for row in rows]
    return FileResult(name=name, rows=[] if error else rows, lines_read=len(rows), error=error)


def test_reader_finds_header_below_title_and_maps_aliases(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Relatório de Vendas - Filial Centro"])
    sheet.append([None])
    sheet.append(["Nº Pedido", "DATA DA VENDA", "  Valor Total ", "Coluna que ninguém usa"])
    sheet.append([1001, date(2026, 10, 5), 59.9, "x"])
    sheet.append([None, None, None, None])
    sheet.append([1002, date(2026, 10, 6), 79.9, "y"])
    workbook.save(tmp_path / "centro_2026-10.xlsx")

    result = read_file(tmp_path / "centro_2026-10.xlsx", COLUMN_MAP)

    assert result.error is None
    assert result.lines_read == 2
    assert [row["linha"] for row in result.rows] == [4, 6]
    assert set(result.rows[0]) == {"arquivo", "linha", "pedido", "data", "valor"}


def test_reader_reads_semicolon_csv_in_windows_encoding(tmp_path):
    path = tmp_path / "leste_2026-10.csv"
    path.write_bytes("Dt Venda;Cod Venda;Descrição;Valor (R$)\n2026-10-05;1001;Calça;189,90\n".encode("cp1252"))

    result = read_file(path, COLUMN_MAP)

    assert result.error is None
    assert result.rows[0]["produto"] == "Calça"
    assert result.rows[0]["valor"] == "189,90"


def test_reader_flags_file_without_required_column_but_counts_its_lines(tmp_path):
    path = tmp_path / "oeste_2026-11.csv"
    path.write_text("Dt Venda;Cod Venda\n2026-11-01;1\n2026-11-02;2\n", encoding="utf-8")

    result = read_file(path, COLUMN_MAP)

    assert result.error == "Sem coluna obrigatória: valor"
    assert result.lines_read == 2
    assert result.rows == []


def test_extra_sheets_with_data_are_reported_and_totals_still_close(tmp_path):
    workbook = Workbook()
    first = workbook.active
    first.append(["Pedido", "Data", "Valor"])
    first.append([1001, date(2026, 10, 5), 59.9])
    workbook.create_sheet("Dezembro").append(["Pedido", "Data", "Valor"])
    workbook.create_sheet("Vazia")
    workbook.save(tmp_path / "centro_2026-10.xlsx")

    result = read_file(tmp_path / "centro_2026-10.xlsx", COLUMN_MAP)
    tabs, totals = consolidate([result], REQUIRED)

    assert result.ignored_sheets == ["Dezembro"]
    assert (totals["lidas"], totals["validas"], totals["problema"]) == (1, 1, 0)
    problem = tabs["Problemas"].iloc[0]
    assert (problem["Valor original"], problem["Motivo"]) == (
        "Dezembro", "Aba ignorada: só a primeira aba do arquivo é lida")


def test_duplicates_use_order_and_branch_as_key():
    files = [
        file_with("centro_2026-10.xlsx",
                  sale(4, "1001"),
                  sale(5, "1001"),                   # mesma linha exportada duas vezes
                  sale(6, "1002"),                   # venda igual à 1001, mas outro pedido: legítima
                  sale(7, "1003", value=50.0)),
        file_with("centro_2026-11.xlsx", sale(4, "1003", value=55.0)),  # reenviado com outro valor
        file_with("norte_2026-10.xlsx", sale(4, "1001")),               # mesmo número em outra filial
    ]

    tabs, totals = consolidate(files, REQUIRED)

    assert totals["validas"] == 4
    assert totals["duplicadas"] == 2
    reasons = tabs["Problemas"]["Motivo"].tolist()
    assert "Duplicado de centro_2026-10.xlsx, linha 4" in reasons
    assert "Duplicado de centro_2026-10.xlsx, linha 7, com valores diferentes: conferir" in reasons


def test_every_line_read_is_classified_once():
    files = [
        file_with("centro_2026-10.xlsx",
                  sale(4, "1001"),
                  sale(5, "1001"),
                  sale(6, "1002", value="a combinar", day="31/02/2026"),  # dois erros na mesma linha
                  sale(7, None)),
        file_with("oeste_2026-11.csv", sale(2, "9"), sale(3, "10"), error="Sem coluna obrigatória: valor"),
    ]

    tabs, totals = consolidate(files, REQUIRED)

    assert (totals["lidas"], totals["validas"], totals["duplicadas"], totals["problema"]) == (6, 1, 1, 4)
    arquivos = tabs["Arquivos"].set_index("Arquivo")
    assert arquivos.loc["centro_2026-10.xlsx", "Com problema"] == 2
    assert arquivos.loc["oeste_2026-11.csv", "Com problema"] == 2
    assert len(tabs["Problemas"]) == 5  # 2 erros da linha 6 + pedido vazio + duplicado + arquivo sem coluna


def test_check_totals_fails_when_lines_are_missing():
    stats = {"a.xlsx": {"status": "OK", "lidas": 10, "validas": 7, "duplicadas": 1, "problema": 1}}

    with pytest.raises(ValueError, match="As contas não fecham em a.xlsx"):
        check_totals(stats, consolidated_rows=7)
