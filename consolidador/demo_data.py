"""Gera planilhas de vendas fictícias para o modo --demo: cada filial num layout diferente e com erros típicos."""

import calendar
import csv
import random
from datetime import date
from pathlib import Path

from openpyxl import Workbook

BRANCH_LAYOUTS = {"centro": "A", "norte": "A", "sul": "B", "leste": "C", "oeste": "C", "shopping": "D"}
MONTHS = [(2026, 9), (2026, 10), (2026, 11)]
MONTH_NAMES = {9: "Setembro", 10: "Outubro", 11: "Novembro"}
PRODUCTS = [
    ("Camiseta básica", 59.90), ("Calça jeans", 189.90), ("Tênis casual", 229.90), ("Moletom canguru", 199.90),
    ("Boné aba curva", 69.90), ("Mochila urbana", 159.90), ("Kit 3 meias", 39.90), ("Jaqueta corta-vento", 249.90),
]
SELLERS = ["Ana Souza", "Bruno Lima", "Carla Mendes", "Diego Rocha", "Elisa Prado", "Felipe Costa"]


def generate_demo_files(folder: Path) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    rng = random.Random(2026)
    for branch, layout in BRANCH_LAYOUTS.items():
        next_order = 1000
        previous_month = []
        for year, month in MONTHS:
            sales = _month_sales(rng, year, month, next_order)
            next_order += len(sales)
            rows = [dict(sale) for sale in sales]
            _inject_problems(rng, rows, previous_month, branch, month)
            previous_month = sales
            WRITERS[layout](folder, f"{branch}_{year}-{month:02d}", branch, year, month, rows)
    return folder


def _month_sales(rng: random.Random, year: int, month: int, first_order: int) -> list[dict]:
    last_day = calendar.monthrange(year, month)[1]
    sales = []
    for _ in range(rng.randint(70, 100)):
        product, price = rng.choice(PRODUCTS)
        quantity = rng.choice([1, 1, 1, 2, 2, 3, 4])
        discount = 0.9 if rng.random() < 0.2 else 1.0
        sales.append({
            "data": date(year, month, rng.randint(1, last_day)),
            "produto": product,
            "quantidade": quantity,
            "valor": round(quantity * price * discount, 2),
            "vendedor": rng.choice(SELLERS),
        })
    sales.sort(key=lambda sale: sale["data"])
    for number, sale in enumerate(sales, start=first_order):
        sale["pedido"] = number
    return sales


def _inject_problems(rng: random.Random, rows: list[dict], previous_month: list[dict], branch: str, month: int):
    for row in rng.sample(rows, 2):  # duplicado no mesmo arquivo
        rows.insert(rng.randrange(len(rows)), dict(row))
    if previous_month and branch in ("centro", "leste"):  # exportação sobreposta com o mês anterior
        rows[:0] = [dict(row) for row in previous_month[-3:]]
    if branch == "norte" and month == 11:  # reenvio com valor corrigido
        corrected = dict(rng.choice(rows))
        corrected["valor"] = round(corrected["valor"] * 1.1, 2)
        rows.append(corrected)
    # Venda idêntica com outro pedido: legítima, não pode ser removida.
    if branch == "sul" and month == 10:
        rows.append(dict(rows[0], pedido=rows[0]["pedido"] + 90_000))

    bad_date, bad_value, empty_order, messy_text = rng.sample(range(len(rows)), 4)
    rows[bad_date]["data"] = rng.choice(["31/02/2026", "2026-13-05", "ontem"])
    rows[bad_value]["valor"] = rng.choice(["a combinar", "12,3,4", ""])
    rows[empty_order]["pedido"] = ""
    rows[messy_text]["vendedor"] = f"  {rows[messy_text]['vendedor'].lower()}  "


def _write_layout_a(folder, name, branch, year, month, rows):
    """Título acima do cabeçalho, data e valor nativos do Excel, sem coluna de filial."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([f"Relatório de Vendas - Filial {branch.title()} - {MONTH_NAMES[month]}/{year}"])
    sheet.append([None])
    sheet.append(["Nº Pedido", "Data da Venda", "Produto", "Qtd", "Valor Total", "Vendedor"])
    for row in rows:
        sheet.append([row["pedido"], row["data"], row["produto"], row["quantidade"], row["valor"], row["vendedor"]])
        if isinstance(row["data"], date):
            sheet.cell(sheet.max_row, 2).number_format = "dd/mm/yyyy"
    workbook.save(folder / f"{name}.xlsx")


def _write_layout_b(folder, name, branch, year, month, rows):
    """Tudo em texto e maiúsculas, data dd/mm/aaaa, valor "R$ 1.234,56" e filial com espaços sobrando."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["DATA", "PEDIDO", "LOJA", "DESCRIÇÃO", "QUANTIDADE", "VLR TOTAL", "VENDEDOR"])
    for row in rows:
        order = f"SU-{row['pedido']:06d}" if isinstance(row["pedido"], int) else row["pedido"]
        sheet.append([
            _br_date(row["data"]), order, f"  {branch} ", row["produto"].upper(), row["quantidade"],
            _brl_text(row["valor"]), row["vendedor"].upper(),
        ])
    workbook.save(folder / f"{name}.xlsx")


def _write_layout_c(folder, name, branch, year, month, rows):
    """CSV com ";" em Windows-1252, data aaaa-mm-dd e vírgula decimal. O arquivo de novembro da Oeste vem sem valor."""
    without_value = branch == "oeste" and month == 11
    header = ["Dt Venda", "Cod Venda", "Item", "Qtde", "Valor (R$)", "Atendente"]
    with open(folder / f"{name}.csv", "w", newline="", encoding="cp1252") as file:
        writer = csv.writer(file, delimiter=";")
        writer.writerow([column for column in header if not (without_value and column == "Valor (R$)")])
        for row in rows:
            value = f"{row['valor']:.2f}".replace(".", ",") if isinstance(row["valor"], float) else row["valor"]
            line = [_iso_date(row["data"]), row["pedido"], row["produto"], row["quantidade"], value, row["vendedor"]]
            if without_value:
                del line[4]
            writer.writerow(line)


def _write_layout_d(folder, name, branch, year, month, rows):
    """Duas linhas em branco antes do cabeçalho, datas misturadas (nativa e texto) e valor com ponto decimal."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([None])
    sheet.append([None])
    sheet.append(["Unidade", "Num Pedido", "Dia", "Produto", "Quant", "Total"])
    for index, row in enumerate(rows):
        day = row["data"] if index % 2 == 0 else _br_date(row["data"])
        value = f"{row['valor']:.2f}" if isinstance(row["valor"], float) else row["valor"]
        sheet.append([branch.upper(), row["pedido"], day, row["produto"], row["quantidade"], value])
        if isinstance(day, date):
            sheet.cell(sheet.max_row, 3).number_format = "dd/mm/yyyy"
    workbook.save(folder / f"{name}.xlsx")


def _br_date(value):
    return value.strftime("%d/%m/%Y") if isinstance(value, date) else value


def _iso_date(value):
    return value.isoformat() if isinstance(value, date) else value


def _brl_text(value):
    if not isinstance(value, float):
        return value
    return "R$ " + f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


WRITERS = {"A": _write_layout_a, "B": _write_layout_b, "C": _write_layout_c, "D": _write_layout_d}
