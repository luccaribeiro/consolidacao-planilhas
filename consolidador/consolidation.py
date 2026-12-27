import math
import re
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

from .reader import FileResult

DATE_FORMATS = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%Y%m%d")
EXCEL_EPOCH = date(1899, 12, 30)
TOTAL_LABEL = "Total geral"
COMPARED_FIELDS = ("data", "valor", "produto", "quantidade")
PROBLEM_COLUMNS = ["Arquivo", "Linha", "Coluna", "Valor original", "Motivo"]


def parse_date(value) -> date:
    if isinstance(value, datetime):
        parsed = value.date()
    elif isinstance(value, date):
        parsed = value
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        parsed = _parse_numeric_date(value)
    else:
        text = str(value).strip().split(" ")[0]
        for fmt in DATE_FORMATS:
            try:
                parsed = datetime.strptime(text, fmt).date()
                break
            except ValueError:
                continue
        else:
            raise ValueError("data inválida")
    if not 2000 <= parsed.year <= 2100:
        raise ValueError("data fora do intervalo esperado (2000 a 2100)")
    return parsed


def _parse_numeric_date(value: int | float) -> date:
    if not math.isfinite(value):
        raise ValueError("data inválida")
    number = int(value)
    try:
        if 10_000_000 <= number <= 99_999_999 and number == value:  # aaaammdd
            return datetime.strptime(str(number), "%Y%m%d").date()
        # Serial do Excel: dias desde 30/12/1899; a fração (hora) é descartada.
        return EXCEL_EPOCH + timedelta(days=number)
    except (ValueError, OverflowError):
        raise ValueError("data inválida") from None


def parse_value(value) -> float:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
    else:
        text = re.sub(r"\s", "", str(value).replace("R$", ""))
        if "," in text and "." in text:
            # O último separador é o decimal: 1.234,56 (BR) ou 1,234.56 (EUA).
            thousands = "." if text.rfind(",") > text.rfind(".") else ","
            text = text.replace(thousands, "").replace(",", ".")
        elif "," in text:
            text = text.replace(",", ".")
        elif text.count(".") > 1 or re.fullmatch(r"-?\d{1,3}\.\d{3}", text):
            # Ponto de milhar (padrão BR): "1.234" = 1234.
            text = text.replace(".", "")
        try:
            number = float(text)
        except ValueError:
            raise ValueError("valor não numérico") from None
    if not math.isfinite(number):
        raise ValueError("valor não numérico")
    if number < 0:
        raise ValueError("valor negativo")
    return round(number, 2)


def parse_quantity(value) -> int:
    try:
        number = float(str(value).replace(",", ".")) if isinstance(value, str) else float(value)
    except ValueError:
        raise ValueError("quantidade inválida") from None
    if not number.is_integer() or number <= 0:
        raise ValueError("quantidade inválida")
    return int(number)


def parse_order_id(value) -> str:
    # O Excel pode entregar o pedido 1234 como 1234.0.
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split()).upper()


def title_text(value) -> str:
    return " ".join(str(value).split()).title()


def sentence_text(value) -> str:
    text = " ".join(str(value).split())
    return text[:1].upper() + text[1:].lower()


PARSERS = {
    "pedido": parse_order_id,
    "data": parse_date,
    "valor": parse_value,
    "filial": title_text,
    "produto": sentence_text,
    "quantidade": parse_quantity,
    "vendedor": title_text,
}


def branch_from_filename(name: str) -> str:
    return Path(name).stem.split("_")[0].replace("-", " ").title()


def clean_row(row: dict, required: list[str], fallback_branch: str) -> tuple[dict, list[tuple]]:
    record = {"arquivo": row["arquivo"], "linha": row["linha"]}
    problems = []
    for column, parser in PARSERS.items():
        raw = row.get(column)
        record[column] = None
        if raw is None:
            if column in required:
                problems.append((column, None, "campo obrigatório vazio"))
            continue
        try:
            record[column] = parser(raw)
        except ValueError as exc:
            problems.append((column, raw, str(exc)))
    if record["filial"] is None:
        record["filial"] = fallback_branch
    return record, problems


def consolidate(files: list[FileResult], required: list[str]) -> tuple[dict[str, pd.DataFrame], dict]:
    stats = {}
    problems = []
    valid = []
    for file in files:
        stat = stats[file.name] = {
            "status": file.error or "OK", "lidas": file.lines_read, "validas": 0, "duplicadas": 0, "problema": 0,
        }
        # Abas ignoradas não entram nas contas; só ficam registradas.
        for sheet in file.ignored_sheets:
            problems.append(_problem(file.name, None, None, sheet, "Aba ignorada: só a primeira aba do arquivo é lida"))
        if file.error:
            stat["problema"] = file.lines_read
            problems.append(_problem(file.name, None, None, None, file.error))
            continue
        branch = branch_from_filename(file.name)
        for row in file.rows:
            record, row_problems = clean_row(row, required, branch)
            if row_problems:
                stat["problema"] += 1
                problems += [_problem(file.name, row["linha"], *problem) for problem in row_problems]
            else:
                valid.append(record)

    # Chave pedido + filial; fica a 1ª ocorrência (ordem de arquivo e linha) para o resultado ser estável.
    kept = []
    first_seen = {}
    for record in valid:
        original = first_seen.setdefault((record["filial"], record["pedido"]), record)
        if original is record:
            kept.append(record)
            stats[record["arquivo"]]["validas"] += 1
            continue
        stats[record["arquivo"]]["duplicadas"] += 1
        reason = f"Duplicado de {original['arquivo']}, linha {original['linha']}"
        if any(record[field] != original[field] for field in COMPARED_FIELDS):
            reason += ", com valores diferentes: conferir"
        problems.append(_problem(record["arquivo"], record["linha"], "pedido", record["pedido"], reason))

    totals = check_totals(stats, consolidated_rows=len(kept))
    tabs = {
        "Resumo": _summary(kept),
        "Consolidado": _consolidated(kept),
        "Problemas": _problems_table(problems),
        "Arquivos": _files_table(stats, totals),
    }
    return tabs, totals


def check_totals(stats: dict, consolidated_rows: int) -> dict:
    totals = {"arquivos": len(stats), "lidas": 0, "validas": 0, "duplicadas": 0, "problema": 0}
    for name, stat in stats.items():
        classified = stat["validas"] + stat["duplicadas"] + stat["problema"]
        if stat["lidas"] != classified:
            raise ValueError(
                f"As contas não fecham em {name}: {stat['lidas']} linhas lidas, mas {classified} classificadas "
                f"({stat['validas']} válidas + {stat['duplicadas']} duplicadas + {stat['problema']} com problema)."
            )
        for key in ("lidas", "validas", "duplicadas", "problema"):
            totals[key] += stat[key]
    if totals["validas"] != consolidated_rows:
        raise ValueError(
            f"As contas não fecham no total: {totals['validas']} linhas válidas, "
            f"mas {consolidated_rows} linhas na aba Consolidado."
        )
    totals["arquivos_com_erro"] = sum(1 for stat in stats.values() if stat["status"] != "OK")
    return totals


def _problem(file_name, line, column, raw, reason) -> dict:
    return {
        "Arquivo": file_name,
        "Linha": line,
        "Coluna": column,
        "Valor original": "" if raw is None else str(raw),
        "Motivo": reason,
    }


def _summary(kept: list[dict]) -> pd.DataFrame:
    sales = pd.DataFrame(kept, columns=["filial", "data", "pedido", "valor"])
    sales["mes"] = sales["data"].map(lambda day: day.replace(day=1))
    summary = (
        sales.groupby(["filial", "mes"], as_index=False)
        .agg(pedidos=("pedido", "count"), faturamento=("valor", "sum"))
        .sort_values(["filial", "mes"])
    )
    total = pd.DataFrame([{
        "filial": TOTAL_LABEL, "mes": None, "pedidos": len(sales), "faturamento": sales["valor"].sum(),
    }])
    summary = pd.concat([summary, total], ignore_index=True)
    return pd.DataFrame({
        "Filial": summary["filial"],
        "Mês": summary["mes"],
        "Pedidos": summary["pedidos"].astype(int),
        "Faturamento (R$)": summary["faturamento"].astype(float).round(2),
    })


def _consolidated(kept: list[dict]) -> pd.DataFrame:
    sales = pd.DataFrame(kept, columns=["data", "filial", "pedido", "produto", "quantidade", "vendedor", "valor",
                                        "arquivo", "linha"])
    sales = sales.sort_values(["data", "filial", "pedido"], kind="stable")
    return pd.DataFrame({
        "Data": sales["data"],
        "Filial": sales["filial"],
        "Pedido": sales["pedido"],
        "Produto": sales["produto"],
        "Quantidade": sales["quantidade"].astype("Int64"),
        "Vendedor": sales["vendedor"],
        "Valor (R$)": sales["valor"],
        "Arquivo": sales["arquivo"],
        "Linha": sales["linha"],
    })


def _problems_table(problems: list[dict]) -> pd.DataFrame:
    table = pd.DataFrame(problems, columns=PROBLEM_COLUMNS)
    table["Linha"] = table["Linha"].astype("Int64")
    return table.sort_values(["Arquivo", "Linha"], na_position="first", kind="stable").reset_index(drop=True)


def _files_table(stats: dict, totals: dict) -> pd.DataFrame:
    rows = [
        {"Arquivo": name, "Status": stat["status"], "Linhas lidas": stat["lidas"], "Válidas": stat["validas"],
         "Duplicadas": stat["duplicadas"], "Com problema": stat["problema"]}
        for name, stat in stats.items()
    ]
    rows.append({"Arquivo": TOTAL_LABEL, "Status": "", "Linhas lidas": totals["lidas"], "Válidas": totals["validas"],
                 "Duplicadas": totals["duplicadas"], "Com problema": totals["problema"]})
    return pd.DataFrame(rows)
