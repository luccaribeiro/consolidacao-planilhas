import csv
import io
import logging
import re
import tomllib
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

log = logging.getLogger(__name__)

STANDARD_COLUMNS = ("pedido", "data", "valor", "filial", "produto", "quantidade", "vendedor")
SUPPORTED_SUFFIXES = {".xlsx", ".csv"}
HEADER_SEARCH_ROWS = 20


@dataclass(frozen=True)
class ColumnMap:
    aliases: dict[str, str]
    required: list[str]


@dataclass
class FileResult:
    name: str
    rows: list[dict] = field(default_factory=list)
    lines_read: int = 0
    error: str | None = None
    ignored_sheets: list[str] = field(default_factory=list)


def normalize_name(text) -> str:
    text = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^a-z0-9]+", " ", text.lower()).split())


def load_column_map(path: Path) -> ColumnMap:
    config = tomllib.loads(Path(path).read_text(encoding="utf-8"))
    unknown = set(config["nomes"]) - set(STANDARD_COLUMNS)
    if unknown:
        raise ValueError(f"Colunas desconhecidas em {path}: {', '.join(sorted(unknown))}")
    missing_required = set(config["obrigatorias"]) - set(STANDARD_COLUMNS)
    if missing_required:
        raise ValueError(f"Colunas obrigatórias desconhecidas em {path}: {', '.join(sorted(missing_required))}")

    aliases = {}
    for standard in STANDARD_COLUMNS:
        for name in [standard, *config["nomes"].get(standard, [])]:
            aliases[normalize_name(name)] = standard
    return ColumnMap(aliases=aliases, required=list(config["obrigatorias"]))


def read_folder(folder: Path, column_map: ColumnMap, exclude: Path | None = None) -> list[FileResult]:
    excluded = exclude.resolve() if exclude else None
    paths = sorted(
        path for path in Path(folder).iterdir()
        if path.suffix.lower() in SUPPORTED_SUFFIXES
        and not path.name.startswith("~$")  # temporário do Excel aberto
        and path.resolve() != excluded  # não reler a própria saída
    )
    return [read_file(path, column_map) for path in paths]


def read_file(path: Path, column_map: ColumnMap) -> FileResult:
    result = FileResult(path.name)
    try:
        grid, result.ignored_sheets = _load_grid(path)
    except Exception as exc:
        result.error = "Arquivo ilegível ou corrompido"
        log.warning("%s: %s (%s: %s)", path.name, result.error, type(exc).__name__, exc)
        return result
    for sheet in result.ignored_sheets:
        log.warning("%s: aba '%s' tem dados e foi ignorada (só a primeira aba é lida)", path.name, sheet)

    header_row = _find_header(grid, column_map)
    if header_row is None:
        result.error = "Cabeçalho não encontrado nas primeiras 20 linhas"
        log.warning("%s: %s", path.name, result.error)
        return result

    columns = {}
    for position, cell in enumerate(grid.iloc[header_row]):
        standard = None if _is_empty(cell) else column_map.aliases.get(normalize_name(cell))
        if standard and standard not in columns.values():
            columns[position] = standard

    rows = []
    for index, values in grid.iloc[header_row + 1:].iterrows():
        if all(_is_empty(value) for value in values):
            continue
        row = {"arquivo": path.name, "linha": index + 1}
        for position, standard in columns.items():
            value = values.iloc[position]
            row[standard] = None if _is_empty(value) else value
        rows.append(row)
    result.lines_read = len(rows)

    missing = [column for column in column_map.required if column not in columns.values()]
    if missing:
        result.error = f"Sem coluna obrigatória: {', '.join(missing)}"
        log.warning("%s: %s", path.name, result.error)
        return result

    result.rows = rows
    return result


def _load_grid(path: Path) -> tuple[pd.DataFrame, list[str]]:
    if path.suffix.lower() == ".xlsx":
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
        first, *others = sheets
        ignored = [name for name in others if not all(_is_empty(v) for v in sheets[name].to_numpy().ravel())]
        return sheets[first], ignored

    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        # Excel em PT-BR exporta CSV em Windows-1252.
        text = raw.decode("cp1252")
    delimiter = max(";,\t", key=text[:5000].count)
    lines = list(csv.reader(io.StringIO(text), delimiter=delimiter))
    width = max((len(line) for line in lines), default=0)
    return pd.DataFrame([line + [""] * (width - len(line)) for line in lines], dtype=object), []


def _find_header(grid: pd.DataFrame, column_map: ColumnMap) -> int | None:
    for index in range(min(HEADER_SEARCH_ROWS, len(grid))):
        known = {
            column_map.aliases.get(normalize_name(cell))
            for cell in grid.iloc[index]
            if not _is_empty(cell)
        } - {None}
        if len(known) >= 2:
            return index
    return None


def _is_empty(value) -> bool:
    if isinstance(value, str):
        return not value.strip()
    return value is None or bool(pd.isna(value))
