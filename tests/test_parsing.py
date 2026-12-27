from datetime import date, datetime

import pytest

from consolidador.consolidation import parse_date, parse_value


@pytest.mark.parametrize("raw, expected", [
    ("05/10/2026", date(2026, 10, 5)),
    ("2026-10-05", date(2026, 10, 5)),
    ("2026-10-05 00:00:00", date(2026, 10, 5)),
    ("05/10/26", date(2026, 10, 5)),
    (datetime(2026, 10, 5, 14, 30), date(2026, 10, 5)),
    (46300, date(2026, 10, 5)),  # data do Excel sem formatação
])
def test_parse_date_accepts_common_formats(raw, expected):
    assert parse_date(raw) == expected


@pytest.mark.parametrize("raw", [20261005, 20261005.0, "20261005"])
def test_parse_date_accepts_yyyymmdd(raw):
    assert parse_date(raw) == date(2026, 10, 5)


@pytest.mark.parametrize("raw", [
    "31/02/2026", "2026-13-05", "ontem", "01/01/1900",
    20261399,                # aaaammdd com mês 13
    99_999_999_999,          # estoura o intervalo de datas
    -1_000_000_000,
    float("nan"),
    float("inf"),
])
def test_parse_date_rejects_invalid_dates(raw):
    with pytest.raises(ValueError):
        parse_date(raw)


@pytest.mark.parametrize("raw, expected", [
    ("R$ 1.234,56", 1234.56),
    ("1234,5", 1234.5),
    ("1234.56", 1234.56),
    ("1,234.56", 1234.56),
    ("1.234", 1234.0),
    ("R$\xa0 59,90", 59.9),
    (1234.567, 1234.57),
    (0, 0.0),
])
def test_parse_value_accepts_brazilian_and_numeric_formats(raw, expected):
    assert parse_value(raw) == expected


@pytest.mark.parametrize("raw", ["a combinar", "12,3,4", "-10,00", "R$"])
def test_parse_value_rejects_invalid_values(raw):
    with pytest.raises(ValueError):
        parse_value(raw)
