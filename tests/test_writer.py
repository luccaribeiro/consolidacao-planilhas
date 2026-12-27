import pandas as pd
from openpyxl import load_workbook

from consolidador.writer import write_excel


def test_text_is_written_as_text_without_control_characters(tmp_path):
    path = tmp_path / "saida.xlsx"
    tabs = {
        "Consolidado": pd.DataFrame({"Produto": ["Boné\x07 aba curva", "=1+1"], "Valor (R$)": [10.0, 20.0]}),
        "Problemas": pd.DataFrame({"Valor original": ["=HYPERLINK(\"http://x\")", "linha\x00quebrada"]}),
    }

    write_excel(tabs, path)

    workbook = load_workbook(path)
    consolidated, problems = workbook["Consolidado"], workbook["Problemas"]
    assert consolidated["A2"].value == "Boné aba curva"
    assert problems["A3"].value == "linhaquebrada"
    for cell in (consolidated["A3"], problems["A2"]):
        assert cell.data_type == "s", f"{cell.coordinate} foi gravado como fórmula"
    assert consolidated["A3"].value == "=1+1"
