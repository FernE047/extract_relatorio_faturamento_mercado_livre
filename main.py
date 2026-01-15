import re
from typing import Any
import warnings
from openpyxl import load_workbook
from os import listdir

def remove_headers(data: list[Any]) -> None:
    if not data:
        return
    while data[0][0] != "N° NF-e":
        data.pop(0)
    data.pop(0)

def extract_data_from_file(file_path: str) -> list[Any]:
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", category=UserWarning, module=re.escape('openpyxl.styles.stylesheet'))
        wb = load_workbook(file_path)
    ws = wb.active
    if ws is None:
        raise ValueError("A planilha não contém nenhuma aba ativa.")
    dados_brutos: list[Any] = []
    for row in ws.iter_rows(values_only=True):
        dados_brutos.append(list(row))
    return dados_brutos

def extract_data(file_path: str) -> list[Any]:
    data = extract_data_from_file(file_path)
    remove_headers(data)
    return data

def get_faturamentos_sheet() -> list[Any]:
    dados_brutos: list[Any] = []
    files = listdir("data/")
    for file in files:
        if not file.startswith("Relatorio_Faturamento_MercadoLivre"):
            continue
        dados_brutos.extend(extract_data(f"data/{file}"))
    return dados_brutos

def save_to_csv(data: list[Any]) -> None:
    import csv
    with open("out/faturamentos.csv", mode="w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerows(data)

def main() -> None:
    faturamentos = get_faturamentos_sheet()
    data = filter_gastos_data(faturamentos)
    save_to_csv(data)

if __name__ == "__main__":
    main()