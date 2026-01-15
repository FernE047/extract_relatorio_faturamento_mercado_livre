import re
from typing import Any
import warnings
from openpyxl import load_workbook
from os import listdir

def current_fechamento() -> str:
    from datetime import datetime, timedelta
    hoje = datetime.today()
    primeiro_dia_mes_atual = hoje.replace(day=1)
    ultimo_dia_mes_anterior = primeiro_dia_mes_atual - timedelta(days=1)
    return ultimo_dia_mes_anterior.strftime("%Y%m")

def day_05_current_month() -> str:
    from datetime import datetime
    hoje = datetime.today()
    return hoje.replace(day=5).strftime("%d/%m/%Y")

class FaturamentoML:
    NAME = ""
    RESPONSAVEL = ""

    def __init__(self) -> None:
        self.armazenamento_full = 0.0
        self.coleta_full = 0.0
        self.devolucao = 0.0
        self.publicidade = 0.0
        self.current_fechamento = current_fechamento()
        self.data_primeira_parcela = day_05_current_month()

    def to_row(self, value:float, description:str) -> list[Any]:
        return [
            "",
            self.current_fechamento,
            self.data_primeira_parcela,
            self.data_primeira_parcela,
            "Débito",
            "",
            1,
            f"{description} - {self.NAME}",
            value,
            description,
            self.RESPONSAVEL,
            "Pago",
            self.NAME,
            "Mercado Livre",
            ""
        ]

    def to_rows(self) -> list[Any]:
        rows: list[Any] = []
        rows.append(self.to_row(self.armazenamento_full, "Armazenamento Full"))
        rows.append(self.to_row(self.coleta_full, "Coleta Full"))
        rows.append(self.to_row(self.devolucao, "Devolução"))
        rows.append(self.to_row(self.publicidade, "Publicidade"))
        return rows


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

def filter_gastos_data(faturamentos: list[Any]) -> FaturamentoML: ...

def main() -> None:
    faturamentos = get_faturamentos_sheet()
    data = filter_gastos_data(faturamentos)
    save_to_csv(data.to_rows())

if __name__ == "__main__":
    main()