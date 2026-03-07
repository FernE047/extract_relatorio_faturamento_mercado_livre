import json
from pathlib import Path
import warnings
import re
import csv
from datetime import datetime, timedelta
from openpyxl import load_workbook
from typing import Any
from os import listdir

INPUT_FOLDER = Path("data")
OUT_FOLDER = Path("out")
CONFIG_FOLDER = Path("config")
with open(CONFIG_FOLDER / "filter.json", "r", encoding="utf-8") as filters_file:
    filters = json.load(filters_file)
COLETA_FULL_CASES = tuple(filters["COLETA_FULL_CASES"])
ARMAZENAMENTO_FULL_CASES = tuple(filters["ARMAZENAMENTO_FULL_CASES"])
PUBLICIDADE_CASES = tuple(filters["PUBLICIDADE_CASES"])
DEVOLUCAO_CASES = tuple(filters["DEVOLUCAO_CASES"])
OUTROS_CASES = tuple(filters["OUTROS_CASES"])
NOT_IMPLEMENTED_CASES: set[str] = set()


def current_fechamento() -> str:
    hoje = datetime.today()
    primeiro_dia_mes_atual = hoje.replace(day=1)
    ultimo_dia_mes_anterior = primeiro_dia_mes_atual - timedelta(days=1)
    return ultimo_dia_mes_anterior.strftime("%Y%m")


def day_05_current_month() -> str:
    hoje = datetime.today()
    return hoje.replace(day=5).strftime("%d/%m/%Y")


class FaturamentoML:
    def __init__(self, responsavel: str, cliente: str) -> None:
        self.armazenamento_full = 0.0
        self.coleta_full = 0.0
        self.devolucao = 0.0
        self.publicidade = 0.0
        self.current_fechamento = current_fechamento()
        self.data_primeira_parcela = day_05_current_month()
        self.responsavel = responsavel
        self.name = cliente
        self.sheets_path = INPUT_FOLDER / responsavel / cliente

    def to_row(self, value: float, description: str) -> list[Any]:
        value_str = f"{value:.2f}".replace(".", ",")
        return [
            "",
            self.current_fechamento,
            self.data_primeira_parcela,
            self.data_primeira_parcela,
            "Débito",
            "",
            1,
            f"{description} - {self.name}",
            value_str,
            description,
            self.responsavel,
            "Pago",
            self.name,
            "Mercado Livre",
            "",
            "true",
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


def extract_data_from_file(file_path: Path) -> list[Any]:
    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            category=UserWarning,
            module=re.escape("openpyxl.styles.stylesheet"),
        )
        wb = load_workbook(file_path)
    ws = wb.active
    if ws is None:
        raise ValueError("A planilha não contém nenhuma aba ativa.")
    dados_brutos: list[Any] = []
    for row in ws.iter_rows(values_only=True):
        dados_brutos.append(list(row))
    return dados_brutos


def extract_data(file_path: Path) -> list[Any]:
    data = extract_data_from_file(file_path)
    remove_headers(data)
    return data


def get_faturamentos_sheet(sheets_path: Path) -> list[Any]:
    dados_brutos: list[Any] = []
    files = listdir(sheets_path)
    for file in files:
        if not file.startswith("Relatorio_Faturamento_MercadoLivre"):
            continue
        dados_brutos.extend(extract_data(sheets_path / file))
    return dados_brutos


def save_to_csv(responsavel: Path, data: list[Any]) -> None:
    if NOT_IMPLEMENTED_CASES:
        print(f"Casos não implementados para {responsavel}:")
        for case in NOT_IMPLEMENTED_CASES:
            print(case)
        raise NotImplementedError(f"Existem casos não implementados para {responsavel}.")
    responsavel.mkdir(parents=True, exist_ok=True)
    with open(responsavel / "faturamentos.csv", mode="w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerows(data)


def filter_description(
    description: str, faturamento_ml: FaturamentoML, value: float
) -> None:
    descricao = description.lower()
    if descricao in COLETA_FULL_CASES:
        faturamento_ml.coleta_full += value
        return
    if descricao in ARMAZENAMENTO_FULL_CASES:
        faturamento_ml.armazenamento_full += value
        return
    if descricao in PUBLICIDADE_CASES:
        faturamento_ml.publicidade += value
        return
    if descricao in DEVOLUCAO_CASES:
        faturamento_ml.devolucao += value
        return
    if descricao in OUTROS_CASES:
        return
    NOT_IMPLEMENTED_CASES.add(descricao)


def is_data_valid(data: datetime) -> bool:
    today = datetime.today()
    first_day_of_current_month = datetime(today.year, today.month, 1)
    last_day_of_previous_month = first_day_of_current_month - timedelta(days=1)
    first_day_of_previous_month = datetime(
        last_day_of_previous_month.year, last_day_of_previous_month.month, 1
    )
    # return first_day_of_previous_month <= data <= last_day_of_previous_month
    a = first_day_of_previous_month - timedelta(days=1)
    b = datetime(a.year, a.month, 1)
    return b <= data <= a


def filter_gastos_data(faturamentos: list[Any], faturamento_ml: FaturamentoML) -> None:
    for row in faturamentos:
        date: datetime = row[1]
        if not is_data_valid(date):
            continue
        descricao = str(row[3]).strip()
        value = float(row[7])
        filter_description(descricao, faturamento_ml, value)


def calculate_fechamento(faturamento: FaturamentoML) -> None:
    faturamentos = get_faturamentos_sheet(faturamento.sheets_path)
    if not faturamentos:
        print(f"Não foram encontrados dados de faturamento para {faturamento.name}.")
        return
    filter_gastos_data(faturamentos, faturamento)


def main() -> None:
    lines: list[list[Any]] = []
    for responsavel in INPUT_FOLDER.iterdir():
        if not responsavel.is_dir():
            continue
        for cliente in responsavel.iterdir():
            if not cliente.is_dir():
                continue
            print(f"Processando dados de faturamento para {cliente.name}...")
            faturamento = FaturamentoML(responsavel.name, cliente.name)
            calculate_fechamento(faturamento)
            lines.extend(faturamento.to_rows())
        save_to_csv(responsavel,lines)
        print(f"Dados de faturamento para {responsavel.name} processados e salvos com sucesso.")

if __name__ == "__main__":
    main()
