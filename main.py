import warnings
import re
import csv
from datetime import datetime, timedelta
from openpyxl import load_workbook
from typing import Any
from os import listdir


def current_fechamento() -> str:
    hoje = datetime.today()
    primeiro_dia_mes_atual = hoje.replace(day=1)
    ultimo_dia_mes_anterior = primeiro_dia_mes_atual - timedelta(days=1)
    return ultimo_dia_mes_anterior.strftime("%Y%m")


def day_05_current_month() -> str:
    hoje = datetime.today()
    return hoje.replace(day=5).strftime("%d/%m/%Y")


def get_name() -> str:
    print("Digite o nome do cliente para o qual está sendo gerado o faturamento:")
    return input()


def get_responsavel() -> str:
    print("Digite o nome do responsável pelo faturamento:")
    return input()


class FaturamentoML:
    def __init__(self) -> None:
        self.armazenamento_full = 0.0
        self.coleta_full = 0.0
        self.devolucao = 0.0
        self.publicidade = 0.0
        self.current_fechamento = current_fechamento()
        self.data_primeira_parcela = day_05_current_month()
        self.name = get_name()
        self.responsavel = get_responsavel()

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


def extract_data_from_file(file_path: str) -> list[Any]:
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
    with open("out/faturamentos.csv", mode="w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerows(data)


def filter_description(
    description: str, faturamento_ml: FaturamentoML, value: float
) -> None:
    descricao = description.lower()
    if descricao in [
        "custo do serviço de coleta full",
        "custo por retirada de estoque full",
    ]:
        faturamento_ml.coleta_full += value
        return
    if descricao in [
        "tarifa pelo serviço de armazenamento full",
        "tarifa por estoque antigo no full",
    ]:
        faturamento_ml.armazenamento_full += value
        return
    if descricao in [
        "tarifa por campanha de publicidade - product ads",
        "cancelamento da tarifa por campanha de publicidade - product ads",
    ]:
        faturamento_ml.publicidade += value
        return
    if descricao in [
        "tarifa de devolução",
        "tarifa de devolução por envio externo ou intermunicipal",
        "cancelamento da tarifa por devolução",
    ]:
        faturamento_ml.devolucao += value
        return
    if descricao in [
        "cancelamento da tarifa de devolução por envio externo ou intermunicipal",
        "cancelamento da tarifa de envio extra ou intermunicipal",
        "cancelamento da taxa de parcelamento (equivalente ao acréscimo no preço pago pelo comprador)",
        "cancelamento do custo por cobrar no mercado pago",
        "cancelamento do custo por vender no mercado livre",
        "cancelamento do taxa de parcelamento",
        "custo por cobrar no mercado pago",
        "custo por vender no mercado livre",
        "tarifa de envio extra ou intermunicipal",
        "tarifa de manutenção da minha página",
        "taxa de parcelamento",
        "taxa de parcelamento (equivalente ao acréscimo no preço pago pelo comprador)",
        "tarifa por envio interno ao município",
        "cancelamento da tarifa de manutenção da minha página",
        "tarifa do mercado envios",
        "cancelamento da tarifa por envios no mercado livre",
        "tarifa de venda",
    ]:
        return
    raise ValueError(f"Descrição não mapeada: {descricao}")


def is_data_valid(data: datetime) -> bool:
    today = datetime.today()
    first_day_of_current_month = datetime(today.year, today.month, 1)
    last_day_of_previous_month = first_day_of_current_month - timedelta(days=1)
    first_day_of_previous_month = datetime(
        last_day_of_previous_month.year, last_day_of_previous_month.month, 1
    )
    return first_day_of_previous_month <= data and data <= last_day_of_previous_month


def filter_gastos_data(faturamentos: list[Any]) -> FaturamentoML:
    faturamento_ml = FaturamentoML()
    for row in faturamentos:
        date: datetime = row[1]
        if not is_data_valid(date):
            continue
        descricao = str(row[3]).strip()
        value = float(row[7])
        filter_description(descricao, faturamento_ml, value)
    return faturamento_ml


def main() -> None:
    faturamentos = get_faturamentos_sheet()
    data = filter_gastos_data(faturamentos)
    save_to_csv(data.to_rows())


if __name__ == "__main__":
    main()
