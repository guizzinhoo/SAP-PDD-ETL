from openpyxl import Workbook, load_workbook
from pathlib import Path
import time
from calendar import monthrange
from datetime import datetime
import re
from openpyxl.formula.translate import Translator
from copy import copy

MODO_TESTE = False
MAX_LINHAS = 100

CABECALHOS = [
    "SOCPAR",
    "EMPRESA",
    "Nº DOC.",
    "TIPO",
    "DATA DOC/",
    "VALOR LÍQUIDO",
    "TEXTO",
    "CLIENTE",
    "RAZÃO",
    "DATA PAGAMENTO",
    "ENTRADO EM",
    "DT/LÇTO/",
    "DOC.FATUR.",
    "FRMPGTO",
    "REF.FATURA",
    "NAME",
    "REFERÊNCIA",
    "ITEM",
    "LÓGICA 1",
    "LÓGICA 2",
    "LÓGICA 3",
    "LÓGICA 4",
    "DATA DE VENCIMENTO (U)",
    "TEMPO",
    "DATA DE CORTE",
    "PERÍODO EM ABERTO",
    "TIPO DE CLIENTE",
    "ÁREA DE NEGÓCIO (AA)",
    "FORMA DE PAGAMENTO (Ab)",
    "TIPO DE PAGAMENTO",
    "OBSERVAÇÃO (AL)",
    "NOTA FISCAL/RPS (AE)",
    "TIPO DE NF (AD)",
    "STATUS - ANÁLISE (AM)",
    "ELEMENTO PEP (AF) ou (AI)",
    "DESCRIÇÃO PEP (AJ) / (AG) / (AH)",
    "VERTICAL (AK) / (AI)",
    "EXTRA",
    "VALIDAÇÃO",
    "MONT.EM MI (MBRL)",
    "VALOR MI (EURO)",
    "AGING CREDIT RISK",
    "AGING CREDITS AND INVENTORY",
    "AGING BILLING AND CREDIT",
    "AGING BILLING AND CREDIT 2",
    "AGING BILLING AND CREDIT 3",
    "DOCUMENTO",
    "VALIDAÇÃO CPF",
    "REGRAS CR",
    "NOME EMPRESA",
    "EMPRESA + RAZÃO",
    "Grupo de contas",
    "Counterparty Type",
    "Global Business Unit",
    "Segments"
]

MAPA_COLUNAS = {
    "Soc.parc.negócios": "SOCPAR",
    "Empresa": "EMPRESA",
    "Nº documento": "Nº DOC.",
    "Tipo de documento": "TIPO",
    "Data do documento": "DATA DOC/",
    "Montante em moeda interna": "VALOR LÍQUIDO",
    "Texto": "TEXTO",
    "Conta": "CLIENTE",
    "Conta do Razão": "RAZÃO",
    "Data de pagamento": "DATA PAGAMENTO",
    "Data de entrada": "ENTRADO EM",
    "Data de lançamento": "DT/LÇTO/",
    "DocFat.": "DOC.FATUR.",
    "FrmPgto": "FRMPGTO",
    "Referência à fatura": "REF.FATURA",
    "Name": "NAME",
    "Referência": "REFERÊNCIA",
    "Item": "ITEM"
}

COLUNAS_PROCX = {
    "W": "U",
    "AB": "AA",
    "AC": "AB",
    "AD": "AC",
    "AE": "AL",
    "AF": "AE",
    "AG": "AD",
    "AH": "AM",
    "AI": "AF",
    "AJ": "AG",
    "AK": "AH",
}

def copiar_estilo(origem, destino):
    destino.font = copy(origem.font)
    destino.fill = copy(origem.fill)
    destino.border = copy(origem.border)
    destino.alignment = copy(origem.alignment)
    destino.number_format = origem.number_format
    destino.protection = copy(origem.protection)

def gerar_base_completa(base_ref, sap, fluxo, mes):
    inicio = time.time()
    print("=" * 50)

    print("BASE")
    print(base_ref)

    print("SAP")
    print(sap)

    print("FLUXO")
    print(fluxo)

    print("MÊS")
    print(mes)

    mes_num, ano = map(int, mes.split("."))

    ultimo_dia = monthrange(ano, mes_num)[1]

    data_final_mes = datetime(ano, mes_num, ultimo_dia)

    print("Abrindo Base Modelo...")
    wb_base = load_workbook(base_ref)

    ws_base = wb_base["Base"]

    print("Abrindo SAP...")
    wb_sap = load_workbook(sap, data_only=True)

    print(f"Tempo SAP: {time.time() - inicio:.2f}s")
    print("OK")

    ws_sap = wb_sap.active

    # NÃO ABRIR O FLUXO
    nome_fluxo = Path(fluxo).name

    print("Fluxo referenciado:")
    print(nome_fluxo)

    print("Abas Base:")
    print(wb_base.sheetnames)

    ws_base = wb_base["Base"]

    print("Linhas:", ws_base.max_row)
    print("Colunas:", ws_base.max_column)

    cabecalho_base = {}

    for cell in ws_base[1]:
        cabecalho_base[cell.value] = cell.column_letter

    print("Abas SAP:")
    print(wb_sap.sheetnames)

    ws_sap = wb_sap[wb_sap.sheetnames[0]]

    print("\nCabeçalhos SAP:")

    cabecalho_sap = {}

    for cell in ws_sap[1]:
        cabecalho_sap[cell.value] = cell.column_letter
        print(f"{cell.column_letter} -> {cell.value}")

    print("\nMapa Base")
    print(cabecalho_base)

    print("\nMapa SAP")
    print(cabecalho_sap)

    print("Linhas SAP:", ws_sap.max_row)
    print("Colunas SAP:", ws_sap.max_column)

    print("Linhas Base:", ws_base.max_row)
    print("Colunas Base:", ws_base.max_column)

    if MODO_TESTE:
        ultima_linha = min(ws_sap.max_row, MAX_LINHAS + 1)
    else:
        ultima_linha = ws_sap.max_row

    copiar_sap_para_base(
        ws_sap,
        ws_base,
        cabecalho_sap,
        cabecalho_base,
        ultima_linha
    )

    replicar_formulas(
        ws_base,
        ultima_linha,
        nome_fluxo,
        data_final_mes
    )

    print("\nConferindo primeiras linhas:")

    for linha in range(2, 6):
        print(
            f"Linha {linha}: "
            f"SAP Empresa={ws_sap[f'B{linha}'].value} | "
            f"Base Empresa={ws_base[f'B{linha}'].value}"
        )

    print(f"Importando {ultima_linha - 1} registros do SAP...")

   # replicar_formulas(ws_base, ultima_linha)

    saida = Path(base_ref).with_name(
        f"Base completa {mes}.xlsx"
    )
    print("S2 =", ws_base["S2"].value)
    print("T2 =", ws_base["T2"].value)
    print("W2 =", ws_base["W2"].value)

    wb_base.save(saida)

    wb = load_workbook(saida, data_only=False)
    ws = wb["Base"]

    print(ws["S2"].value)
    print(ws["T2"].value)
    print(ws["W2"].value)
    print(ws["Y2"].value)

    print("Arquivo salvo:")
    print(saida)

def copiar_sap_para_base(ws_sap, ws_base, cabecalho_sap, cabecalho_base, ultima_linha):

    print("Copiando SAP...")

    for linha_sap in range(2, ultima_linha + 1):

        linha_base = linha_sap

        for coluna_sap, coluna_base in MAPA_COLUNAS.items():

            coluna_origem = cabecalho_sap[coluna_sap]
            coluna_destino = cabecalho_base[coluna_base]

            destino = ws_base[f"{coluna_destino}{linha_base}"]
            origem = ws_base[f"{coluna_destino}2"]

            destino.value = ws_sap[f"{coluna_origem}{linha_sap}"].value

            copiar_estilo(origem, destino)

    print("SAP copiado.")

def replicar_formulas(ws, ultima_linha, nome_fluxo, data_final_mes):

    colunas_formula = [
        "S", "T", "U", "V",
        "W", "X", "Z", "AA",
        "AB", "AC", "AD", "AE",
        "AF", "AG", "AH", "AI",
        "AJ", "AK"
    ]

    for linha in range(2, ultima_linha + 1):

        for coluna in colunas_formula:

            formula = ws[f"{coluna}2"].value

            if formula is None:
                continue

            formula = re.sub(
                r"\[[^\]]+\.xlsx\]",
                f"[{nome_fluxo}]",
                formula
            )

            nova_formula = Translator(
                formula,
                origin=f"{coluna}2"
            ).translate_formula(
                dest=f"{coluna}{linha}"
            )

            origem = ws[f"{coluna}2"]
            destino = ws[f"{coluna}{linha}"]

            destino.value = nova_formula

            copiar_estilo(origem, destino)
        ws[f"Y{linha}"] = data_final_mes

        origem = ws["Y2"]
        destino = ws[f"Y{linha}"]

        copiar_estilo(origem, destino)

