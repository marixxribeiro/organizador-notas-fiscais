# ==========================================================
#  Organizador de Notas Fiscais
#  Lê as notas fiscais (XML) de uma pasta, organiza os
#  arquivos por fornecedor e gera um relatório em Excel.
# ==========================================================

import shutil
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}


# ----------------------------------------------------------
# Receita 1: ler uma nota e devolver os dados dela
# ----------------------------------------------------------
def ler_nota(arquivo):
    try:
        raiz = ET.parse(arquivo).getroot()
    except ET.ParseError:
        return None  # devolve "nada" quando o arquivo está estragado

    emitente = raiz.find(".//nfe:emit/nfe:xNome", NS).text
    numero = raiz.find(".//nfe:ide/nfe:nNF", NS).text
    data = raiz.find(".//nfe:ide/nfe:dhEmi", NS).text
    valor = raiz.find(".//nfe:total/nfe:ICMSTot/nfe:vNF", NS).text

    return [data[:10], emitente, int(numero), float(valor)]


# ----------------------------------------------------------
# Receita 2: copiar a nota para a pasta do fornecedor
# ----------------------------------------------------------
def organizar_arquivo(arquivo, dados, destino):
    data = dados[0]
    emitente = dados[1]
    numero = dados[2]

    pasta_fornecedor = destino / emitente
    pasta_fornecedor.mkdir(parents=True, exist_ok=True)

    nome_novo = data + "_" + emitente + "_NF" + str(numero) + ".xml"
    shutil.copy(arquivo, pasta_fornecedor / nome_novo)


# ----------------------------------------------------------
# Receita 3: criar a planilha Excel com todas as notas
# ----------------------------------------------------------
def criar_planilha(linhas, caminho):
    planilha = Workbook()
    aba = planilha.active
    aba.title = "Notas"

    aba.append(["Data", "Fornecedor", "Número", "Valor"])

    for linha in linhas:
        aba.append(linha)

    # Linha de total
    ultima_linha = aba.max_row
    formula = "=SUM(D2:D" + str(ultima_linha) + ")"
    aba.append(["", "", "TOTAL", formula])

    # Cabeçalho e total em negrito
    for celula in aba[1]:
        celula.font = Font(bold=True)
    for celula in aba[aba.max_row]:
        celula.font = Font(bold=True)

    # Largura das colunas
    aba.column_dimensions["A"].width = 12
    aba.column_dimensions["B"].width = 32
    aba.column_dimensions["C"].width = 10
    aba.column_dimensions["D"].width = 14

    # Valores em formato de dinheiro
    for celula in aba["D"]:
        celula.number_format = "R$ #,##0.00"

    planilha.save(caminho)


# ----------------------------------------------------------
# Programa principal: usa as 3 receitas acima
# ----------------------------------------------------------
pasta = Path("notas")
destino = Path("notas_organizadas")
destino.mkdir(exist_ok=True)

linhas = []

for arquivo in pasta.glob("*.xml"):
    dados = ler_nota(arquivo)

    if dados is None:
        print("⚠️ Arquivo com problema, pulei:", arquivo.name)
        continue

    organizar_arquivo(arquivo, dados, destino)
    linhas.append(dados)
    print("✅", arquivo.name, "→", dados[1])

linhas.sort()
criar_planilha(linhas, destino / "relatorio.xlsx")

print()
print("Pronto!", len(linhas), "notas organizadas.")
print("Relatório salvo em:", destino / "relatorio.xlsx")