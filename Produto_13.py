#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 13 — Aplicação da metodologia: bagaço de cana em Pernambuco (2025)
===========================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Função deste produto
--------------------
Demonstrar a estimação de uma variável energética não diretamente disponível
(bagaço de cana) a partir de:

1. um dado observado: produção de cana-de-açúcar em Pernambuco em 2025;
2. um coeficiente técnico físico de geração de bagaço;
3. um fator de equivalência energética para conversão da massa estimada em tep.

É fundamental distinguir os dois coeficientes:

A) Coeficiente técnico físico:
       0,270 t de bagaço / t de cana processada
   Função: estimar a MASSA de bagaço gerada.
   Referência principal: Tolmasquim (2016, p. 166).

B) Fator de equivalência energética:
       0,213 tep / t de bagaço
   Função: converter a massa estimada de bagaço em ENERGIA.
   Referência: EPE (2022), conforme metodologia do BEN.

Resultado utilizado na dissertação
----------------------------------
Produção de cana-de-açúcar em Pernambuco em 2025:
    13.902.158 t

Estimativa de bagaço:
    13.902.158 × 0,270 = 3.753.582,66 t

Conversão energética:
    3.753.582,66 × 0,213 = 799.513,10658 tep
    = 799,51 mil tep

Interpretação
-------------
O resultado é DEMONSTRATIVO, porque:
- utiliza a produção agrícola de cana como aproximação da quantidade processada;
- o coeficiente técnico pode variar com teor de fibra, umidade e condições de
  processamento;
- não representa automaticamente produção ou consumo oficial de bagaço no BEPE.

A análise com 0,280 t/t é mantida apenas como sensibilidade auxiliar e NÃO
integra o resultado utilizado na dissertação.

Dependências:
    artifact_tool

Uso:
    python Produto_13.py
    python Produto_13.py --output Produto_13_Aplicacao_Bagaco_Cana_PE_2025.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados e parâmetros
# ---------------------------------------------------------------------------

ANO_BASE = 2025
CANA_T = 13_902_158

# Coeficiente técnico físico — referência principal da dissertação
COEF_BAGACO_PRINCIPAL = 0.270  # t bagaço / t cana processada

# Sensibilidade auxiliar — NÃO utilizada como resultado principal
COEF_BAGACO_SENS = 0.280       # t bagaço / t cana

# Fator de equivalência energética do bagaço
FATOR_TEP_BAGACO = 0.213       # tep / t bagaço

URL_IBGE = "https://www.ibge.gov.br/explica/producao-agropecuaria/cana-de-acucar/pe"
URL_TOLMASQUIM = (
    "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/"
    "PublicacoesArquivos/publicacao-172/Energia%20Renov%C3%A1vel%20-%20Online%2016maio2016.pdf"
)
URL_EPE_MANUAL = (
    "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/"
    "PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"
)
URL_EMBRAPA = (
    "https://www.embrapa.br/web/agencia-de-informacao-tecnologica/cultivos/"
    "cana-de-acucar/pos-producao/processamento-da-cana-de-acucar/outros-produtos"
)

# ---------------------------------------------------------------------------
# Identidade visual
# ---------------------------------------------------------------------------

COR_VERDE = "#4F6228"
COR_VERDE_CLARO = "#EAF0E1"
COR_DOURADO = "#DDD9C4"
COR_AZUL_CLARO = "#DCE6F1"
COR_AMARELO = "#FFF2CC"
COR_BRANCO = "#FFFFFF"
FONTE = "Arial"


def titulo(ws, texto: str, ultima_coluna: str) -> None:
    ws.merge_cells(f"A1:{ultima_coluna}1")
    ws.get_range("A1").values = [[texto]]
    ws.get_range(f"A1:{ultima_coluna}1").format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO, "size": 12},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "row_height": 24,
    }


def cabecalho(rng) -> None:
    rng.format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }


def corpo(rng) -> None:
    rng.format = {
        "font": {"name": FONTE, "size": 10},
        "vertical_alignment": "top",
        "wrap_text": True,
    }


def largura(ws, mapa: dict[str, float]) -> None:
    for col, w in mapa.items():
        ws.get_range(f"{col}:{col}").format.column_width = w


def construir_workbook():
    wb = Workbook.create()

    # ------------------------------------------------------------------
    # 1. LEIA-ME
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("LEIA-ME")
    titulo(ws, "PRODUTO 13 — APLICAÇÃO DA METODOLOGIA: BAGAÇO DE CANA EM PERNAMBUCO (2025)", "B")
    leia = [
        ["Objetivo", "Demonstrar a estimação de uma informação não disponível diretamente a partir de um dado observado, um coeficiente técnico físico e posterior conversão energética."],
        ["Escopo", "Caso demonstrativo dos Produtos 10–13. Não corresponde a valor oficial do BEPE."],
        ["Dado observado", "Produção de cana-de-açúcar em Pernambuco em 2025: 13.902.158 t — IBGE/PAM."],
        ["Coeficiente técnico físico", "0,270 t de bagaço por t de cana processada — Tolmasquim (2016, p. 166)."],
        ["Função do coeficiente técnico", "Estimar a massa física de bagaço gerada a partir da quantidade de cana processada."],
        ["Fator de equivalência energética", "0,213 tep por t de bagaço — EPE/BEN."],
        ["Função do fator energético", "Converter a massa estimada de bagaço em energia; não estima quantidade física de bagaço."],
        ["Estimativa de bagaço", "3.753.582,66 t de bagaço."],
        ["Resultado energético", "799,51 mil tep."],
        ["Limitação principal", "O IBGE informa cana produzida, enquanto o coeficiente técnico se refere à cana processada. A dissertação usa a produção como aproximação da quantidade processada."],
        ["Variabilidade do coeficiente", "O rendimento de bagaço pode variar com teor de fibra, umidade e condições de processamento; o coeficiente de 0,270 t/t não é específico de Pernambuco."],
        ["Sensibilidade auxiliar", "O valor de 0,280 t/t é mantido apenas como comparação histórica/auxiliar e não integra o resultado utilizado na dissertação."],
        ["Regra metodológica demonstrada", "Quando a variável não está disponível, pode ser estimada por relação técnica conhecida, desde que a fonte, a hipótese e a limitação sejam explicitadas."],
        ["Relação com a dissertação", "Caso de bagaço da Tabela 8; resultado de 799,51 mil tep na Tabela 9 e discussão da Seção 6.4."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    largura(ws, {"A": 36, "B": 110})
    ws.freeze_panes.freeze_rows(2)

    # ------------------------------------------------------------------
    # 2. DADOS_ORIGINAIS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DADOS_ORIGINAIS")
    titulo(ws, "DADO AGRÍCOLA DE PARTIDA — PERNAMBUCO 2025", "H")
    headers = ["Variável", "Valor", "Unidade", "Ano", "Fonte", "Localização", "Classificação", "Observação"]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))
    ws.get_range("A4:H4").values = [[
        "Produção de cana-de-açúcar em Pernambuco",
        CANA_T,
        "t",
        ANO_BASE,
        "IBGE — Produção Agrícola Municipal (PAM)",
        "IBGE Explica — Produção de Cana-de-açúcar em Pernambuco: quantidade produzida, 2025",
        "Dado direto",
        "Produção agrícola estadual; não equivale automaticamente à quantidade efetivamente processada em usinas.",
    ]]
    corpo(ws.get_range("A4:H4"))
    ws.get_range("A4:H4").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:H4").format.font = {"name": FONTE, "bold": True}
    ws.get_range("B4").format.number_format = "#,##0"
    largura(ws, {"A": 42, "B": 18, "C": 10, "D": 10, "E": 43, "F": 63, "G": 17, "H": 72})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 3. COEFICIENTES
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("COEFICIENTES")
    titulo(ws, "COEFICIENTES UTILIZADOS — DISTINÇÃO ENTRE RELAÇÃO FÍSICA E EQUIVALÊNCIA ENERGÉTICA", "H")
    headers = ["Parâmetro", "Valor", "Unidade", "Natureza", "Função no cálculo", "Fonte", "Localização", "Status"]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    rows = [
        [
            "Geração de bagaço — referência principal",
            COEF_BAGACO_PRINCIPAL,
            "t bagaço/t cana processada",
            "Coeficiente técnico físico",
            "Estimar a massa de bagaço a partir da quantidade de cana processada.",
            "Tolmasquim (2016)",
            "Energia renovável: hidráulica, biomassa, eólica, solar, oceânica, p. 166.",
            "UTILIZADO NA DISSERTAÇÃO",
        ],
        [
            "Fator energético do bagaço",
            FATOR_TEP_BAGACO,
            "tep/t bagaço",
            "Fator de equivalência energética",
            "Converter a massa estimada de bagaço em tep.",
            "EPE — BEN / Manual Metodológico",
            "Fator de equivalência energética adotado na metodologia do BEN.",
            "UTILIZADO NA DISSERTAÇÃO",
        ],
        [
            "Geração de bagaço — sensibilidade auxiliar",
            COEF_BAGACO_SENS,
            "t bagaço/t cana",
            "Coeficiente técnico físico",
            "Testar sensibilidade do resultado à hipótese de geração física de bagaço.",
            "Embrapa",
            "Valor aproximado; dependente do teor de fibra da cana processada.",
            "AUXILIAR — NÃO USADO NO RESULTADO DA DISSERTAÇÃO",
        ],
    ]
    ws.get_range("A4:H6").values = rows
    corpo(ws.get_range("A4:H6"))
    ws.get_range("A4:H5").format.fill = COR_VERDE_CLARO
    ws.get_range("A6:H6").format.fill = COR_AMARELO
    ws.get_range("B4:B6").format.number_format = "0.000"
    largura(ws, {"A": 42, "B": 13, "C": 28, "D": 31, "E": 60, "F": 38, "G": 63, "H": 44})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 4. ESTIMATIVA
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("ESTIMATIVA")
    titulo(ws, "ESTIMATIVA DE BAGAÇO E CONVERSÃO ENERGÉTICA", "H")
    headers = [
        "Caso", "Cana de origem (t)", "Coef. físico (t bagaço/t cana)",
        "Bagaço estimado (t)", "Fator energético (tep/t bagaço)",
        "Energia (tep)", "Energia (mil tep)", "Interpretação"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    # Parâmetros dedicados, evitando "magic numbers" nas fórmulas.
    ws.get_range("J3:K3").values = [["Parâmetro", "Valor"]]
    cabecalho(ws.get_range("J3:K3"))
    ws.get_range("J4:K7").values = [
        ["Cana 2025 (t)", CANA_T],
        ["Coef. principal (t/t)", COEF_BAGACO_PRINCIPAL],
        ["Fator energético (tep/t)", FATOR_TEP_BAGACO],
        ["Coef. sensibilidade (t/t)", COEF_BAGACO_SENS],
    ]
    corpo(ws.get_range("J4:K7"))
    ws.get_range("K4").format.number_format = "#,##0"
    ws.get_range("K5:K7").format.number_format = "0.000"

    # Linha principal
    ws.get_range("A4").values = [["Resultado utilizado na dissertação"]]
    ws.get_range("B4").formulas = [["=$K$4"]]
    ws.get_range("C4").formulas = [["=$K$5"]]
    ws.get_range("D4").formulas = [["=B4*C4"]]
    ws.get_range("E4").formulas = [["=$K$6"]]
    ws.get_range("F4").formulas = [["=D4*E4"]]
    ws.get_range("G4").formulas = [["=F4/1000"]]
    ws.get_range("H4").values = [[
        "Estimativa principal: produção de cana usada como aproximação da quantidade processada; coeficiente físico de Tolmasquim (2016) e conversão energética pelo fator do BEN."
    ]]

    # Sensibilidade auxiliar
    ws.get_range("A5").values = [["Sensibilidade auxiliar — NÃO usada na dissertação"]]
    ws.get_range("B5").formulas = [["=$K$4"]]
    ws.get_range("C5").formulas = [["=$K$7"]]
    ws.get_range("D5").formulas = [["=B5*C5"]]
    ws.get_range("E5").formulas = [["=$K$6"]]
    ws.get_range("F5").formulas = [["=D5*E5"]]
    ws.get_range("G5").formulas = [["=F5/1000"]]
    ws.get_range("H5").values = [[
        "Comparação auxiliar apenas para mostrar a sensibilidade ao coeficiente físico; não substitui o resultado principal."
    ]]

    corpo(ws.get_range("A4:H5"))
    ws.get_range("A4:H4").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:H4").format.font = {"name": FONTE, "bold": True}
    ws.get_range("A5:H5").format.fill = COR_AMARELO

    ws.get_range("B4:B5").format.number_format = "#,##0"
    ws.get_range("C4:C5").format.number_format = "0.000"
    ws.get_range("D4:D5").format.number_format = "#,##0.00"
    ws.get_range("E4:E5").format.number_format = "0.000"
    ws.get_range("F4:F5").format.number_format = "#,##0.00"
    ws.get_range("G4:G5").format.number_format = "#,##0.00"

    largura(ws, {"A": 43, "B": 20, "C": 28, "D": 23, "E": 27, "F": 20, "G": 20, "H": 76, "I": 4, "J": 30, "K": 18})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 5. SENSIBILIDADE
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("SENSIBILIDADE")
    titulo(ws, "SENSIBILIDADE AUXILIAR AO COEFICIENTE FÍSICO DE GERAÇÃO DE BAGAÇO", "F")
    headers = ["Indicador", "Referência principal", "Alternativa auxiliar", "Diferença absoluta", "Diferença (%)", "Status"]
    ws.get_range("A3:F3").values = [headers]
    cabecalho(ws.get_range("A3:F3"))

    ws.get_range("A4:A5").values = [["Bagaço estimado (t)"], ["Energia (mil tep)"]]
    ws.get_range("B4").formulas = [["=ESTIMATIVA!D4"]]
    ws.get_range("C4").formulas = [["=ESTIMATIVA!D5"]]
    ws.get_range("D4").formulas = [["=C4-B4"]]
    ws.get_range("E4").formulas = [["=D4/B4*100"]]
    ws.get_range("F4").values = [["Auxiliar; não integra o resultado da dissertação"]]

    ws.get_range("B5").formulas = [["=ESTIMATIVA!G4"]]
    ws.get_range("C5").formulas = [["=ESTIMATIVA!G5"]]
    ws.get_range("D5").formulas = [["=C5-B5"]]
    ws.get_range("E5").formulas = [["=D5/B5*100"]]
    ws.get_range("F5").values = [["Auxiliar; não integra o resultado da dissertação"]]

    corpo(ws.get_range("A4:F5"))
    ws.get_range("A4:F5").format.fill = COR_AMARELO
    ws.get_range("B4:D4").format.number_format = "#,##0.00"
    ws.get_range("B5:D5").format.number_format = "#,##0.00"
    ws.get_range("E4:E5").format.number_format = "0.00"
    largura(ws, {"A": 28, "B": 22, "C": 22, "D": 22, "E": 17, "F": 46})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 6. RASTREABILIDADE
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RASTREABILIDADE")
    titulo(ws, "RASTREABILIDADE DO PRODUTO 13", "I")
    headers = ["Etapa", "Entrada", "Fonte", "Tratamento", "Saída", "Unidade", "Classificação", "Limitação", "URL"]
    ws.get_range("A3:I3").values = [headers]
    cabecalho(ws.get_range("A3:I3"))

    rows = [
        [
            "Dado agrícola",
            "13.902.158 t de cana",
            "IBGE/PAM 2025",
            "Seleção de Pernambuco e ano de 2025",
            CANA_T,
            "t cana",
            "Dado direto",
            "Produção agrícola não equivale necessariamente à cana efetivamente processada em usinas.",
            URL_IBGE,
        ],
        [
            "Estimativa física do bagaço",
            "13.902.158 t de cana",
            "Tolmasquim (2016, p. 166)",
            "Multiplicação por 0,270 t de bagaço/t de cana processada",
            None,
            "t bagaço",
            "Estimativa por coeficiente técnico",
            "A produção de cana é usada como aproximação da quantidade processada; o coeficiente pode variar com condições regionais e de processamento.",
            URL_TOLMASQUIM,
        ],
        [
            "Conversão energética",
            "Bagaço estimado",
            "EPE — Manual Metodológico do BEN (2022)",
            "Multiplicação por 0,213 tep/t de bagaço",
            None,
            "mil tep",
            "Conversão energética",
            "O fator converte massa em energia e não deve ser confundido com o coeficiente técnico físico de geração de bagaço.",
            URL_EPE_MANUAL,
        ],
        [
            "Sensibilidade auxiliar",
            "Mesmo dado agrícola",
            "Embrapa",
            "Repetição com 0,280 t de bagaço/t de cana",
            None,
            "mil tep",
            "Análise auxiliar",
            "Não integra o resultado utilizado na dissertação; valor não específico de Pernambuco.",
            URL_EMBRAPA,
        ],
    ]
    ws.get_range("A4:I7").values = rows
    ws.get_range("E5").formulas = [["=ESTIMATIVA!D4"]]
    ws.get_range("E6").formulas = [["=ESTIMATIVA!G4"]]
    ws.get_range("E7").formulas = [["=ESTIMATIVA!G5"]]
    corpo(ws.get_range("A4:I7"))
    ws.get_range("A4:I6").format.fill = COR_VERDE_CLARO
    ws.get_range("A7:I7").format.fill = COR_AMARELO
    ws.get_range("E4").format.number_format = "#,##0"
    ws.get_range("E5").format.number_format = "#,##0.00"
    ws.get_range("E6:E7").format.number_format = "#,##0.00"
    largura(ws, {"A": 28, "B": 37, "C": 45, "D": 60, "E": 21, "F": 15, "G": 34, "H": 77, "I": 69})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 7. DECISAO_FINAL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DECISAO_FINAL")
    titulo(ws, "RESULTADO UTILIZADO NA DISSERTAÇÃO — PRODUTO 13", "G")
    headers = ["Item", "Decisão", "Justificativa", "Uso na dissertação"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))

    decisoes = [
        [
            "Dado de partida",
            "13.902.158 t de cana produzida em Pernambuco em 2025",
            "Valor anual publicado pelo IBGE/PAM.",
            "Dado observado da Tabela 9.",
        ],
        [
            "Coeficiente técnico físico",
            "0,270 t de bagaço/t de cana processada",
            "Referência principal: Tolmasquim (2016, p. 166).",
            "Estimativa da massa de bagaço.",
        ],
        [
            "Estimativa de bagaço",
            "3.753.582,66 t",
            "13.902.158 × 0,270.",
            "Variável derivada por coeficiente técnico.",
        ],
        [
            "Fator de equivalência energética",
            "0,213 tep/t de bagaço",
            "Fator de conversão energética adotado na metodologia do BEN.",
            "Conversão da massa estimada em tep.",
        ],
        [
            "Resultado energético",
            "799,51 mil tep",
            "3.753.582,66 × 0,213 / 1.000.",
            "Resultado apresentado na Tabela 9.",
        ],
        [
            "Distinção metodológica",
            "0,270 t/t ≠ 0,213 tep/t",
            "O primeiro é coeficiente físico de geração de bagaço; o segundo é fator de equivalência energética.",
            "Evita confundir estimativa de quantidade com conversão energética.",
        ],
        [
            "Limitação",
            "Resultado demonstrativo, não produção ou consumo oficial de bagaço do BEPE",
            "A produção de cana é usada como aproximação da quantidade processada e o coeficiente técnico pode variar.",
            "Ressalva da Seção 6.4.",
        ],
        [
            "Sensibilidade 0,280 t/t",
            "Manter apenas como análise auxiliar",
            "Não foi utilizada no resultado da dissertação.",
            "Não substituir o valor principal.",
        ],
    ]
    ws.get_range("A4:D11").values = decisoes
    corpo(ws.get_range("A4:D11"))
    ws.get_range("A4:D9").format.fill = COR_VERDE_CLARO
    ws.get_range("A11:D11").format.fill = COR_AMARELO

    # KPI lateral
    ws.merge_cells("F3:G3")
    ws.get_range("F3").values = [["RESULTADO-CHAVE"]]
    ws.get_range("F3:G3").format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO},
        "horizontal_alignment": "center",
    }
    ws.get_range("F4:G8").values = [
        ["Cana 2025", "13.902.158 t"],
        ["Coef. físico", "0,270 t bagaço/t cana"],
        ["Bagaço estimado", "3.753.582,66 t"],
        ["Fator energético", "0,213 tep/t bagaço"],
        ["Resultado", "799,51 mil tep"],
    ]
    corpo(ws.get_range("F4:G8"))
    ws.get_range("F4:F8").format = {"fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ws.get_range("G8").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True, "size": 12}, "horizontal_alignment": "center"}

    largura(ws, {"A": 33, "B": 55, "C": 63, "D": 50, "E": 4, "F": 21, "G": 34})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 8. REFERENCIAS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("REFERENCIAS")
    titulo(ws, "REFERÊNCIAS — PRODUTO 13", "D")
    headers = ["Referência", "Uso no Produto 13", "URL", "Status"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))

    refs = [
        [
            "IBGE. Instituto Brasileiro de Geografia e Estatística. Produção de cana-de-açúcar em Pernambuco. Produção Agrícola Municipal. Rio de Janeiro: IBGE, 2026. Acesso em: 21 nov. 2026.",
            "Fonte da produção estadual de cana-de-açúcar em 2025: 13.902.158 t.",
            URL_IBGE,
            "BASE DO DADO",
        ],
        [
            "TOLMASQUIM, Mauricio Tiomno (coord.). Energia renovável: hidráulica, biomassa, eólica, solar, oceânica. Rio de Janeiro: Empresa de Pesquisa Energética, 2016. 452 p. ISBN 978-85-60025-06-0. p. 166. Acesso em: 21 nov. 2026.",
            "Referência principal do coeficiente técnico físico de 0,270 t de bagaço por tonelada de cana processada.",
            URL_TOLMASQUIM,
            "BASE DO COEFICIENTE TÉCNICO",
        ],
        [
            "EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, jun. 2022. (NT-EPE-DEA-SEE 005/2021).",
            "Referência metodológica do fator de equivalência energética do bagaço: 0,213 tep/t.",
            URL_EPE_MANUAL,
            "BASE DA CONVERSÃO ENERGÉTICA",
        ],
        [
            "EMBRAPA. Agência de Informação Tecnológica — Cana-de-açúcar: outros produtos.",
            "Referência auxiliar para sensibilidade com aproximadamente 0,280 t de bagaço/t de cana; não integra o resultado da dissertação.",
            URL_EMBRAPA,
            "AUXILIAR — NÃO UTILIZADA NO RESULTADO",
        ],
    ]
    ws.get_range("A4:D7").values = refs
    corpo(ws.get_range("A4:D7"))
    ws.get_range("A4:D6").format.fill = COR_VERDE_CLARO
    ws.get_range("A7:D7").format.fill = COR_AMARELO
    largura(ws, {"A": 112, "B": 75, "C": 70, "D": 34})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 13 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_13_Aplicacao_Bagaco_Cana_PE_2025.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
