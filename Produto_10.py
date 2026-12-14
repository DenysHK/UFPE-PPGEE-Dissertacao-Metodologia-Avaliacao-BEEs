#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 10 — Aplicação da metodologia: eletricidade em Pernambuco (2025)
=========================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Função deste produto
--------------------
Documentar a aplicação da metodologia a um dado institucional diretamente
disponível de eletricidade em Pernambuco, demonstrando:

1. obtenção direta do dado;
2. rastreabilidade da fonte;
3. verificação de significado e abrangência;
4. conversão para unidade energética;
5. registro explícito das limitações conceituais.

Resultado efetivamente utilizado na dissertação
------------------------------------------------
Energia Distribuída (A), Neoenergia Pernambuco, 2025:
    14.540 GWh

Fator de equivalência energética:
    860 kcal/kWh = 0,086 tep/MWh = 0,086 mil tep/GWh

Conversão:
    14.540 GWh x 0,086 mil tep/GWh = 1.250,44 mil tep

Interpretação:
    O resultado representa a equivalência energética da variável informada
    pela distribuidora. NÃO corresponde automaticamente ao consumo final total
    de eletricidade de Pernambuco.

A Energia Distribuída:
    - não inclui a energia de compensação da geração distribuída;
    - inclui 254 GWh de suprimento a outros agentes.

Este Produto 10 é um caso demonstrativo. O balanço de eletricidade estadual
completo, incluindo geração, importação líquida, autoconsumos e demais parcelas,
é tratado no Produto 14.

Dependências:
    artifact_tool

Uso:
    python Produto_10.py
    python Produto_10.py --output Produto_10_Aplicacao_Eletricidade_PE_2025.xlsx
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
FATOR_ELETRICIDADE = 0.086  # mil tep/GWh = tep/MWh

URL_NEO = (
    "https://publicidadelegal.valor.com.br/valor/2026/02/12/"
    "NEOPERNAMBUCO1587622312022026.pdf"
)
URL_BEN_MANUAL = (
    "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/"
    "PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"
)
URL_EPE_ANUARIO = (
    "https://www.epe.gov.br/pt/publicacoes-dados-abertos/publicacoes/"
    "anuario-estatistico-de-energia-eletrica"
)
URL_ANEEL_SAMP = "https://dadosabertos.aneel.gov.br/dataset/samp-balanco"
URL_ANEEL_PRORET = "https://www2.aneel.gov.br/cedoc/pubren20221003.pdf"

DADOS = [
    {
        "variavel": "Energia Distribuída Total",
        "valor": 16311,
        "unidade": "GWh",
        "definicao": "Cativo + livre + GD.",
        "localizacao": "Indicadores operacionais e seção 4.2; PDF p. 1",
        "status": "Dado direto complementar; não selecionado como resultado da dissertação.",
    },
    {
        "variavel": "Mercado Cativo",
        "valor": 9210,
        "unidade": "GWh",
        "definicao": "Energia do mercado cativo.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar.",
    },
    {
        "variavel": "Mercado Livre + Suprimento",
        "valor": 5330,
        "unidade": "GWh",
        "definicao": "Mercado livre acrescido de suprimentos.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar.",
    },
    {
        "variavel": "Suprimento a outros agentes",
        "valor": 254,
        "unidade": "GWh",
        "definicao": "Parcela de suprimento incluída na Energia Distribuída e que não corresponde ao consumo dos clientes da distribuidora.",
        "localizacao": "Relatório da Administração 2025; informação utilizada na interpretação final da dissertação.",
        "status": "Dado direto de controle conceitual; não somar ao resultado.",
    },
    {
        "variavel": "Energia Distribuída (A)",
        "valor": 14540,
        "unidade": "GWh",
        "definicao": "Mercado cativo + mercado livre + suprimento; não considera energia de compensação da GD.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1, nota 1",
        "status": "DADO SELECIONADO NA DISSERTAÇÃO.",
    },
    {
        "variavel": "Energia Perdida (B)",
        "valor": 3261,
        "unidade": "GWh",
        "definicao": "Perdas de distribuição.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar; componente de perdas.",
    },
    {
        "variavel": "SIN + Sistema Isolado (D)",
        "valor": 17788,
        "unidade": "GWh",
        "definicao": "D = A + B + C, em que C corresponde à energia não faturada.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar; lado de suprimento/rede.",
    },
    {
        "variavel": "Energia Injetada pela GD (E)",
        "valor": 2211,
        "unidade": "GWh",
        "definicao": "Energia injetada pela geração distribuída.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar; não é consumo final.",
    },
    {
        "variavel": "Energia Injetada Total (F)",
        "valor": 20000,
        "unidade": "GWh",
        "definicao": "F = D + E.",
        "localizacao": "Tabela 'Balanço Energético'; PDF p. 1",
        "status": "Dado direto complementar; lado da oferta/rede.",
    },
]

# ---------------------------------------------------------------------------
# Identidade visual
# ---------------------------------------------------------------------------

COR_VERDE = "#4F6228"
COR_VERDE_CLARO = "#EAF0E1"
COR_DOURADO = "#DDD9C4"
COR_CINZA = "#F2F2F2"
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
    titulo(ws, "PRODUTO 10 — APLICAÇÃO DA METODOLOGIA: ELETRICIDADE EM PERNAMBUCO (2025)", "B")
    leia = [
        ["Objetivo", "Aplicar a metodologia a um dado institucional diretamente disponível de eletricidade em Pernambuco, documentando origem, significado, unidade, conversão e compatibilidade conceitual."],
        ["Escopo", "Caso demonstrativo dos Produtos 10–13. Não corresponde à elaboração parcial nem completa do BEPE; o balanço de eletricidade estadual completo é tratado no Produto 14."],
        ["Fonte primária do valor", "Companhia Energética de Pernambuco — Relatório da Administração 2025, publicado em 2026; Neoenergia Pernambuco é o nome comercial da distribuidora."],
        ["Referência metodológica", "EPE — Balanço Energético Nacional: manual metodológico, 2. ed., 2022."],
        ["Ano-base", 2025],
        ["Variável selecionada", "Energia Distribuída (A) = 14.540 GWh."],
        ["Conversão utilizada", "860 kcal/kWh = 0,086 tep/MWh = 0,086 mil tep/GWh."],
        ["Resultado utilizado na dissertação", "14.540 GWh × 0,086 mil tep/GWh = 1.250,44 mil tep."],
        ["Interpretação", "O resultado representa a equivalência energética da variável informada pela distribuidora e não deve ser interpretado como o consumo final total de eletricidade de Pernambuco."],
        ["Limitação — GD", "A Energia Distribuída não inclui a energia de compensação da geração distribuída."],
        ["Limitação — suprimento", "A Energia Distribuída inclui 254 GWh de suprimento a outros agentes, que não correspondem ao consumo dos clientes da distribuidora."],
        ["Regra metodológica demonstrada", "A conversão para tep não resolve, por si só, a compatibilidade conceitual. Antes de incorporar um valor ao balanço, devem ser verificados significado, abrangência, período e unidade."],
        ["Relação com a dissertação", "Caso de eletricidade da Tabela 8; resultado da Tabela 9 e discussão da Seção 6.4."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    largura(ws, {"A": 31, "B": 112})
    ws.freeze_panes.freeze_rows(2)

    # ------------------------------------------------------------------
    # 2. DADOS_ORIGINAIS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DADOS_ORIGINAIS")
    titulo(ws, "DADOS OPERACIONAIS DE ELETRICIDADE — PERNAMBUCO 2025", "H")
    headers = [
        "Variável", "Valor 2025", "Unidade", "Definição/observação",
        "Fonte", "Localização na fonte", "URL", "Status metodológico"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))
    rows = []
    for d in DADOS:
        rows.append([
            d["variavel"], d["valor"], d["unidade"], d["definicao"],
            "Companhia Energética de Pernambuco — Relatório da Administração 2025",
            d["localizacao"], URL_NEO, d["status"],
        ])
    end = 3 + len(rows)
    ws.get_range(f"A4:H{end}").values = rows
    corpo(ws.get_range(f"A4:H{end}"))
    ws.get_range(f"B4:B{end}").format.number_format = "#,##0"
    # Destacar a variável selecionada.
    selected_row = 4 + next(i for i, d in enumerate(DADOS) if d["variavel"] == "Energia Distribuída (A)")
    ws.get_range(f"A{selected_row}:H{selected_row}").format.fill = COR_VERDE_CLARO
    ws.get_range(f"A{selected_row}:H{selected_row}").format.font = {"name": FONTE, "bold": True}
    largura(ws, {"A": 31, "B": 14, "C": 11, "D": 52, "E": 42, "F": 45, "G": 61, "H": 46})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 3. CONVERSAO_TEP
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("CONVERSAO_TEP")
    titulo(ws, "CONVERSÃO ENERGÉTICA — ELETRICIDADE (BEN)", "I")
    headers = ["Variável", "Valor (GWh)", "Fator (mil tep/GWh)", "Valor (mil tep)", "Origem do fator", "Observação", None, "Parâmetro", "Valor"]
    ws.get_range("A3:I3").values = [headers]
    cabecalho(ws.get_range("A3:F3"))
    cabecalho(ws.get_range("H3:I3"))

    # Parâmetros centralizados; as fórmulas referenciam I4.
    ws.get_range("H4:I6").values = [
        ["Fator BEN", FATOR_ELETRICIDADE],
        ["Equivalência", "0,086 tep/MWh"],
        ["Base física", "1 kWh = 860 kcal"],
    ]
    corpo(ws.get_range("H4:I6"))
    ws.get_range("I4").format.number_format = "0.000"

    data_start = 4
    data_end = data_start + len(DADOS) - 1
    for idx, d in enumerate(DADOS, start=data_start):
        source_row = idx
        ws.get_range(f"A{idx}").formulas = [[f"=DADOS_ORIGINAIS!A{source_row}"]]
        ws.get_range(f"B{idx}").formulas = [[f"=DADOS_ORIGINAIS!B{source_row}"]]
        ws.get_range(f"C{idx}").formulas = [["=$I$4"]]
        ws.get_range(f"D{idx}").formulas = [[f"=B{idx}*C{idx}"]]
        ws.get_range(f"E{idx}").values = [["EPE — Manual Metodológico do BEN (2022), equivalência elétrica de 860 kcal/kWh"]]
        ws.get_range(f"F{idx}").values = [["Conversão energética; não altera a definição física ou contábil da variável original."]]

    corpo(ws.get_range(f"A4:F{data_end}"))
    ws.get_range(f"B4:B{data_end}").format.number_format = "#,##0"
    ws.get_range(f"C4:C{data_end}").format.number_format = "0.000"
    ws.get_range(f"D4:D{data_end}").format.number_format = "#,##0.00"
    ws.get_range(f"A{selected_row}:F{selected_row}").format.fill = COR_VERDE_CLARO
    ws.get_range(f"A{selected_row}:F{selected_row}").format.font = {"name": FONTE, "bold": True}
    largura(ws, {"A": 31, "B": 15, "C": 21, "D": 18, "E": 55, "F": 52, "G": 4, "H": 20, "I": 21})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 4. RASTREABILIDADE
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RASTREABILIDADE")
    titulo(ws, "RASTREABILIDADE DO CASO DE ELETRICIDADE", "I")
    headers = ["Variável", "Tipo de dado", "Ano", "Fonte primária", "Localização exata", "Tratamento", "Resultado em mil tep", "Limitação", "URL"]
    ws.get_range("A3:I3").values = [headers]
    cabecalho(ws.get_range("A3:I3"))

    rast_rows = []
    for i, d in enumerate(DADOS, start=4):
        limitation = (
            "Valor selecionado na dissertação. Não equivale automaticamente ao consumo final total; não inclui compensação GD e inclui 254 GWh de suprimento."
            if d["variavel"] == "Energia Distribuída (A)"
            else "Informação operacional complementar; não utilizada como resultado principal do Produto 10."
        )
        rast_rows.append([
            d["variavel"], "Direto", ANO_BASE,
            "Companhia Energética de Pernambuco — Relatório da Administração 2025",
            d["localizacao"],
            "Conversão GWh → mil tep pelo fator BEN; compatibilidade conceitual avaliada separadamente.",
            f"=CONVERSAO_TEP!D{i}",
            limitation,
            URL_NEO,
        ])
    ws.get_range(f"A4:I{data_end}").values = rast_rows
    # Reaplicar fórmulas à coluna G porque values trata strings '=' como texto.
    for i in range(4, data_end + 1):
        ws.get_range(f"G{i}").formulas = [[f"=CONVERSAO_TEP!D{i}"]]

    corpo(ws.get_range(f"A4:I{data_end}"))
    ws.get_range(f"C4:C{data_end}").format.number_format = "0"
    ws.get_range(f"G4:G{data_end}").format.number_format = "#,##0.00"
    ws.get_range(f"A{selected_row}:I{selected_row}").format.fill = COR_VERDE_CLARO
    ws.get_range(f"A{selected_row}:I{selected_row}").format.font = {"name": FONTE, "bold": True}
    largura(ws, {"A": 30, "B": 13, "C": 9, "D": 48, "E": 46, "F": 54, "G": 20, "H": 65, "I": 61})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 5. REFERENCIAS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("REFERENCIAS")
    titulo(ws, "REFERÊNCIAS — PRODUTO 10", "D")
    headers = ["Referência", "Uso no Produto 10", "URL", "Status"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))
    refs = [
        [
            "COMPANHIA ENERGÉTICA DE PERNAMBUCO. Relatório da Administração 2025. Recife: Neoenergia Pernambuco, 2026. Acesso em: 21 nov. 2026.",
            "Fonte primária dos valores operacionais e da variável Energia Distribuída utilizada na dissertação.",
            URL_NEO,
            "BASE DO RESULTADO",
        ],
        [
            "EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, jun. 2022. (NT-EPE-DEA-SEE 005/2021). Acesso em: 19 nov. 2026.",
            "Referência metodológica para definição das variáveis e conversão da eletricidade por 860 kcal/kWh.",
            URL_BEN_MANUAL,
            "BASE METODOLÓGICA",
        ],
        [
            "EPE. Empresa de Pesquisa Energética. Anuário Estatístico de Energia Elétrica 2026: ano base 2025. Rio de Janeiro: EPE, 2026c.",
            "Controle conceitual complementar para consumo de eletricidade da rede por unidade da Federação; não é a fonte do valor 14.540 GWh deste Produto 10.",
            URL_EPE_ANUARIO,
            "CONTROLE COMPLEMENTAR",
        ],
        [
            "ANEEL. Agência Nacional de Energia Elétrica. SAMP — Balanço.",
            "Controle regulatório complementar de energia injetada, mercado e perdas; não é a base do resultado principal.",
            URL_ANEEL_SAMP,
            "CONTROLE COMPLEMENTAR",
        ],
        [
            "ANEEL. Agência Nacional de Energia Elétrica. Resolução Normativa nº 1.003/2022 / PRORET.",
            "Definições regulatórias complementares de energia entregue, injetada e perdas.",
            URL_ANEEL_PRORET,
            "CONTROLE COMPLEMENTAR",
        ],
    ]
    ws.get_range(f"A4:D{3+len(refs)}").values = refs
    corpo(ws.get_range(f"A4:D{3+len(refs)}"))
    ws.get_range("A4:D5").format.fill = COR_VERDE_CLARO
    largura(ws, {"A": 100, "B": 70, "C": 66, "D": 28})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 6. CONFRONTO_EPE_ANEEL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("CONFRONTO_EPE_ANEEL")
    titulo(ws, "VERIFICAÇÃO DE COMPATIBILIDADE CONCEITUAL — CONTROLES COMPLEMENTARES", "H")
    headers = ["Fonte/variável", "Valor 2025 (GWh)", "Natureza", "GD", "Suprimento", "Comparabilidade", "Uso recomendado", "Observação"]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))
    confronto = [
        [
            "Neoenergia — Energia Distribuída (A)", 14540,
            "Mercado cativo + mercado livre + suprimento",
            "Não considera energia de compensação GD", "Inclui 254 GWh",
            "Variável institucional selecionada; não equivale automaticamente ao consumo final total do BEN",
            "DADO DO PRODUTO 10 / Tabela 9",
            "Fonte primária do resultado 1.250,44 mil tep.",
        ],
        [
            "Neoenergia — suprimento a outros agentes", 254,
            "Parcela incluída na Energia Distribuída", "Não se aplica", "Sim",
            "Não corresponde ao consumo dos clientes da distribuidora",
            "Ressalva conceitual",
            "Explicitado na Seção 6.4 da dissertação.",
        ],
        [
            "Energia Distribuída sem suprimento (derivada)", None,
            "14.540 − 254", "Não considera compensação GD", "Não",
            "Controle derivado; não é o valor adotado na Tabela 9",
            "Somente verificação",
            "Não substituir o dado publicado; valor derivado sujeito a diferenças de classificação.",
        ],
        [
            "Neoenergia — Energia Distribuída Total", 16311,
            "Cativo + livre + GD", "Inclui GD", "Inclui suprimento",
            "Não é equivalente à Energia Distribuída (A) nem ao consumo final total estadual",
            "Indicador complementar",
            "Não utilizado como resultado principal.",
        ],
        [
            "Neoenergia — Energia Injetada Total", 20000,
            "Energia injetada no sistema", "Inclui GD", "Não é consumo final",
            "Não comparável ao consumo final",
            "Somente lado da oferta/rede",
            "Indicador complementar para o Produto 14.",
        ],
        [
            "Neoenergia — Energia Perdida", 3261,
            "Perdas de distribuição", "Relacionada ao balanço da rede", "Não",
            "Não integra consumo final",
            "Componente de perdas",
            "Indicador complementar para o Produto 14.",
        ],
        [
            "EPE — conceito de consumo por UF", None,
            "Consumo de eletricidade da rede por UF",
            "Exclui autoconsumo de MMGD", "Não se aplica",
            "Referência conceitual complementar",
            "Verificação de conceito; não é fonte do valor 14.540 GWh",
            "Usado para distinguir consumo da rede de outras parcelas.",
        ],
        [
            "ANEEL — SAMP Balanço", None,
            "Energia injetada, mercado e perdas declarados pelas distribuidoras",
            "Conforme regras regulatórias", "Pode incluir fluxos entre agentes",
            "Controle regulatório",
            "Verificação complementar",
            "Não substitui a fonte primária do caso selecionado.",
        ],
    ]
    ws.get_range("A4:H11").values = confronto
    # Fórmula para o controle derivado 14.540 - 254.
    ws.get_range("B6").formulas = [["=B4-B5"]]
    corpo(ws.get_range("A4:H11"))
    ws.get_range("B4:B11").format.number_format = "#,##0"
    ws.get_range("A4:H4").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:H4").format.font = {"name": FONTE, "bold": True}

    # Decisão metodológica final.
    ws.merge_cells("A14:H14")
    ws.get_range("A14").values = [["DECISÃO METODOLÓGICA DO PRODUTO 10"]]
    ws.get_range("A14:H14").format = {
        "fill": COR_DOURADO,
        "font": {"name": FONTE, "bold": True},
        "horizontal_alignment": "center",
    }
    decision = [
        ["Variável principal", "Energia Distribuída (A) — 14.540 GWh em 2025"],
        ["Fonte principal", "Companhia Energética de Pernambuco — Relatório da Administração 2025"],
        ["Referência metodológica", "EPE — Manual Metodológico do BEN (2022)"],
        ["Resultado energético", "1.250,44 mil tep"],
        ["Interpretação", "Equivalência energética do dado da distribuidora; não denominar consumo final total estadual."],
    ]
    ws.get_range("A15:B19").values = decision
    corpo(ws.get_range("A15:B19"))
    ws.get_range("A15:A19").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
    }
    largura(ws, {"A": 37, "B": 20, "C": 38, "D": 31, "E": 28, "F": 48, "G": 40, "H": 54})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 7. DECISAO_FINAL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DECISAO_FINAL")
    titulo(ws, "RESULTADO UTILIZADO NA DISSERTAÇÃO — PRODUTO 10", "D")
    headers = ["Item", "Decisão", "Justificativa", "Uso na dissertação"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))
    decisoes = [
        [
            "Dado selecionado",
            "Energia Distribuída (A) = 14.540 GWh em 2025",
            "Valor diretamente publicado pela Companhia Energética de Pernambuco / Neoenergia Pernambuco.",
            "Caso de eletricidade da Tabela 8 e dado de origem da Tabela 9.",
        ],
        [
            "Conversão energética",
            "14.540 GWh × 0,086 mil tep/GWh = 1.250,44 mil tep",
            "Equivalência elétrica de 860 kcal/kWh adotada pelo BEN.",
            "Resultado da Tabela 9.",
        ],
        [
            "Interpretação",
            "Não classificar como consumo final total de eletricidade de Pernambuco",
            "O escopo operacional da distribuidora não corresponde automaticamente à definição completa do balanço estadual.",
            "Ressalva textual da Seção 6.4.",
        ],
        [
            "Geração distribuída",
            "Registrar que a Energia Distribuída não inclui a energia de compensação da GD",
            "Diferença conceitual relevante para a composição do consumo elétrico.",
            "Ressalva textual da Seção 6.4.",
        ],
        [
            "Suprimento",
            "Registrar que 254 GWh correspondem a suprimento a outros agentes",
            "Essa parcela está incluída na Energia Distribuída, mas não corresponde ao consumo dos clientes da distribuidora.",
            "Ressalva textual da Seção 6.4.",
        ],
        [
            "Energia Distribuída Total = 16.311 GWh",
            "Não utilizar como resultado principal do caso",
            "Inclui GD e possui abrangência operacional diferente da variável selecionada.",
            "Indicador complementar somente.",
        ],
        [
            "Energia Injetada Total = 20.000 GWh",
            "Não utilizar como consumo",
            "Representa energia injetada no sistema; pertence ao lado da oferta/rede.",
            "Indicador complementar, relevante ao Produto 14.",
        ],
        [
            "Fonte do valor",
            "Companhia Energética de Pernambuco — Relatório da Administração 2025",
            "Fonte primária e rastreável.",
            "Citação do dado.",
        ],
        [
            "Referência metodológica",
            "EPE — Manual Metodológico do BEN (2022)",
            "Define estrutura conceitual e conversão energética.",
            "Compatibilização e conversão.",
        ],
        [
            "Conclusão",
            "Caso encerrado como obtenção direta + conversão + verificação de compatibilidade conceitual",
            "O objetivo é demonstrar a metodologia sobre um dado real, não produzir uma célula definitiva do BEPE.",
            "Seção 6.4.",
        ],
    ]
    ws.get_range("A4:D13").values = decisoes
    corpo(ws.get_range("A4:D13"))
    ws.get_range("A4:D5").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:D5").format.font = {"name": FONTE, "bold": True}

    # Bloco KPI.
    ws.merge_cells("F3:H3")
    ws.get_range("F3").values = [["RESULTADO-CHAVE"]]
    ws.get_range("F3:H3").format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO},
        "horizontal_alignment": "center",
    }
    ws.get_range("F4:G7").values = [
        ["Variável", "Energia Distribuída (A)"],
        ["Valor", "14.540 GWh"],
        ["Fator", "0,086 mil tep/GWh"],
        ["Resultado", "1.250,44 mil tep"],
    ]
    corpo(ws.get_range("F4:G7"))
    ws.get_range("F4:F7").format = {"fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ws.get_range("G7").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True, "size": 12}, "horizontal_alignment": "center"}

    largura(ws, {"A": 30, "B": 49, "C": 63, "D": 46, "E": 4, "F": 18, "G": 28, "H": 4})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 10 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_10_Aplicacao_Eletricidade_PE_2025.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
