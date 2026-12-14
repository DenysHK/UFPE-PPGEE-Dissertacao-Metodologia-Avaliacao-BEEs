#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 12 — Aplicação da metodologia: etanol em Pernambuco (safra 2025/26)
===========================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Função deste produto
--------------------
Demonstrar um caso em que:
    1. os dados estão disponíveis separadamente para etanol anidro e hidratado;
    2. os produtos exigem fatores de equivalência energética distintos;
    3. o período do dado é uma SAFRA (2025/26), e não o ano civil de 2025;
    4. a compatibilidade temporal deve ser verificada antes de qualquer uso no
       balanço energético estadual.

Dados utilizados na dissertação
--------------------------------
Fonte: Vidal (2026), com base em dados da Conab.

Safra 2025/26 — Pernambuco:
    - Etanol anidro:    117.412 mil litros = 117.412 m³
    - Etanol hidratado: 248.562 mil litros = 248.562 m³

Os volumes correspondem à estimativa da Conab de abril de 2026 e incluem
etanol de milho.

Fatores de equivalência energética do BEN:
    - Anidro:    0,534 tep/m³
    - Hidratado: 0,510 tep/m³

Conversões:
    - Anidro:    117.412 × 0,534 = 62.698,008 tep = 62,70 mil tep
    - Hidratado: 248.562 × 0,510 = 126.766,620 tep = 126,77 mil tep
    - Total:     189,46 mil tep

Interpretação
-------------
O total de 189,46 mil tep é apenas o resultado da conversão energética dos
dados disponíveis para a safra 2025/26. Ele NÃO deve ser utilizado diretamente
como produção do ano civil de 2025.

Para um balanço anual, a fonte preferencial é a produção por unidade da
Federação no ano civil, publicada pela ANP. Os dados de safra são mantidos
neste produto para demonstrar a verificação de compatibilidade temporal.

Dependências:
    artifact_tool

Uso:
    python Produto_12.py
    python Produto_12.py --output Produto_12_Aplicacao_Etanol_PE_Safra_2025_26.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados e parâmetros
# ---------------------------------------------------------------------------

PERIODO = "Safra 2025/26"
ANIDRO_MIL_L = 117_412
HIDRATADO_MIL_L = 248_562

# 1 mil litros = 1 m³ numericamente.
LITROS_POR_M3 = 1_000
LITROS_POR_MIL_L = 1_000

FATOR_ANIDRO = 0.534      # tep/m³
FATOR_HIDRATADO = 0.510   # tep/m³

URL_VIDAL = "https://www.bnb.gov.br/revista/cse/article/view/3386"
URL_EPE = (
    "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/"
    "PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"
)
URL_ANP = (
    "https://www.gov.br/anp/pt-br/centrais-de-conteudo/publicacoes/"
    "anuario-estatistico/anuario-estatistico-brasileiro-do-petroleo-gas-natural-e-biocombustiveis-2026"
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
    titulo(ws, "PRODUTO 12 — APLICAÇÃO DA METODOLOGIA: ETANOL EM PERNAMBUCO (SAFRA 2025/26)", "B")
    leia = [
        ["Objetivo", "Demonstrar a separação entre etanol anidro e hidratado, a conversão energética por fatores específicos e a verificação da compatibilidade temporal do dado."],
        ["Escopo", "Caso demonstrativo dos Produtos 10–13. Não corresponde ao valor anual definitivo do BEPE."],
        ["Fonte dos volumes", "Vidal (2026), com base em dados da Conab."],
        ["Caracterização da fonte", "Os volumes correspondem à estimativa da Conab de abril de 2026 e incluem etanol de milho."],
        ["Período", "Safra 2025/26 — não equivalente ao ano civil de 2025."],
        ["Etanol anidro", "117.412 mil L = 117.412 m³."],
        ["Etanol hidratado", "248.562 mil L = 248.562 m³."],
        ["Fatores BEN", "Anidro: 0,534 tep/m³; hidratado: 0,510 tep/m³."],
        ["Resultado — anidro", "62,70 mil tep."],
        ["Resultado — hidratado", "126,77 mil tep."],
        ["Resultado total", "189,46 mil tep — apenas como soma das conversões da safra 2025/26."],
        ["Compatibilidade temporal", "Os valores de safra não podem ser inseridos diretamente como produção do ano civil de 2025."],
        ["Fonte preferencial para balanço anual", "Produção por unidade da Federação no ano civil, publicada pela ANP."],
        ["Regra metodológica demonstrada", "A existência de um dado não garante sua incorporação direta ao balanço: produto, unidade, conceito, abrangência e período devem ser compatíveis."],
        ["Relação com a dissertação", "Caso de etanol da Tabela 8; resultado de 189,46 mil tep na Tabela 9 e discussão da Seção 6.4."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    largura(ws, {"A": 34, "B": 110})
    ws.freeze_panes.freeze_rows(2)

    # ------------------------------------------------------------------
    # 2. DADOS_ORIGINAIS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DADOS_ORIGINAIS")
    titulo(ws, "VOLUMES DE ETANOL — PERNAMBUCO, SAFRA 2025/26", "H")
    headers = [
        "Produto", "Valor publicado", "Unidade publicada", "Volume (m³)",
        "Período", "Fonte", "Observação", "Status metodológico"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    ws.get_range("A4:C5").values = [
        ["Etanol anidro", ANIDRO_MIL_L, "mil litros"],
        ["Etanol hidratado", HIDRATADO_MIL_L, "mil litros"],
    ]
    # Conversão explícita de mil litros para m³.
    ws.get_range("D4").formulas = [["=B4*$K$4/$K$5"]]
    ws.get_range("D5").formulas = [["=B5*$K$4/$K$5"]]
    ws.get_range("E4:E5").values = [[PERIODO], [PERIODO]]
    ws.get_range("F4:F5").values = [
        ["Vidal (2026), com base em dados da Conab"],
        ["Vidal (2026), com base em dados da Conab"],
    ]
    ws.get_range("G4:G5").values = [
        ["Estimativa Conab de abril de 2026; inclui etanol de milho."],
        ["Estimativa Conab de abril de 2026; inclui etanol de milho."],
    ]
    ws.get_range("H4:H5").values = [
        ["Dado publicado para safra; não equivalente ao ano civil."],
        ["Dado publicado para safra; não equivalente ao ano civil."],
    ]

    # Total derivado — não tratado como um terceiro dado publicado.
    ws.get_range("A7:H7").values = [[
        "Etanol total — DERIVADO",
        None,
        "mil litros",
        None,
        PERIODO,
        "Derivado dos dois volumes acima",
        "Soma calculada de anidro + hidratado; não é um terceiro dado de entrada.",
        "Resultado auxiliar",
    ]]
    ws.get_range("B7").formulas = [["=SUM(B4:B5)"]]
    ws.get_range("D7").formulas = [["=SUM(D4:D5)"]]

    # Parâmetros de unidade.
    ws.get_range("J3:K3").values = [["Parâmetro", "Valor"]]
    cabecalho(ws.get_range("J3:K3"))
    ws.get_range("J4:K5").values = [
        ["litros por mil L", LITROS_POR_MIL_L],
        ["litros por m³", LITROS_POR_M3],
    ]
    corpo(ws.get_range("J4:K5"))

    corpo(ws.get_range("A4:H7"))
    ws.get_range("A4:H5").format.fill = COR_VERDE_CLARO
    ws.get_range("A7:H7").format.fill = COR_DOURADO
    ws.get_range("B4:B7").format.number_format = "#,##0"
    ws.get_range("D4:D7").format.number_format = "#,##0"
    ws.get_range("K4:K5").format.number_format = "#,##0"
    largura(ws, {"A": 30, "B": 17, "C": 18, "D": 17, "E": 18, "F": 42, "G": 52, "H": 42, "I": 4, "J": 24, "K": 14})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 3. CONVERSAO_TEP
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("CONVERSAO_TEP")
    titulo(ws, "CONVERSÃO ENERGÉTICA SEPARADA — ANIDRO E HIDRATADO", "H")
    headers = [
        "Produto", "Volume (m³)", "Fator BEN (tep/m³)",
        "Energia (tep)", "Energia (mil tep)", "Fonte do fator",
        "Interpretação", "Status"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    # Parâmetros dos fatores.
    ws.get_range("J3:K3").values = [["Parâmetro", "Valor"]]
    cabecalho(ws.get_range("J3:K3"))
    ws.get_range("J4:K5").values = [
        ["Fator anidro (tep/m³)", FATOR_ANIDRO],
        ["Fator hidratado (tep/m³)", FATOR_HIDRATADO],
    ]
    corpo(ws.get_range("J4:K5"))
    ws.get_range("K4:K5").format.number_format = "0.000"

    ws.get_range("A4:A5").values = [["Etanol anidro"], ["Etanol hidratado"]]
    ws.get_range("B4").formulas = [["=DADOS_ORIGINAIS!D4"]]
    ws.get_range("B5").formulas = [["=DADOS_ORIGINAIS!D5"]]
    ws.get_range("C4").formulas = [["=$K$4"]]
    ws.get_range("C5").formulas = [["=$K$5"]]
    ws.get_range("D4").formulas = [["=B4*C4"]]
    ws.get_range("D5").formulas = [["=B5*C5"]]
    ws.get_range("E4").formulas = [["=D4/1000"]]
    ws.get_range("E5").formulas = [["=D5/1000"]]
    ws.get_range("F4:F5").values = [
        ["EPE — Balanço Energético Nacional: Manual Metodológico, 2. ed., 2022"],
        ["EPE — Balanço Energético Nacional: Manual Metodológico, 2. ed., 2022"],
    ]
    ws.get_range("G4:G5").values = [
        ["Conversão do anidro separadamente, preservando seu fator específico."],
        ["Conversão do hidratado separadamente, preservando seu fator específico."],
    ]
    ws.get_range("H4:H5").values = [
        ["RESULTADO: 62,70 mil tep"],
        ["RESULTADO: 126,77 mil tep"],
    ]

    # Total calculado somente após as conversões específicas.
    ws.get_range("A7:H7").values = [[
        "TOTAL ENERGÉTICO DA SAFRA",
        None, None, None, None,
        "Soma das conversões de anidro e hidratado",
        "Resultado demonstrativo da safra 2025/26; não equivale à produção anual de 2025.",
        "RESULTADO: 189,46 mil tep",
    ]]
    ws.get_range("B7").formulas = [["=SUM(B4:B5)"]]
    ws.get_range("D7").formulas = [["=SUM(D4:D5)"]]
    ws.get_range("E7").formulas = [["=SUM(E4:E5)"]]

    corpo(ws.get_range("A4:H7"))
    ws.get_range("A4:H5").format.fill = COR_VERDE_CLARO
    ws.get_range("A7:H7").format.fill = COR_DOURADO
    ws.get_range("A7:H7").format.font = {"name": FONTE, "bold": True}
    ws.get_range("B4:B7").format.number_format = "#,##0"
    ws.get_range("C4:C5").format.number_format = "0.000"
    ws.get_range("D4:D7").format.number_format = "#,##0.000"
    ws.get_range("E4:E7").format.number_format = "#,##0.00"
    largura(ws, {"A": 32, "B": 16, "C": 21, "D": 18, "E": 20, "F": 62, "G": 68, "H": 31, "I": 4, "J": 27, "K": 15})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 4. COMPATIBILIDADE_TEMPORAL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("COMPATIBILIDADE_TEMPORAL")
    titulo(ws, "VERIFICAÇÃO DE COMPATIBILIDADE TEMPORAL — SAFRA × ANO CIVIL", "D")
    headers = ["Questão", "Constatação", "Implicação", "Decisão metodológica"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))
    rows = [
        [
            "Período de referência",
            "Os volumes utilizados correspondem à safra 2025/26.",
            "Um balanço energético estadual anual é organizado por ano civil.",
            "Não inserir os volumes da safra diretamente como produção anual de 2025.",
        ],
        [
            "Data e natureza da estimativa",
            "Os volumes correspondem à estimativa da Conab de abril de 2026 e incluem etanol de milho.",
            "O dado deve ser interpretado exatamente segundo a abrangência da fonte.",
            "Registrar a hipótese e evitar reclassificação silenciosa como dado anual definitivo.",
        ],
        [
            "Fonte preferencial para ano civil",
            "A ANP publica produção de etanol por unidade da Federação no ano civil.",
            "É a referência preferencial quando se pretende preencher a produção anual estadual.",
            "Usar a ANP no balanço anual; manter Vidal/Conab neste produto como demonstração metodológica.",
        ],
        [
            "Separação por produto",
            "Anidro e hidratado possuem fatores BEN distintos.",
            "A agregação física antes da conversão produziria resultado conceitualmente inadequado.",
            "Converter cada produto separadamente e somar somente após a conversão para tep.",
        ],
        [
            "Uso do total de 189,46 mil tep",
            "É a soma das equivalências energéticas da safra 2025/26.",
            "Não é, por si só, a produção energética anual de Pernambuco em 2025.",
            "Usar apenas como resultado demonstrativo da aplicação.",
        ],
    ]
    ws.get_range("A4:D8").values = rows
    corpo(ws.get_range("A4:D8"))
    ws.get_range("A4:D8").format.fill = COR_VERDE_CLARO
    largura(ws, {"A": 32, "B": 59, "C": 61, "D": 65})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 5. RASTREABILIDADE
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RASTREABILIDADE")
    titulo(ws, "RASTREABILIDADE DO PRODUTO 12", "I")
    headers = ["Etapa", "Entrada", "Fonte", "Tratamento", "Saída", "Unidade", "Classificação", "Limitação", "URL"]
    ws.get_range("A3:I3").values = [headers]
    cabecalho(ws.get_range("A3:I3"))

    rows = [
        [
            "Obtenção — anidro",
            "117.412 mil litros",
            "Vidal (2026), com base em dados da Conab",
            "Conversão de mil litros para m³; 1 mil L = 1 m³ numericamente",
            None,
            "m³",
            "Dado publicado para safra",
            "Safra 2025/26; estimativa Conab de abril de 2026; inclui etanol de milho.",
            URL_VIDAL,
        ],
        [
            "Obtenção — hidratado",
            "248.562 mil litros",
            "Vidal (2026), com base em dados da Conab",
            "Conversão de mil litros para m³; 1 mil L = 1 m³ numericamente",
            None,
            "m³",
            "Dado publicado para safra",
            "Safra 2025/26; estimativa Conab de abril de 2026; inclui etanol de milho.",
            URL_VIDAL,
        ],
        [
            "Conversão — anidro",
            "117.412 m³",
            "EPE — Manual Metodológico do BEN (2022)",
            "Multiplicação por 0,534 tep/m³",
            None,
            "mil tep",
            "Conversão energética",
            "Mantém a limitação temporal do dado de origem.",
            URL_EPE,
        ],
        [
            "Conversão — hidratado",
            "248.562 m³",
            "EPE — Manual Metodológico do BEN (2022)",
            "Multiplicação por 0,510 tep/m³",
            None,
            "mil tep",
            "Conversão energética",
            "Mantém a limitação temporal do dado de origem.",
            URL_EPE,
        ],
        [
            "Total demonstrativo",
            "Anidro + hidratado após conversão",
            "Cálculo do Produto 12",
            "Soma das equivalências energéticas",
            None,
            "mil tep",
            "Resultado demonstrativo",
            "Não utilizar diretamente como produção anual de 2025.",
            "",
        ],
        [
            "Referência para ano civil",
            "Produção anual por UF",
            "ANP — Anuário Estatístico 2026",
            "Fonte preferencial para compatibilização com ano civil",
            None,
            "—",
            "Controle temporal",
            "Não utilizada como dado de entrada neste Produto 12.",
            URL_ANP,
        ],
    ]
    ws.get_range("A4:I9").values = rows
    ws.get_range("E4").formulas = [["=DADOS_ORIGINAIS!D4"]]
    ws.get_range("E5").formulas = [["=DADOS_ORIGINAIS!D5"]]
    ws.get_range("E6").formulas = [["=CONVERSAO_TEP!E4"]]
    ws.get_range("E7").formulas = [["=CONVERSAO_TEP!E5"]]
    ws.get_range("E8").formulas = [["=CONVERSAO_TEP!E7"]]

    corpo(ws.get_range("A4:I9"))
    ws.get_range("E4:E5").format.number_format = "#,##0"
    ws.get_range("E6:E8").format.number_format = "#,##0.00"
    largura(ws, {"A": 26, "B": 36, "C": 48, "D": 57, "E": 18, "F": 13, "G": 27, "H": 68, "I": 66})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 6. DECISAO_FINAL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DECISAO_FINAL")
    titulo(ws, "RESULTADO UTILIZADO NA DISSERTAÇÃO — PRODUTO 12", "G")
    headers = ["Item", "Decisão", "Justificativa", "Uso na dissertação"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))

    decisoes = [
        [
            "Etanol anidro",
            "117.412 mil L na safra 2025/26",
            "Volume apresentado por Vidal (2026), com base em dados da Conab.",
            "Dado de origem da Tabela 9.",
        ],
        [
            "Etanol hidratado",
            "248.562 mil L na safra 2025/26",
            "Volume apresentado por Vidal (2026), com base em dados da Conab.",
            "Dado de origem da Tabela 9.",
        ],
        [
            "Conversão — anidro",
            "Aplicar 0,534 tep/m³",
            "Fator específico do BEN para etanol anidro.",
            "Resultado: 62,70 mil tep.",
        ],
        [
            "Conversão — hidratado",
            "Aplicar 0,510 tep/m³",
            "Fator específico do BEN para etanol hidratado.",
            "Resultado: 126,77 mil tep.",
        ],
        [
            "Resultado energético total",
            "189,46 mil tep",
            "Soma realizada somente após as conversões separadas dos dois produtos.",
            "Resultado apresentado na Tabela 9.",
        ],
        [
            "Compatibilidade temporal",
            "Não utilizar diretamente como produção anual de 2025",
            "O dado corresponde à safra 2025/26, e não ao ano civil.",
            "Ressalva da Seção 6.4.",
        ],
        [
            "Caracterização da estimativa",
            "Registrar estimativa Conab de abril de 2026 e inclusão de etanol de milho",
            "Preserva a abrangência e a hipótese da fonte efetivamente usada.",
            "Rastreabilidade metodológica.",
        ],
        [
            "Fonte preferencial para balanço anual",
            "Produção por UF no ano civil publicada pela ANP",
            "Compatibilidade temporal com a estrutura anual do balanço.",
            "Orientação metodológica; não substitui os dados demonstrativos deste produto.",
        ],
        [
            "Conclusão",
            "Caso de separação de produtos + conversão específica + verificação temporal",
            "A existência do dado não garante sua utilização direta no balanço.",
            "Demonstra o controle de compatibilidade antes da incorporação.",
        ],
    ]
    ws.get_range("A4:D12").values = decisoes
    corpo(ws.get_range("A4:D12"))
    ws.get_range("A4:D8").format.fill = COR_VERDE_CLARO

    # KPI lateral.
    ws.merge_cells("F3:G3")
    ws.get_range("F3").values = [["RESULTADO-CHAVE"]]
    ws.get_range("F3:G3").format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO},
        "horizontal_alignment": "center",
    }
    ws.get_range("F4:G8").values = [
        ["Anidro", "117.412 mil L → 62,70 mil tep"],
        ["Hidratado", "248.562 mil L → 126,77 mil tep"],
        ["Período", "Safra 2025/26"],
        ["Total", "189,46 mil tep"],
        ["Uso", "Demonstrativo; não é ano civil 2025"],
    ]
    corpo(ws.get_range("F4:G8"))
    ws.get_range("F4:F8").format = {"fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ws.get_range("G7").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True, "size": 12}, "horizontal_alignment": "center"}

    largura(ws, {"A": 31, "B": 57, "C": 61, "D": 46, "E": 4, "F": 18, "G": 36})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 7. REFERENCIAS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("REFERENCIAS")
    titulo(ws, "REFERÊNCIAS — PRODUTO 12", "D")
    headers = ["Referência", "Uso no Produto 12", "URL", "Status"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))

    refs = [
        [
            "VIDAL, Maria de Fátima. Etanol. Caderno Setorial ETENE, Fortaleza, ano 10, n. 429, maio 2026. Acesso em: 21 nov. 2026.",
            "Fonte dos volumes de etanol anidro e hidratado da safra 2025/26; a publicação apresenta dados da Conab.",
            URL_VIDAL,
            "BASE DOS VOLUMES",
        ],
        [
            "EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, jun. 2022. (NT-EPE-DEA-SEE 005/2021). Acesso em: 19 nov. 2026.",
            "Fonte dos fatores de equivalência: 0,534 tep/m³ para anidro e 0,510 tep/m³ para hidratado.",
            URL_EPE,
            "BASE METODOLÓGICA",
        ],
        [
            "ANP. Agência Nacional do Petróleo, Gás Natural e Biocombustíveis. Anuário Estatístico Brasileiro do Petróleo, Gás Natural e Biocombustíveis 2026.",
            "Referência preferencial para produção estadual de etanol no ano civil; controle de compatibilidade temporal. Não é a fonte dos volumes utilizados neste Produto 12.",
            URL_ANP,
            "CONTROLE TEMPORAL",
        ],
    ]
    ws.get_range("A4:D6").values = refs
    corpo(ws.get_range("A4:D6"))
    ws.get_range("A4:D5").format.fill = COR_VERDE_CLARO
    largura(ws, {"A": 108, "B": 72, "C": 69, "D": 27})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 12 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_12_Aplicacao_Etanol_PE_Safra_2025_26.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
