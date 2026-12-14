#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 11 — Aplicação da metodologia: óleo diesel em Pernambuco (2025)
========================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Função deste produto
--------------------
Demonstrar um caso em que a informação estadual está diretamente disponível
em fonte institucional e, portanto, não requer estimação estatística.

Etapas:
    1. obtenção direta do dado estadual;
    2. registro da origem e da abrangência;
    3. conversão para unidade energética compatível com o BEN;
    4. explicitação da interpretação e das limitações do resultado.

Resultado utilizado na dissertação
----------------------------------
Vendas de óleo diesel pelas distribuidoras com destino a Pernambuco em 2025:
    1.625.604 m³

Fator de equivalência energética do BEN:
    0,848 tep/m³

Conversão:
    1.625.604 m³ × 0,848 tep/m³
    = 1.378.512,192 tep
    = 1.378,51 mil tep

Interpretação
-------------
O resultado representa a equivalência energética das vendas registradas pela
ANP. Não deve ser interpretado, isoladamente, como o consumo final total de
óleo diesel de Pernambuco, pois a composição do balanço energético inclui
outras parcelas e ajustes.

Fontes principais
-----------------
- ANP (2026): Tabela 3.3 — vendas de óleo diesel por UF, 2016–2025.
- EPE (2022): Balanço Energético Nacional — Manual Metodológico.

Dependências:
    artifact_tool

Uso:
    python Produto_11.py
    python Produto_11.py --output Produto_11_Aplicacao_Oleo_Diesel_PE_2025.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados de entrada
# ---------------------------------------------------------------------------

ANO_BASE = 2025
VOLUME_M3 = 1_625_604
FATOR_TEP_M3 = 0.848

URL_ANP = (
    "https://www.gov.br/anp/pt-br/centrais-de-conteudo/publicacoes/"
    "anuario-estatistico/arquivos-anuario-estatistico-2026/secao-3/t3-3.xls"
)
URL_EPE = (
    "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/"
    "PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"
)

# ---------------------------------------------------------------------------
# Identidade visual
# ---------------------------------------------------------------------------

COR_VERDE = "#4F6228"
COR_VERDE_CLARO = "#EAF0E1"
COR_DOURADO = "#DDD9C4"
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
    titulo(ws, "PRODUTO 11 — APLICAÇÃO DA METODOLOGIA: ÓLEO DIESEL EM PERNAMBUCO (2025)", "B")
    leia = [
        ["Objetivo", "Demonstrar um caso em que o dado estadual está diretamente disponível e requer apenas obtenção, rastreabilidade, verificação de abrangência e conversão energética."],
        ["Escopo", "Caso demonstrativo dos Produtos 10–13. Não corresponde à elaboração parcial nem completa do BEPE."],
        ["Fonte estatística", "ANP — Tabela 3.3 do Anuário Estatístico Brasileiro do Petróleo, Gás Natural e Biocombustíveis 2026."],
        ["Ano-base", ANO_BASE],
        ["Dado de origem", "Vendas de óleo diesel pelas distribuidoras com destino a Pernambuco: 1.625.604 m³."],
        ["Unidade original", "m³"],
        ["Fator BEN", "0,848 tep/m³"],
        ["Resultado utilizado na dissertação", "1.378,51 mil tep."],
        ["Tratamento metodológico", "Dado direto + conversão para unidade energética. Não há estimação estatística neste caso."],
        ["Interpretação", "O resultado representa a equivalência energética das vendas registradas pela ANP."],
        ["Limitação", "O volume vendido pelas distribuidoras não deve ser interpretado, isoladamente, como o consumo final total de óleo diesel do Estado; a composição do BEN envolve outras parcelas e ajustes."],
        ["Regra metodológica demonstrada", "Quando o dado está diretamente disponível e é compatível com o objetivo do caso, deve-se priorizar sua utilização antes de qualquer procedimento de estimação."],
        ["Relação com a dissertação", "Caso de óleo diesel da Tabela 8; resultado de 1.378,51 mil tep apresentado na Tabela 9 e discutido na Seção 6.4."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    largura(ws, {"A": 31, "B": 108})
    ws.freeze_panes.freeze_rows(2)

    # ------------------------------------------------------------------
    # 2. DADOS_ORIGINAIS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DADOS_ORIGINAIS")
    titulo(ws, "DADO ESTADUAL DIRETAMENTE DISPONÍVEL — ÓLEO DIESEL", "H")
    headers = [
        "Variável", "Valor 2025", "Unidade", "Abrangência",
        "Fonte principal", "Localização", "URL", "Classificação metodológica"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))
    ws.get_range("A4:H4").values = [[
        "Vendas de óleo diesel em Pernambuco",
        VOLUME_M3,
        "m³",
        "Pernambuco — vendas pelas distribuidoras com destino à UF",
        "ANP — Anuário Estatístico 2026, Tabela 3.3",
        "Seção 3 — Comercialização; Tabela 3.3 — vendas por grandes regiões e unidades da Federação, 2016–2025",
        URL_ANP,
        "Dado direto; não requer estimação estatística",
    ]]
    corpo(ws.get_range("A4:H4"))
    ws.get_range("A4:H4").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:H4").format.font = {"name": FONTE, "bold": True}
    ws.get_range("B4").format.number_format = "#,##0"
    largura(ws, {"A": 36, "B": 16, "C": 11, "D": 44, "E": 48, "F": 62, "G": 66, "H": 42})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 3. CONVERSAO_TEP
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("CONVERSAO_TEP")
    titulo(ws, "CONVERSÃO ENERGÉTICA — VENDAS DE ÓLEO DIESEL", "H")
    headers = [
        "Variável", "Valor (m³)", "Fator (tep/m³)",
        "Resultado (tep)", "Resultado (mil tep)",
        "Fonte do fator", "Interpretação", "Status"
    ]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    # Parâmetros em células dedicadas; os resultados são fórmulas.
    ws.get_range("J3:K3").values = [["Parâmetro", "Valor"]]
    cabecalho(ws.get_range("J3:K3"))
    ws.get_range("J4:K5").values = [
        ["Volume ANP 2025 (m³)", VOLUME_M3],
        ["Fator BEN (tep/m³)", FATOR_TEP_M3],
    ]
    corpo(ws.get_range("J4:K5"))
    ws.get_range("K4").format.number_format = "#,##0"
    ws.get_range("K5").format.number_format = "0.000"

    ws.get_range("A4").values = [["Vendas de óleo diesel em Pernambuco"]]
    ws.get_range("B4").formulas = [["=$K$4"]]
    ws.get_range("C4").formulas = [["=$K$5"]]
    ws.get_range("D4").formulas = [["=B4*C4"]]
    ws.get_range("E4").formulas = [["=D4/1000"]]
    ws.get_range("F4:H4").values = [[
        "EPE — Balanço Energético Nacional: Manual Metodológico, 2. ed., 2022",
        "Equivalência energética das vendas registradas pela ANP; a conversão não altera a natureza comercial do dado de origem.",
        "RESULTADO UTILIZADO NA DISSERTAÇÃO",
    ]]
    corpo(ws.get_range("A4:H4"))
    ws.get_range("A4:H4").format.fill = COR_VERDE_CLARO
    ws.get_range("A4:H4").format.font = {"name": FONTE, "bold": True}
    ws.get_range("B4").format.number_format = "#,##0"
    ws.get_range("C4").format.number_format = "0.000"
    ws.get_range("D4").format.number_format = "#,##0.000"
    ws.get_range("E4").format.number_format = "#,##0.00"
    largura(ws, {"A": 36, "B": 16, "C": 17, "D": 20, "E": 21, "F": 60, "G": 70, "H": 34, "I": 4, "J": 28, "K": 18})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 4. RASTREABILIDADE
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RASTREABILIDADE")
    titulo(ws, "RASTREABILIDADE DO PRODUTO 11", "I")
    headers = ["Etapa", "Entrada", "Fonte", "Tratamento", "Saída", "Unidade", "Classificação", "Limitação", "URL"]
    ws.get_range("A3:I3").values = [headers]
    cabecalho(ws.get_range("A3:I3"))

    rows = [
        [
            "Obtenção do dado",
            "Vendas de óleo diesel em Pernambuco — 2025",
            "ANP — Anuário Estatístico 2026, Tabela 3.3",
            "Seleção da UF Pernambuco e do ano de 2025",
            VOLUME_M3,
            "m³",
            "Dado direto",
            "Representa vendas pelas distribuidoras com destino a Pernambuco; não produção estadual.",
            URL_ANP,
        ],
        [
            "Conversão energética",
            "1.625.604 m³",
            "EPE — Manual Metodológico do BEN (2022)",
            "Multiplicação pelo fator 0,848 tep/m³",
            None,
            "mil tep",
            "Conversão de unidade",
            "A conversão energética não transforma o dado de vendas em consumo final total do Estado.",
            URL_EPE,
        ],
        [
            "Interpretação final",
            "Resultado convertido",
            "ANP (2026) + EPE (2022)",
            "Verificação do significado e da abrangência antes da interpretação",
            None,
            "mil tep",
            "Resultado aplicado",
            "Outras parcelas e ajustes do balanço não estão representados neste caso demonstrativo.",
            "",
        ],
    ]
    ws.get_range("A4:I6").values = rows
    # Fórmulas vinculadas à conversão.
    ws.get_range("E5").formulas = [["=CONVERSAO_TEP!E4"]]
    ws.get_range("E6").formulas = [["=CONVERSAO_TEP!E4"]]
    corpo(ws.get_range("A4:I6"))
    ws.get_range("E4").format.number_format = "#,##0"
    ws.get_range("E5:E6").format.number_format = "#,##0.00"
    largura(ws, {"A": 24, "B": 43, "C": 51, "D": 54, "E": 18, "F": 12, "G": 25, "H": 72, "I": 66})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 5. DECISAO_FINAL
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DECISAO_FINAL")
    titulo(ws, "RESULTADO UTILIZADO NA DISSERTAÇÃO — PRODUTO 11", "G")
    headers = ["Item", "Decisão", "Justificativa", "Uso na dissertação"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))
    decisoes = [
        [
            "Dado selecionado",
            "1.625.604 m³ de óleo diesel vendidos pelas distribuidoras com destino a Pernambuco em 2025",
            "Valor estadual diretamente publicado pela ANP.",
            "Caso de obtenção direta da Tabela 8.",
        ],
        [
            "Conversão",
            "Aplicar 0,848 tep/m³",
            "Fator de equivalência energética do Manual Metodológico do BEN.",
            "Tratamento apresentado na Tabela 9.",
        ],
        [
            "Resultado energético",
            "1.378,51 mil tep",
            "1.625.604 × 0,848 / 1.000.",
            "Resultado apresentado na Tabela 9.",
        ],
        [
            "Classificação metodológica",
            "Dado direto + conversão para unidade energética",
            "Não há necessidade de estimação estatística.",
            "Demonstra a prioridade de utilizar informação diretamente disponível.",
        ],
        [
            "Interpretação",
            "Equivalência energética das vendas registradas pela ANP",
            "A natureza comercial do dado é preservada após a conversão.",
            "Discussão da Seção 6.4.",
        ],
        [
            "Limitação",
            "Não interpretar isoladamente como consumo final total de óleo diesel de Pernambuco",
            "A composição do BEN envolve outras parcelas e ajustes.",
            "Ressalva da Seção 6.4.",
        ],
    ]
    ws.get_range("A4:D9").values = decisoes
    corpo(ws.get_range("A4:D9"))
    ws.get_range("A4:D6").format.fill = COR_VERDE_CLARO

    # KPI lateral
    ws.merge_cells("F3:G3")
    ws.get_range("F3").values = [["RESULTADO-CHAVE"]]
    ws.get_range("F3:G3").format = {
        "fill": COR_VERDE,
        "font": {"name": FONTE, "bold": True, "color": COR_BRANCO},
        "horizontal_alignment": "center",
    }
    ws.get_range("F4:G7").values = [
        ["Volume", "1.625.604 m³"],
        ["Fator", "0,848 tep/m³"],
        ["Tratamento", "Dado direto + conversão"],
        ["Resultado", "1.378,51 mil tep"],
    ]
    corpo(ws.get_range("F4:G7"))
    ws.get_range("F4:F7").format = {"fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ws.get_range("G7").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True, "size": 12}, "horizontal_alignment": "center"}

    largura(ws, {"A": 29, "B": 54, "C": 58, "D": 43, "E": 4, "F": 20, "G": 29})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 6. REFERENCIAS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("REFERENCIAS")
    titulo(ws, "REFERÊNCIAS — PRODUTO 11", "D")
    headers = ["Referência", "Uso no Produto 11", "URL", "Status"]
    ws.get_range("A3:D3").values = [headers]
    cabecalho(ws.get_range("A3:D3"))
    refs = [
        [
            "ANP. Agência Nacional do Petróleo, Gás Natural e Biocombustíveis. Tabela 3.3 — Vendas de óleo diesel, pelas distribuidoras, por grandes regiões e unidades da Federação — 2016–2025. In: Anuário Estatístico Brasileiro do Petróleo, Gás Natural e Biocombustíveis 2026. Brasília, DF: ANP, 2026. Acesso em: 21 nov. 2026.",
            "Fonte do volume de 1.625.604 m³ para Pernambuco em 2025.",
            URL_ANP,
            "BASE DO DADO",
        ],
        [
            "EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, jun. 2022. (NT-EPE-DEA-SEE 005/2021).",
            "Fonte do fator de equivalência energética do óleo diesel: 0,848 tep/m³.",
            URL_EPE,
            "BASE METODOLÓGICA",
        ],
    ]
    ws.get_range("A4:D5").values = refs
    corpo(ws.get_range("A4:D5"))
    ws.get_range("A4:D5").format.fill = COR_VERDE_CLARO
    largura(ws, {"A": 105, "B": 60, "C": 68, "D": 28})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 11 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_11_Aplicacao_Oleo_Diesel_PE_2025.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
