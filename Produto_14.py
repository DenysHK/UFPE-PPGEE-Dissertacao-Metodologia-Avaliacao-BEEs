#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 14 — Balanço de eletricidade de Pernambuco (2021–2025)
================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Finalidade
----------
Aplicar, em um caso estadual completo, a sequência metodológica da dissertação:

1. rastrear os dados e suas fontes;
2. verificar compatibilidade conceitual, temporal e de unidade;
3. formular a relação física do balanço;
4. determinar posto e graus de liberdade das variáveis não medidas;
5. testar uma hipótese de estimação do autoconsumo da MMGD;
6. descartar a estimativa quando ela produz resultado fisicamente impossível;
7. obter limites para a importação líquida;
8. avaliar os métodos temporais por backtesting nas séries de Pernambuco.

Relação do balanço — Equação (17)
---------------------------------
    G + I = C_rede + Cnf + L_dist + A_MMGD + A_APE + L_RB

em que:
    G       = geração de eletricidade em Pernambuco
    I       = importação líquida do SIN
    C_rede  = consumo de eletricidade na rede
    Cnf     = energia não faturada
    L_dist  = perdas da distribuição
    A_MMGD  = autoconsumo da micro e minigeração distribuída
    A_APE   = autoconsumo da autoprodução não transportada pela rede
    L_RB    = perdas da rede básica atribuíveis ao Estado

Resultado estrutural
--------------------
Com somente os dados públicos:
    n_a = 4, posto(R_a) = 1, g = 3.

Com a hipótese H1 de atribuir L_RB ao SIN:
    n_a = 3, posto(R_a) = 1, g = 2.

Os limites H2 e H3 não aumentam o posto. Logo, a importação líquida não é
determinável exatamente e admite apenas limite inferior.

Teste da MMGD
-------------
A geração de MMGD de Pernambuco estimada com o fator de capacidade médio
nacional é inferior à energia que a própria GD injetou na rede em 2023–2025.
O autoconsumo implícito seria negativo; portanto, a estimativa é descartada.

Limite inferior da importação líquida — Equação (18)
-----------------------------------------------------
Com L_RB fora da fronteira estadual, A_APE = 0 e
A_MMGD = Δres = residencial BEN - residencial Anuário:

    I_min = C_rede + Cnf + L_dist + Δres - G

Em 2025:
    I_min = 6.870,39 GWh = 590,85 mil tep
    equivalente a 44,55% do consumo na rede.

Se A_APE atingir a geração a bagaço de 2025:
    I_min = 7.693,52 GWh.

Reconciliação
-------------
Não é aplicada neste caso. O sistema permanece subdeterminado e não há
medições redundantes independentes das mesmas grandezas com incertezas
conhecidas.

Backtesting
-----------
Séries:
    - consumo total
    - consumo residencial
    - consumo industrial
    - consumo comercial
    - geração

Métodos:
    - persistência
    - interpolação linear
    - regressão linear local

Métricas:
    MAE, RMSE, EM e WAPE.

O arquivo XLSX é gerado integralmente por este script, sem edição manual.

Dependências:
    artifact_tool

Uso:
    python Produto_14.py
    python Produto_14.py --output Produto_14_Balanco_Eletricidade_PE.xlsx
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados-fonte incorporados para reprodutibilidade
# ---------------------------------------------------------------------------

ANOS_G = list(range(2004, 2026))
GERACAO_ANUARIO = [
    4871.01, 6475.75, 5513.18, 5251.27, 4896.00, 5456.62, 7336.37, 7702.90,
    8377.00, 9707.58, 12719.88, 11022.62, 10985.33, 11738.80, 10521.35,
    10155.84, 10130.59, 12804.90, 9434.37, 10694.16, 12289.49, 12114.33
]
GERACAO_CAP8 = [
    4871.0083256, 6475.750020457854, 5513.177989604796, 5251.273270033153,
    4895.99713333275, 5456.622138245933, 7336.366086807726, 7702.904959452027,
    8376.998000691561, 9707.57910075862, 12719.87662648266, 11022.61978055436,
    10985.3293485811, 11738.80241918589, 10521.34605116317, 10155.84053999285,
    10130.59047588209, 12804.89812096569, 9434.373533118525, 10694.15946427908,
    12289.48629699233, 12114.33294155342
]

ANOS_CONS = list(range(2011, 2026))
CONSUMO_TOTAL = [
    11290.77, 11831.51, 12972.62, 13561.85, 13978.47, 14013.05, 14100.04,
    14074.85, 14557.11, 14152.88, 15212.01, 15025.14, 15280.07, 15821.73, 15420.79
]
CONSUMO_TOTAL_312 = CONSUMO_TOTAL.copy()
RESIDENCIAL = [
    3932.77, 4028.38, 4563.34, 4758.84, 4840.54, 4851.63, 4849.52, 4932.71,
    5164.20, 5413.29, 5453.53, 5393.73, 5709.28, 5985.07, 5881.18
]
INDUSTRIAL = [
    2989.83, 3150.90, 3451.38, 3641.55, 3824.66, 3865.20, 3746.26, 3656.63,
    3720.77, 3596.00, 3976.23, 3827.84, 3800.53, 3910.32, 3840.46
]
COMERCIAL = [
    2166.19, 2329.61, 2547.77, 2716.52, 2877.05, 2901.95, 2893.04, 2946.82,
    3052.82, 2630.85, 2882.83, 2997.73, 3020.76, 3136.60, 2891.95
]
RESIDENCIAL_BEN = [
    3932.766000000001, 4028.383, 4562.880851055575, 4758.838403137557,
    4840.79469001503, 4852.221542673612, 4868.482177058517, 4993.572323168311,
    5195.698246818028, 5437.831333692221, 5502.043736224276, 5480.236892661714,
    5861.690902751018, 6203.171585927903, 6197.109428409174
]

ANOS_MMGD = list(range(2015, 2026))
CAP_MMGD_BR = [16.51, 72.43, 246.11, 669.59, 2162.12, 4768.26, 8964.77, 17324.65, 26627.26, 36167.80, 45040.03]
CAP_MMGD_PE = [2.24, 3.43, 5.90, 17.43, 55.47, 131.99, 267.21, 534.22, 817.01, 1153.81, 1384.50]
GER_MMGD_BR = [34.94, 104.06, 359.15, 828.28, 2225.67, 5268.76, 9810.10, 18422.91, 30949.78, 42268.08, 54482.60]

# Valores pontuais de 2025 do Capítulo 8
GER_BAGACO_2025 = 823.13097104
GER_SOLAR_2025 = 4308.1859178
GER_TOTAL_CAP8_2025 = 12114.3329416
CAP_MMGD_PE_2025_CAP8 = 1384.50121
CAP_APE_CENTRAL_2025 = 709.024

# Neoenergia — 2021 a 2025
ANOS_BAL = [2021, 2022, 2023, 2024, 2025]
ENERGIA_DISTRIBUIDA_A = [14607, 14246, 14368, 14888, 14540]
PERDIDA_B = [3045, 2835, 2996, 3277, 3261]
NAO_FATURADO_C = [-25, 53, 39, -24, -13]
SIN_ISOLADO_D = [17628, 17135, 17403, 18141, 17788]
GD_INJETADA_E = [None, None, 990, 1513, 2211]
TOTAL_INJETADA_F = [None, None, 18393, 19654, 20000]
SUPRIMENTOS = [None, None, 219, 237, 254]

PERDA_TECNICA = [1446, 1474, 1583, 1742, 1705]
PERDA_NAO_TECNICA = [1574, 1367, 1457, 1511, 1562]
RESIDENCIAL_FATURADO_2021 = 5454.0
RESIDENCIAL_FATURADO_2022 = 5394.0

FATOR_ELETRICIDADE = 0.086  # mil tep/GWh

# Fontes
URL_ANUARIO = "https://www.epe.gov.br/pt/publicacoes-dados-abertos/publicacoes/anuario-estatistico-de-energia-eletrica"
URL_CAP8 = "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-145/topico-515/Cap%C3%ADtulo%208%20%28Dados%20Estaduais%29%20-%202000%20a%202025.xlsx"
URL_NEO2025 = "https://publicidadelegal.valor.com.br/valor/2026/02/12/NEOPERNAMBUCO1587622312022026.pdf"
URL_BEN_MANUAL = "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"


# ---------------------------------------------------------------------------
# Métodos estatísticos usados no backtesting
# ---------------------------------------------------------------------------

def persistencia(serie: dict[int, float], ano: int) -> float:
    return float(serie[ano - 1])

def interpolacao(serie: dict[int, float], ano: int) -> float:
    return (float(serie[ano - 1]) + float(serie[ano + 1])) / 2.0

def regressao_local(serie: dict[int, float], ano: int) -> float:
    # Com t-2,t-1,t+1,t+2 simétricos em torno de t, a previsão no centro
    # coincide com a média dos quatro valores.
    vals = [serie[ano - 2], serie[ano - 1], serie[ano + 1], serie[ano + 2]]
    return sum(vals) / 4.0

def metricas(serie: dict[int, float], anos: list[int], metodo: str):
    erros = []
    obs = []
    for ano in anos:
        y = float(serie[ano])
        if metodo == "Persistência":
            yh = persistencia(serie, ano)
        elif metodo == "Interpolação linear":
            yh = interpolacao(serie, ano)
        elif metodo == "Regressão linear local":
            yh = regressao_local(serie, ano)
        else:
            raise ValueError(metodo)
        erros.append(y - yh)
        obs.append(y)
    n = len(erros)
    mae = sum(abs(e) for e in erros) / n
    rmse = math.sqrt(sum(e*e for e in erros) / n)
    em = sum(erros) / n
    wape = 100 * sum(abs(e) for e in erros) / sum(abs(v) for v in obs)
    return n, mae, rmse, em, wape

SERIES_BT = {
    "C_rede total": dict(zip(ANOS_CONS, CONSUMO_TOTAL)),
    "Residencial": dict(zip(ANOS_CONS, RESIDENCIAL)),
    "Industrial": dict(zip(ANOS_CONS, INDUSTRIAL)),
    "Comercial": dict(zip(ANOS_CONS, COMERCIAL)),
    "Geração G": dict(zip(ANOS_G, GERACAO_ANUARIO)),
}
ANOS_BT = {
    "C_rede total": list(range(2013, 2024)),
    "Residencial": list(range(2013, 2024)),
    "Industrial": list(range(2013, 2024)),
    "Comercial": list(range(2013, 2024)),
    "Geração G": list(range(2006, 2024)),
}
METODOS = ["Persistência", "Interpolação linear", "Regressão linear local"]


# ---------------------------------------------------------------------------
# Utilitários de planilha
# ---------------------------------------------------------------------------

COR_VERDE = "#4F6228"
COR_VERDE_CLARO = "#EAF0E1"
COR_DOURADO = "#DDD9C4"
COR_AZUL_ENTRADA = "#1F4E78"
COR_VERDE_VINCULO = "#548235"
COR_CINZA = "#F2F2F2"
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
        "row_height": 25,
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

def larguras(ws, mapa: dict[str, float]) -> None:
    for c, w in mapa.items():
        ws.get_range(f"{c}:{c}").format.column_width = w

def excel_col(n: int) -> str:
    # 1=A
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

def year_col(year: int) -> str:
    # DADOS_EPE: E=2004
    return excel_col(5 + (year - 2004))


# ---------------------------------------------------------------------------
# Construção do workbook
# ---------------------------------------------------------------------------

def construir_workbook():
    wb = Workbook.create()

    # 1. LEIA-ME
    ws = wb.worksheets.add("LEIA-ME")
    titulo(ws, "PRODUTO 14 — BALANÇO DE ELETRICIDADE DE PERNAMBUCO: APLICAÇÃO COMPLETA DA METODOLOGIA (2021–2025)", "B")
    leia = [
        ["Objetivo", "Aplicar a sequência metodológica completa da dissertação ao balanço de eletricidade de Pernambuco com dados públicos rastreáveis."],
        ["Rastreabilidade", "Todo dado de entrada é associado à fonte e à localização de origem. Resultados derivados são calculados por fórmulas ou pelo próprio script reprodutível."],
        ["Período do balanço", "2021–2025, condicionado à disponibilidade comparável dos relatórios da distribuidora."],
        ["Séries para backtesting", "Consumo: 2011–2025, com supressões em 2013–2023. Geração: 2004–2025, com supressões em 2006–2023."],
        ["Equação (17)", "G + I = C_rede + Cnf + L_dist + A_MMGD + A_APE + L_RB."],
        ["Hipóteses", "H1: L_RB fora da fronteira estadual. H2: Δres é limite inferior de A_MMGD. H3: 0 ≤ A_APE ≤ geração a bagaço em 2025. H4: capacidade média anual de MMGD = média das capacidades de fim de ano t−1 e t."],
        ["Achado estrutural", "Com dados públicos, n_a=4, posto(R_a)=1 e g=3. Após H1, g=2. Os limites H2–H3 não aumentam o posto."],
        ["MMGD", "A estimativa por fator de capacidade médio nacional produz autoconsumo implícito negativo em 2023–2025 e é descartada."],
        ["Importação líquida", "Não é determinável exatamente. Em 2025, I_min = 6.870,39 GWh = 590,85 mil tep = 44,55% do consumo na rede."],
        ["Sensibilidade A_APE", "Se A_APE atingir a geração a bagaço de 2025, o limite inferior da importação sobe para 7.693,52 GWh."],
        ["Reconciliação", "Não se aplica: o sistema permanece subdeterminado e não há medições redundantes independentes das mesmas grandezas com incertezas conhecidas."],
        ["Abas", "FONTES · DADOS_EPE · DADOS_NEOENERGIA · COMPATIBILIZACAO · TESTE_POSTO · MMGD_CONSISTENCIA · IMPORTACAO_LIMITES · BACKTEST_PE · RESULTADOS"],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True},
        "wrap_text": True, "vertical_alignment": "top"
    }
    larguras(ws, {"A": 29, "B": 116})
    ws.freeze_panes.freeze_rows(2)

    # 2. FONTES
    ws = wb.worksheets.add("FONTES")
    titulo(ws, "FONTES DOS DADOS — IDENTIFICAÇÃO USADA EM TODAS AS ABAS", "F")
    ws.get_range("A3:F3").values = [["ID","Documento","Localização usada","Arquivo / acesso","Uso neste produto","URL"]]
    cabecalho(ws.get_range("A3:F3"))
    fontes = [
        ["F1","EPE. Anuário Estatístico de Energia Elétrica 2026: ano base 2025.","Tabelas 2.2, 2.5, 2.7, 3.12 e 4.14","anuario-workbook.xlsx","Geração de PE, consumo na rede por classe, capacidade e geração de MMGD.",URL_ANUARIO],
        ["F2","EPE. BEN — Séries Históricas e Matrizes: Capítulo 8 — Dados Estaduais (2000 a 2025). = EPE (2026b) na dissertação.","Capítulo 8; Tabelas 8.1.4.a, 8.2.1.a, 8.7.a, 8.7.b e 8.8","Capítulo 8 (Dados Estaduais) - 2000 a 2025.xlsx","Conferência da geração, residencial BEN e valores pontuais de 2025.",URL_CAP8],
        ["F3","COMPANHIA ENERGÉTICA DE PERNAMBUCO. Relatório da Administração 2025. 2026.","p. 1, Balanço Energético e Energia Distribuída","NEOPERNAMBUCO1587622312022026.pdf","Balanço da distribuidora 2025 e comparativo 2024.",URL_NEO2025],
        ["F4","NEOENERGIA S.A. Relatório da Administração 2024. 2025.","p. 2, Balanço Energético — Neoenergia Pernambuco; perdas 12 meses","VE_NEOENERGIA1580919918022025.pdf","Balanço 2023–2024; perdas técnicas e não técnicas.", ""],
        ["F5","NEOENERGIA S.A. Release de Resultados 4T22 e 2022. 2023.","p. 8, Balanço Energético CELPE; p. 9, perdas 12 meses","Release_de_Resultados_Neoenergia_4T22_e_2022.pdf","Balanço 2021–2022; perdas 4T21–4T22.", ""],
        ["F6","NEOENERGIA S.A. Release de Resultados 1T26. 2026.","p. 7, Perdas Totais 12 meses — Neoenergia Pernambuco","Neoenergia_Release_de_Resultados_1T26.pdf","Perdas técnicas e não técnicas de 2025.", ""],
        ["F7","EPE. Balanço Energético Nacional: manual metodológico. 2. ed. 2022.","Equivalência elétrica: 860 kcal/kWh = 0,086 tep/MWh","BEN Manual 2022.pdf","Conversão de GWh para mil tep.",URL_BEN_MANUAL],
    ]
    ws.get_range("A4:F10").values = fontes
    corpo(ws.get_range("A4:F10"))
    ws.get_range("A4:A10").format.font = {"name": FONTE, "bold": True, "color": COR_AZUL_ENTRADA}
    larguras(ws, {"A": 10, "B": 75, "C": 57, "D": 55, "E": 58, "F": 68})
    ws.freeze_panes.freeze_rows(3)

    # 3. DADOS_EPE
    ws = wb.worksheets.add("DADOS_EPE")
    titulo(ws, "DADOS DA EPE PARA PERNAMBUCO — VALORES TRANSCRITOS DAS FONTES INDICADAS", "Z")
    headers = ["Variável","Unidade","Fonte","Células na fonte"] + ANOS_G
    ws.get_range("A3:Z3").values = [headers]
    cabecalho(ws.get_range("A3:Z3"))

    def padded(values, start_year):
        d = {y:v for y,v in zip(range(start_year, start_year+len(values)), values)}
        return [d.get(y) for y in ANOS_G]

    rows = [
        ["Geração elétrica em PE (inclui autoprodução e MMGD — nota da fonte)","GWh","F1 Tab. 2.5","C25:X25"] + GERACAO_ANUARIO,
        ["Geração elétrica em PE (Cap. 8, Tab. 8.1.4.a)","GWh","F2 Tab. 8.1.4.a","B247:AA247"] + GERACAO_CAP8,
        ["Consumo na rede em PE — total (exclui autoconsumo de MMGD e APE não transportada)","GWh","F1 Tab. 4.14","C10:Q10"] + padded(CONSUMO_TOTAL, 2011),
        ["Consumo na rede em PE — total (Tab. 3.12)","GWh","F1 Tab. 3.12","C32:Q32"] + padded(CONSUMO_TOTAL_312, 2011),
        ["Consumo residencial na rede em PE","GWh","F1 Tab. 4.14","C11:Q11"] + padded(RESIDENCIAL, 2011),
        ["Consumo industrial na rede em PE","GWh","F1 Tab. 4.14","C12:Q12"] + padded(INDUSTRIAL, 2011),
        ["Consumo comercial na rede em PE","GWh","F1 Tab. 4.14","C13:Q13"] + padded(COMERCIAL, 2011),
        ["Consumo residencial de eletricidade em PE (BEN, Cap. 8)","GWh","F2 Tab. 8.2.1.a","B399:AA399"] + padded(RESIDENCIAL_BEN, 2011),
        ["Capacidade instalada de MMGD — Brasil (fim de ano)","MW","F1 Tab. 2.2","C10:M10"] + padded(CAP_MMGD_BR, 2015),
        ["Capacidade instalada de MMGD — Pernambuco (fim de ano)","MW","F1 Tab. 2.2","C25:M25"] + padded(CAP_MMGD_PE, 2015),
        ["Geração de MMGD — Brasil","GWh","F1 Tab. 2.7","C10:M10"] + padded(GER_MMGD_BR, 2015),
    ]
    ws.get_range("A4:Z14").values = rows
    corpo(ws.get_range("A4:Z14"))
    ws.get_range("E4:Z14").format.font = {"name": FONTE, "color": COR_AZUL_ENTRADA}
    ws.get_range("E4:Z14").format.number_format = "#,##0.00"

    ws.get_range("A17:D17").merge()
    ws.get_range("A17").values = [["VALORES PONTUAIS DE 2025 — CAPÍTULO 8"]]
    ws.get_range("A17:D17").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "horizontal_alignment": "center"}
    ws.get_range("A18:D18").values = [["Variável","Unidade","Valor","Fonte e célula"]]
    cabecalho(ws.get_range("A18:D18"))
    pontos = [
        ["Geração a bagaço de cana em PE, 2025","GWh",GER_BAGACO_2025,"Cap. 8, Tabela 8.8, H13 (rótulo MWh; ver COMPATIBILIZACAO C7)"],
        ["Geração solar em PE (centralizada + MMGD), 2025","GWh",GER_SOLAR_2025,"Cap. 8, Tabela 8.8, E13"],
        ["Geração total em PE, 2025 (Tab. 8.8)","GWh",GER_TOTAL_CAP8_2025,"Cap. 8, Tabela 8.8, B13"],
        ["Capacidade de MMGD em PE, 2025 (Tab. 8.7.b)","MW",CAP_MMGD_PE_2025_CAP8,"Cap. 8, Tabela 8.7.b, D22"],
        ["Capacidade centralizada de autoprodução (APE) em PE, 2025","MW",CAP_APE_CENTRAL_2025,"Cap. 8, Tabela 8.7.a, C22"],
    ]
    ws.get_range("A19:D23").values = pontos
    corpo(ws.get_range("A19:D23"))
    ws.get_range("C19:C23").format.font = {"name": FONTE, "color": COR_AZUL_ENTRADA}
    ws.get_range("C19:C23").format.number_format = "#,##0.000"
    larguras(ws, {"A": 66, "B": 12, "C": 18, "D": 32})
    for c in range(5, 27):
        ws.get_range(f"{excel_col(c)}:{excel_col(c)}").format.column_width = 12
    ws.freeze_panes.freeze_rows(3)

    # 4. DADOS_NEOENERGIA
    ws = wb.worksheets.add("DADOS_NEOENERGIA")
    titulo(ws, "DADOS DA DISTRIBUIDORA NEOENERGIA PERNAMBUCO (GWh)", "H")
    ws.get_range("A3:H3").values = [["Variável","Unidade",2021,2022,2023,2024,2025,"Observação"]]
    cabecalho(ws.get_range("A3:H3"))
    dados_ne = [
        ["Documento-fonte do balanço (página)",None,"F5 p. 8","F5 p. 8","F4 p. 2","F4 p. 2","F3 p. 1",None],
        ["Energia Distribuída (A) — cativo + livre + suprimento; sem compensação GD","GWh"] + ENERGIA_DISTRIBUIDA_A + [None],
        ["Energia Perdida (B)","GWh"] + PERDIDA_B + [None],
        ["Não Faturado (C)","GWh"] + NAO_FATURADO_C + ["2025: D − A − B = −13 GWh; o relatório publica o valor como (13)."],
        ["Energia injetada SIN + Sistema Isolado (D)","GWh"] + SIN_ISOLADO_D + [None],
        ["Energia Injetada pela GD (E)","GWh"] + ["n/d","n/d",990,1513,2211] + ["Separada no formato publicado apenas a partir de 2023."],
        ["Energia Injetada Total (F)","GWh"] + ["n/d","n/d",18393,19654,20000] + [None],
        ["Suprimentos a outros agentes (incluídos em A)","GWh"] + ["n/d","n/d",219,237,254] + ["2021–2022: publicados somados ao mercado livre."],
    ]
    ws.get_range("A4:H11").values = dados_ne
    corpo(ws.get_range("A4:H11"))
    ws.get_range("C5:G11").format.font = {"name": FONTE, "color": COR_AZUL_ENTRADA}
    ws.get_range("C5:G11").format.number_format = "#,##0"

    ws.get_range("A13:H13").values = [["Documento-fonte das perdas 12 meses (página)",None,"F5 p. 9","F5 p. 9","F4 p. 2","F4 p. 2","F6 p. 7",None]]
    ws.get_range("A14:H15").values = [
        ["Perda técnica 12 meses","GWh"] + PERDA_TECNICA + [None],
        ["Perda não técnica 12 meses","GWh"] + PERDA_NAO_TECNICA + [None],
    ]
    ws.get_range("A16:B16").values = [["Perda total 12 meses = técnica + não técnica","GWh"]]
    for i, col in enumerate(["C","D","E","F","G"], start=0):
        ws.get_range(f"{col}16").formulas = [[f"={col}14+{col}15"]]
    corpo(ws.get_range("A13:H16"))
    ws.get_range("C14:G15").format.font = {"name": FONTE, "color": COR_AZUL_ENTRADA}
    ws.get_range("C14:G16").format.number_format = "#,##0"
    ws.get_range("C16:G16").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}

    # Controle residencial usado na compatibilização
    ws.get_range("A19:D19").values = [["Controle conceitual","2021","2022","Fonte"]]
    cabecalho(ws.get_range("A19:D19"))
    ws.get_range("A20:D20").values = [["Consumo residencial faturado pela distribuidora (GWh)",RESIDENCIAL_FATURADO_2021,RESIDENCIAL_FATURADO_2022,"F5 p. 8"]]
    corpo(ws.get_range("A20:D20"))
    ws.get_range("B20:C20").format.font = {"name": FONTE, "color": COR_AZUL_ENTRADA}
    larguras(ws, {"A": 68, "B": 12, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 64})
    ws.freeze_panes.freeze_rows(3)

    # 5. COMPATIBILIZACAO
    ws = wb.worksheets.add("COMPATIBILIZACAO")
    titulo(ws, "VERIFICAÇÕES DE COMPATIBILIDADE ENTRE FONTES — ANTES DO USO NO BALANÇO", "D")
    ws.get_range("A3:D3").values = [["ID","Verificação","Resultado","Interpretação / tratamento"]]
    cabecalho(ws.get_range("A3:D3"))

    # Fórmulas explícitas para evitar funções matriciais.
    gen_terms = [f"ABS(DADOS_EPE!{year_col(y)}4-DADOS_EPE!{year_col(y)}5)" for y in ANOS_G]
    cons_terms = [f"ABS(DADOS_EPE!{year_col(y)}6-DADOS_EPE!{year_col(y)}7)" for y in ANOS_CONS]
    closure_terms = []
    for col in ["C","D","E","F","G"]:
        closure_terms.append(f"ABS(DADOS_NEOENERGIA!{col}8-(DADOS_NEOENERGIA!{col}5+DADOS_NEOENERGIA!{col}6+DADOS_NEOENERGIA!{col}7))")

    comp = [
        ["C1","Geração de PE: Anuário Tab. 2.5 × Cap. 8 Tab. 8.1.4.a — soma das diferenças absolutas 2004–2025 (GWh)",None,"Diferenças apenas de arredondamento; usa-se a série do Anuário."],
        ["C2","Consumo total de PE: Tab. 4.14 × Tab. 3.12 — soma das diferenças absolutas 2011–2025 (GWh)",None,"Séries idênticas."],
        ["C3","Conceito: geração inclui autoprodução e MMGD; consumo na rede exclui autoconsumo de MMGD e APE não transportada","Notas das tabelas F1","Os agregados não podem ser comparados diretamente; A_MMGD e A_APE entram como variáveis não medidas."],
        ["C4","Consumo residencial BEN − Anuário, 2025 (GWh)",None,"Diferença positiva; adotada como limite inferior de A_MMGD (H2), não como medição."],
        ["C5","Residencial Anuário × residencial faturado pela distribuidora — soma das diferenças absolutas 2021–2022 (GWh)",None,"Próximo de zero: o Anuário representa o consumo faturado, sem autoconsumo."],
        ["C6","Fechamento do balanço da distribuidora: Σ|D − (A+B+C)|, 2021–2025 (GWh)",None,"Apenas diferenças de arredondamento da publicação."],
        ["C7","Unidade da Tabela 8.8, rotulada MWh: razão total 2025 / Anuário 2025",None,"Razão ≈ 1: os valores estão numericamente em GWh; inconsistência de rótulo registrada."],
        ["C8","Perdas 2024: balanço energético − tabela de perdas 12 meses (GWh)",None,"Adota-se o valor do balanço energético (3.277 GWh)."],
        ["C9","Perdas 2025: balanço anual − perdas 4T25 definitivas (GWh)",None,"Divergência de 6 GWh (0,2%), sem efeito material sobre os resultados."],
        ["C10","Formato dos relatórios: GD injetada separada somente a partir de 2023","F3–F5","A análise de consistência da MMGD é restrita a 2023–2025."],
        ["C11","Consumo na rede EPE − consumo atendido pela distribuidora excluído o suprimento, 2025 (GWh)",None,"Mostra consumo em PE não faturado pela distribuidora, como consumidores ligados à rede básica."],
    ]
    ws.get_range("A4:D14").values = comp
    ws.get_range("C4").formulas = [["=" + "+".join(gen_terms)]]
    ws.get_range("C5").formulas = [["=" + "+".join(cons_terms)]]
    ws.get_range("C7").formulas = [["=DADOS_EPE!Z11-DADOS_EPE!Z8"]]
    ws.get_range("C8").formulas = [["=ABS(DADOS_EPE!V8-DADOS_NEOENERGIA!B20)+ABS(DADOS_EPE!W8-DADOS_NEOENERGIA!C20)"]]
    ws.get_range("C9").formulas = [["=" + "+".join(closure_terms)]]
    ws.get_range("C10").formulas = [["=DADOS_EPE!C21/DADOS_EPE!Z4"]]
    ws.get_range("C11").formulas = [["=DADOS_NEOENERGIA!F6-DADOS_NEOENERGIA!F16"]]
    ws.get_range("C12").formulas = [["=DADOS_NEOENERGIA!G6-DADOS_NEOENERGIA!G16"]]
    ws.get_range("C14").formulas = [["=DADOS_EPE!Z6-(DADOS_NEOENERGIA!G5-DADOS_NEOENERGIA!G11)"]]
    corpo(ws.get_range("A4:D14"))
    ws.get_range("C4:C14").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("C4:C14").format.number_format = "#,##0.000"
    larguras(ws, {"A": 8, "B": 83, "C": 24, "D": 86})
    ws.freeze_panes.freeze_rows(3)

    # 6. TESTE_POSTO
    ws = wb.worksheets.add("TESTE_POSTO")
    titulo(ws, "DETERMINAÇÃO PELAS RELAÇÕES DO BALANÇO — POSTO E GRAUS DE LIBERDADE", "H")
    ws.merge_cells("A3:H3")
    ws.get_range("A3").values = [["Equação (17): G + I = C_rede + Cnf + L_dist + A_MMGD + A_APE + L_RB"]]
    ws.get_range("A3:H3").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "horizontal_alignment": "center"}
    ws.merge_cells("A4:H4")
    ws.get_range("A4").values = [["G: geração · I: importação líquida · C_rede: consumo na rede · Cnf: não faturado · L_dist: perdas da distribuição · A_MMGD: autoconsumo da MMGD · A_APE: autoconsumo da autoprodução · L_RB: perdas da rede básica"]]
    corpo(ws.get_range("A4:H4"))
    ws.get_range("A6:H6").values = [["Cenário","Informação considerada","Variáveis não medidas (x_a)","n_a","posto(R_a)","g = n_a − posto","I determinada?","Observação"]]
    cabecalho(ws.get_range("A6:H6"))
    cen = [
        ["S0","Somente dados publicados","I, A_MMGD, A_APE, L_RB",4,1,None,"NÃO","Quatro variáveis não medidas e uma única relação independente."],
        ["S1","H1: L_RB fora da fronteira estadual, atribuída ao SIN","I, A_MMGD, A_APE",3,1,None,"NÃO","A hipótese reduz uma variável, mas ainda restam dois graus de liberdade."],
        ["S2","S1 + H2: A_MMGD ≥ Δres e H3: 0 ≤ A_APE ≤ geração a bagaço","I, A_MMGD, A_APE (limitadas)",3,1,None,"NÃO","Limites não são medições e não aumentam o posto; I apenas recebe limite inferior."],
        ["S3","S1 + medições independentes de A_MMGD e A_APE","I",1,1,None,"SIM","Condição suficiente para determinação única da importação líquida."],
    ]
    ws.get_range("A7:H10").values = cen
    for r in range(7, 11):
        ws.get_range(f"F{r}").formulas = [[f"=D{r}-E{r}"]]
    corpo(ws.get_range("A7:H10"))
    ws.get_range("F7:F10").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("A12:H12").merge()
    ws.get_range("A12").values = [["Nota: com uma única equação por ano e coeficientes não nulos nas variáveis ausentes, R_a é uma linha não nula e posto(R_a)=1. A determinação depende do número de variáveis ausentes e da disponibilidade de informações independentes adicionais."]]
    ws.get_range("A12:H12").format = {"fill": COR_AMARELO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    larguras(ws, {"A": 10, "B": 60, "C": 42, "D": 10, "E": 15, "F": 17, "G": 16, "H": 63})
    ws.freeze_panes.freeze_rows(6)

    # 7. MMGD_CONSISTENCIA
    ws = wb.worksheets.add("MMGD_CONSISTENCIA")
    titulo(ws, "TESTE DE CONSISTÊNCIA — MMGD DE PERNAMBUCO × ENERGIA INJETADA PELA GD", "G")
    ws.merge_cells("A2:G2")
    ws.get_range("A2").values = [["FC médio nacional = geração MMGD Brasil / (capacidade média anual × 8,76). Capacidade média = [Cap(t−1)+Cap(t)]/2. Hipótese H4."]]
    corpo(ws.get_range("A2:G2"))
    ws.get_range("A4:G4").values = [["Grandeza","Unidade",2023,2024,2025,"Fórmula","Fonte"]]
    cabecalho(ws.get_range("A4:G4"))
    labels = [
        ["Capacidade média de MMGD — Brasil","MW",None,None,None,"[Cap(t−1)+Cap(t)]/2","F1 Tab. 2.2"],
        ["Geração de MMGD — Brasil","GWh",None,None,None,"—","F1 Tab. 2.7"],
        ["FC médio nacional de MMGD","—",None,None,None,"Ger/(Cap média × 8,76)","Calculado"],
        ["Capacidade média de MMGD — PE","MW",None,None,None,"[Cap(t−1)+Cap(t)]/2","F1 Tab. 2.2"],
        ["Geração de MMGD em PE estimada com FC nacional","GWh",None,None,None,"FC × Cap média × 8,76","Calculado"],
        ["Energia injetada pela GD na rede","GWh",None,None,None,"—","F3/F4"],
        ["Autoconsumo implícito = geração estimada − injetada","GWh",None,None,None,"—","Calculado"],
        ["FC mínimo de PE para geração ≥ energia injetada","—",None,None,None,"E/(Cap média × 8,76)","Calculado"],
        ["Δres = residencial BEN − residencial Anuário","GWh",None,None,None,"—","F1/F2"],
        ["FC mínimo para geração ≥ injetada + Δres","—",None,None,None,"(E+Δres)/(Cap média × 8,76)","Calculado"],
    ]
    ws.get_range("A5:G14").values = labels

    # Referências de colunas anuais na DADOS_EPE
    years = [2023, 2024, 2025]
    neo_cols = {2023:"E", 2024:"F", 2025:"G"}
    for j, y in enumerate(years, start=3):  # C,D,E
        col = excel_col(j)
        prev = year_col(y-1)
        cur = year_col(y)
        ws.get_range(f"{col}5").formulas = [[f"=(DADOS_EPE!{prev}12+DADOS_EPE!{cur}12)/2"]]
        ws.get_range(f"{col}6").formulas = [[f"=DADOS_EPE!{cur}14"]]
        ws.get_range(f"{col}7").formulas = [[f"={col}6/({col}5*8.76)"]]
        ws.get_range(f"{col}8").formulas = [[f"=(DADOS_EPE!{prev}13+DADOS_EPE!{cur}13)/2"]]
        ws.get_range(f"{col}9").formulas = [[f"={col}7*{col}8*8.76"]]
        ws.get_range(f"{col}10").formulas = [[f"=DADOS_NEOENERGIA!{neo_cols[y]}9"]]
        ws.get_range(f"{col}11").formulas = [[f"={col}9-{col}10"]]
        ws.get_range(f"{col}12").formulas = [[f"={col}10/({col}8*8.76)"]]
        ws.get_range(f"{col}13").formulas = [[f"=DADOS_EPE!{cur}11-DADOS_EPE!{cur}8"]]
        ws.get_range(f"{col}14").formulas = [[f"=({col}10+{col}13)/({col}8*8.76)"]]
    corpo(ws.get_range("A5:G14"))
    ws.get_range("C5:E14").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("C5:E6").format.number_format = "#,##0.000"
    ws.get_range("C7:E7").format.number_format = "0.0%"
    ws.get_range("C8:E11").format.number_format = "#,##0.000"
    ws.get_range("C12:E12").format.number_format = "0.0%"
    ws.get_range("C13:E13").format.number_format = "#,##0.000"
    ws.get_range("C14:E14").format.number_format = "0.0%"
    ws.get_range("A16:G16").merge()
    ws.get_range("A16").values = [["Conclusão: o autoconsumo implícito é negativo em 2023–2025. Logo, a estimativa de geração de MMGD de Pernambuco usando o FC médio nacional é fisicamente incompatível com a energia injetada e deve ser descartada. A_MMGD permanece não medida, com Δres apenas como limite inferior."]]
    ws.get_range("A16:G16").format = {"fill": COR_AMARELO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    larguras(ws, {"A": 57, "B": 12, "C": 16, "D": 16, "E": 16, "F": 38, "G": 27})
    ws.freeze_panes.freeze_rows(4)

    # 8. IMPORTACAO_LIMITES
    ws = wb.worksheets.add("IMPORTACAO_LIMITES")
    titulo(ws, "IMPORTAÇÃO LÍQUIDA DE ELETRICIDADE DE PE — LIMITE INFERIOR COM DADOS PÚBLICOS", "K")
    ws.merge_cells("A2:H2")
    ws.get_range("A2").values = [["Equação (18): I_min = C_rede + Cnf + L_dist + Δres − G, com A_APE=0, A_MMGD=Δres e L_RB fora da fronteira estadual. Como A_MMGD não possui limite superior publicado, I não possui limite superior."]]
    corpo(ws.get_range("A2:H2"))
    ws.get_range("A4:H4").values = [["Grandeza","Unidade",2021,2022,2023,2024,2025,"Fonte"]]
    cabecalho(ws.get_range("A4:H4"))
    lines = [
        ["G — geração em PE","GWh",None,None,None,None,None,"F1 Tab. 2.5"],
        ["C_rede — consumo na rede em PE","GWh",None,None,None,None,None,"F1 Tab. 4.14"],
        ["Cnf — não faturado","GWh",None,None,None,None,None,"F3–F5"],
        ["L_dist — perdas da distribuição (balanço)","GWh",None,None,None,None,None,"F3–F5"],
        ["   das quais técnicas — perda física","GWh",None,None,None,None,None,"F4–F6"],
        ["   das quais não técnicas — energia consumida e não faturada","GWh",None,None,None,None,None,"F4–F6"],
        ["Δres — limite inferior de A_MMGD (H2)","GWh",None,None,None,None,None,"F1/F2"],
        ["I_min — importação líquida mínima","GWh",None,None,None,None,None,"Calculado"],
        ["I_min em energia","mil tep",None,None,None,None,None,"F7"],
        ["I_min / C_rede","%",None,None,None,None,None,"Calculado"],
    ]
    ws.get_range("A5:H14").values = lines
    neo_map = {2021:"C",2022:"D",2023:"E",2024:"F",2025:"G"}
    for y in ANOS_BAL:
        col = excel_col(3 + (y-2021))  # C:G
        epe_col = year_col(y)
        ne = neo_map[y]
        ws.get_range(f"{col}5").formulas = [[f"=DADOS_EPE!{epe_col}4"]]
        ws.get_range(f"{col}6").formulas = [[f"=DADOS_EPE!{epe_col}6"]]
        ws.get_range(f"{col}7").formulas = [[f"=DADOS_NEOENERGIA!{ne}7"]]
        ws.get_range(f"{col}8").formulas = [[f"=DADOS_NEOENERGIA!{ne}6"]]
        ws.get_range(f"{col}9").formulas = [[f"=DADOS_NEOENERGIA!{ne}14"]]
        ws.get_range(f"{col}10").formulas = [[f"=DADOS_NEOENERGIA!{ne}15"]]
        ws.get_range(f"{col}11").formulas = [[f"=DADOS_EPE!{epe_col}11-DADOS_EPE!{epe_col}8"]]
        ws.get_range(f"{col}12").formulas = [[f"={col}6+{col}7+{col}8+{col}11-{col}5"]]
        ws.get_range(f"{col}13").formulas = [[f"={col}12*$K$4"]]
        ws.get_range(f"{col}14").formulas = [[f"={col}12/{col}6"]]
    corpo(ws.get_range("A5:H14"))
    ws.get_range("C5:G14").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("C5:G13").format.number_format = "#,##0.000"
    ws.get_range("C14:G14").format.number_format = "0.0%"

    ws.get_range("A16:H16").merge()
    ws.get_range("A16").values = [["SENSIBILIDADE À AUTOPRODUÇÃO — 2025"]]
    ws.get_range("A16:H16").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "horizontal_alignment": "center"}
    ws.get_range("A17:H18").values = [
        ["Geração a bagaço em PE, 2025 — limite superior adotado para A_APE","GWh",None,None,None,None,None,"F2 Tab. 8.8"],
        ["I_min com A_APE no limite superior, 2025","GWh",None,None,None,None,None,"Calculado"],
    ]
    ws.get_range("G17").formulas = [["=DADOS_EPE!C19"]]
    ws.get_range("G18").formulas = [["=G12+G17"]]
    corpo(ws.get_range("A17:H18"))
    ws.get_range("G17:G18").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("G17:G18").format.number_format = "#,##0.000"

    ws.get_range("A20:H20").merge()
    ws.get_range("A20").values = [["Nota física: perdas não técnicas correspondem a energia consumida e não faturada; somente as perdas técnicas são perdas físicas. Como ambas permanecem do mesmo lado da Equação (17), a abertura não altera I_min, apenas a classificação consumo × perda física."]]
    ws.get_range("A20:H20").format = {"fill": COR_AMARELO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}

    ws.get_range("J3:K3").values = [["Parâmetro","Valor"]]
    cabecalho(ws.get_range("J3:K3"))
    ws.get_range("J4:K4").values = [["Fator eletricidade (mil tep/GWh)",FATOR_ELETRICIDADE]]
    corpo(ws.get_range("J4:K4"))
    ws.get_range("K4").format.number_format = "0.000"
    larguras(ws, {"A": 60, "B": 14, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 28, "I": 4, "J": 34, "K": 16})
    ws.freeze_panes.freeze_rows(4)

    # 9. BACKTEST_PE
    ws = wb.worksheets.add("BACKTEST_PE")
    titulo(ws, "BACKTESTING NAS SÉRIES DE PERNAMBUCO — SUPRESSÃO DE UM ANO POR VEZ", "M")
    ws.merge_cells("A2:M2")
    ws.get_range("A2").values = [["Persistência: ŷ=y(t−1) · Interpolação: ŷ=[y(t−1)+y(t+1)]/2 · Regressão linear local: média de t−2,t−1,t+1,t+2 no ponto central. Erro e=y−ŷ."]]
    corpo(ws.get_range("A2:M2"))
    ws.get_range("A4:M4").values = [["Série","Ano","y","y(t−2)","y(t−1)","y(t+1)","y(t+2)","Persist.","Interp.","Reg. local","e Persist.","e Interp.","e Reg."]]
    cabecalho(ws.get_range("A4:M4"))

    source_rows = {
        "C_rede total": 6,
        "Residencial": 8,
        "Industrial": 9,
        "Comercial": 10,
        "Geração G": 4,
    }
    row = 5
    ranges_by_series = {}
    for serie_name in ["C_rede total","Residencial","Industrial","Comercial","Geração G"]:
        start = row
        for ano in ANOS_BT[serie_name]:
            sr = source_rows[serie_name]
            ws.get_range(f"A{row}:B{row}").values = [[serie_name, ano]]
            cols = [year_col(ano), year_col(ano-2), year_col(ano-1), year_col(ano+1), year_col(ano+2)]
            for dest, src_col in zip(["C","D","E","F","G"], cols):
                ws.get_range(f"{dest}{row}").formulas = [[f"=DADOS_EPE!{src_col}{sr}"]]
            ws.get_range(f"H{row}").formulas = [[f"=E{row}"]]
            ws.get_range(f"I{row}").formulas = [[f"=(E{row}+F{row})/2"]]
            ws.get_range(f"J{row}").formulas = [[f"=AVERAGE(D{row}:G{row})"]]
            ws.get_range(f"K{row}").formulas = [[f"=C{row}-H{row}"]]
            ws.get_range(f"L{row}").formulas = [[f"=C{row}-I{row}"]]
            ws.get_range(f"M{row}").formulas = [[f"=C{row}-J{row}"]]
            row += 1
        ranges_by_series[serie_name] = (start, row-1)

    corpo(ws.get_range("A5:M66"))
    ws.get_range("C5:M66").format.number_format = "#,##0.00"
    ws.get_range("C5:M66").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}

    ws.merge_cells("A69:M69")
    ws.get_range("A69").values = [["MÉTRICAS POR SÉRIE E MÉTODO — WAPE = 100·Σ|e|/Σ|y|"]]
    ws.get_range("A69:M69").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "horizontal_alignment": "center"}
    ws.get_range("A70:G70").values = [["Série","Método","n","MAE (GWh)","RMSE (GWh)","EM (GWh)","WAPE (%)"]]
    cabecalho(ws.get_range("A70:G70"))

    metrics_rows = []
    for serie_name in ["C_rede total","Residencial","Industrial","Comercial","Geração G"]:
        for metodo in METODOS:
            n, mae, rmse, em, wape = metricas(SERIES_BT[serie_name], ANOS_BT[serie_name], metodo)
            metrics_rows.append([serie_name, metodo, n, mae, rmse, em, wape])
    ws.get_range("A71:G85").values = metrics_rows
    corpo(ws.get_range("A71:G85"))
    ws.get_range("D71:G85").format.number_format = "#,##0.00"
    larguras(ws, {"A": 20, "B": 13, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 16, "K": 14, "L": 14, "M": 14})
    ws.freeze_panes.freeze_rows(4)

    # Asserts dos valores da Tabela 14
    expected = {
        ("C_rede total","Persistência"): 2.98298411712014,
        ("C_rede total","Interpolação linear"): 1.94450528264252,
        ("C_rede total","Regressão linear local"): 1.67824479352295,
        ("Residencial","Persistência"): 3.22671252825599,
        ("Residencial","Interpolação linear"): 1.35191624049872,
        ("Residencial","Regressão linear local"): 2.10397311954939,
        ("Industrial","Persistência"): 4.05699265697733,
        ("Industrial","Interpolação linear"): 2.53388409044190,
        ("Industrial","Regressão linear local"): 2.59859318535385,
        ("Comercial","Persistência"): 4.93486427860052,
        ("Comercial","Interpolação linear"): 2.96436332112416,
        ("Comercial","Regressão linear local"): 3.43918483901495,
        ("Geração G","Persistência"): 12.6510470495490,
        ("Geração G","Interpolação linear"): 9.49283533667265,
        ("Geração G","Regressão linear local"): 10.0460137248831,
    }
    for (s,m), exp in expected.items():
        got = metricas(SERIES_BT[s], ANOS_BT[s], m)[4]
        if abs(got-exp) > 1e-10:
            raise AssertionError(f"WAPE {s}/{m}: {got} != {exp}")

    # 10. RESULTADOS
    ws = wb.worksheets.add("RESULTADOS")
    titulo(ws, "SÍNTESE — PRODUTO 14", "D")
    ws.get_range("A3:D3").values = [["ID","Resultado","Valor","Interpretação"]]
    cabecalho(ws.get_range("A3:D3"))
    result_rows = [
        ["R1","Teste de posto com dados públicos (S0): graus de liberdade g",None,"A importação líquida não é determinável pelas relações do balanço com dados públicos."],
        ["R2","Graus de liberdade após H1 e limites H2–H3 (S2)",None,"Limites não substituem medições; I admite apenas limite inferior."],
        ["R3","Autoconsumo de MMGD implícito com FC nacional, 2025 (GWh)",None,"Negativo: a estimativa por FC médio nacional é fisicamente incompatível e foi descartada."],
        ["R4","FC mínimo de MMGD em PE compatível com a energia injetada, 2025",None,"Superior ao FC médio nacional."],
        ["R5","Importação líquida mínima de PE, 2025 (GWh)",None,"Com A_APE=0 e A_MMGD=Δres."],
        ["R6","Importação líquida mínima de PE, 2025 (mil tep)",None,"Conversão por 0,086 mil tep/GWh."],
        ["R7","I_min com A_APE = geração a bagaço, 2025 (GWh)",None,"Sensibilidade à autoprodução."],
        ["R8","Backtesting — WAPE da interpolação, consumo total de PE (%)",None,"Resultado da Tabela 14."],
        ["R9","Backtesting — WAPE da interpolação, geração de PE (%)",None,"Série de geração mais volátil."],
        ["R10","Reconciliação","Não aplicável","Sistema subdeterminado e ausência de medições redundantes independentes com incerteza conhecida."],
    ]
    ws.get_range("A4:D13").values = result_rows
    # Fórmulas ligadas às abas de cálculo
    ws.get_range("C4").formulas = [["=TESTE_POSTO!F7"]]
    ws.get_range("C5").formulas = [["=TESTE_POSTO!F9"]]
    ws.get_range("C6").formulas = [["=MMGD_CONSISTENCIA!E11"]]
    ws.get_range("C7").formulas = [["=MMGD_CONSISTENCIA!E12"]]
    ws.get_range("C8").formulas = [["=IMPORTACAO_LIMITES!G12"]]
    ws.get_range("C9").formulas = [["=IMPORTACAO_LIMITES!G13"]]
    ws.get_range("C10").formulas = [["=IMPORTACAO_LIMITES!G18"]]
    ws.get_range("C11").formulas = [["=BACKTEST_PE!G72"]]
    ws.get_range("C12").formulas = [["=BACKTEST_PE!G84"]]
    corpo(ws.get_range("A4:D13"))
    ws.get_range("C4:C12").format.font = {"name": FONTE, "color": COR_VERDE_VINCULO}
    ws.get_range("C4:C6").format.number_format = "#,##0.000"
    ws.get_range("C7").format.number_format = "0.0%"
    ws.get_range("C8:C10").format.number_format = "#,##0.00"
    ws.get_range("C11:C12").format.number_format = "0.00"
    larguras(ws, {"A": 9, "B": 65, "C": 25, "D": 80})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main():
    parser = argparse.ArgumentParser(description="Gera o Produto 14 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_14_Balanco_Eletricidade_PE.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
