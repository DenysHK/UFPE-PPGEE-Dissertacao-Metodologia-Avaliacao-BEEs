#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 08 — Determinação de variáveis pelas relações do balanço
================================================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Finalidade do produto
---------------------
Verificar, por análise matricial, quais variáveis ausentes podem ser
determinadas de forma única pelas relações físicas e contábeis do balanço,
antes da aplicação de qualquer método estatístico de estimação.

Critério central
----------------
Para o sistema reduzido

    R_a x_a = d,

em que R_a contém os coeficientes associados às variáveis ausentes,
a determinação exata e única exige, para um sistema consistente:

    posto(R_a) = n_a

e

    posto([R_a | d]) = posto(R_a).

Os graus de liberdade ainda não determinados são:

    g = n_a - posto(R_a).

Quando o sistema é inconsistente, posto([R_a | d]) > posto(R_a), não há
solução exata. Se R_a tem posto completo nas colunas, existe solução única
de mínimos quadrados, mas ela é uma aproximação e não uma determinação exata.

Notas de reprodutibilidade
--------------------------
- Os valores do BEES 2025 utilizados neste produto são incorporados ao script.
- Os cenários S1–S10 são reconstruídos programaticamente.
- Todos os postos, graus de liberdade e soluções são recalculados por NumPy.
- O arquivo Excel é gerado integralmente por este script, sem edição manual.

Dependências:
    numpy
    artifact_tool

Uso:
    python Produto_08.py
    python Produto_08.py --output Produto_08_Determinacao_Variaveis_BEES.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Identidade visual
# ---------------------------------------------------------------------------
COR_VERDE = "#4F6228"
COR_VERDE_CLARO = "#EAF0E1"
COR_DOURADO = "#DDD9C4"
COR_CINZA = "#F2F2F2"
COR_AZUL_CLARO = "#DCE6F1"
COR_VERMELHO_CLARO = "#FCE4D6"
COR_BRANCO = "#FFFFFF"
COR_TEXTO = "#000000"

FONTE = "Arial"


def aplicar_titulo(ws, texto: str, ultima_coluna: str) -> None:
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
        "borders": {"items": [
            {"side": "EdgeBottom", "style": "Continuous", "color": "#808080", "weight": 1},
        ]},
    }


def corpo(rng) -> None:
    rng.format = {
        "font": {"name": FONTE, "size": 10, "color": COR_TEXTO},
        "vertical_alignment": "top",
        "wrap_text": True,
    }


def ajustar_colunas(ws, larguras: dict[str, float]) -> None:
    for col, largura in larguras.items():
        ws.get_range(f"{col}:{col}").format.column_width = largura


# ---------------------------------------------------------------------------
# Base numérica — BEES 2025
# ---------------------------------------------------------------------------
VARIAVEIS = [
    "GN_OIB", "GN_T", "GN_P", "GN_CF",
    "GAS_OIB", "GAS_T", "GAS_P", "GAS_CF",
    "EL_OIB", "EL_T", "EL_P", "EL_CF",
]

DESCRICOES = {
    "GN_OIB": "Oferta Interna Bruta — gás natural",
    "GN_T": "Total Transformação — gás natural",
    "GN_P": "Perdas — gás natural",
    "GN_CF": "Consumo Final — gás natural",
    "GAS_OIB": "Oferta Interna Bruta — gasolina",
    "GAS_T": "Total Transformação — gasolina",
    "GAS_P": "Perdas — gasolina",
    "GAS_CF": "Consumo Final — gasolina",
    "EL_OIB": "Oferta Interna Bruta — eletricidade",
    "EL_T": "Total Transformação — eletricidade",
    "EL_P": "Perdas — eletricidade",
    "EL_CF": "Consumo Final — eletricidade",
}

CADEIA = {
    "GN_OIB": "GN", "GN_T": "GN", "GN_P": "GN", "GN_CF": "GN",
    "GAS_OIB": "Gasolina", "GAS_T": "Gasolina", "GAS_P": "Gasolina", "GAS_CF": "Gasolina",
    "EL_OIB": "Eletricidade", "EL_T": "Eletricidade", "EL_P": "Eletricidade", "EL_CF": "Eletricidade",
}

X_REF = np.array([
    1422.4, -341.7, 0.0, 1151.5,
    627.2, 0.0, 0.0, 627.2,
    901.0, 625.9, -136.1, 1468.4,
], dtype=float)

# Matriz de restrições R e vetor b.
# As três primeiras linhas são balanços por energético; as seguintes são
# totais agregados e uma informação externa independente do cenário S10.
RESTRICOES_IDS = [
    "BAL_GN", "BAL_GAS", "BAL_EL",
    "CF_TOTAL", "OIB_TOTAL", "T_TOTAL", "GN_CF_EXT",
]

RESTRICOES_DESC = {
    "BAL_GN": "Balanço do gás natural",
    "BAL_GAS": "Balanço da gasolina",
    "BAL_EL": "Balanço da eletricidade",
    "CF_TOTAL": "Total oficial de Consumo Final menos fontes disponíveis fora do recorte",
    "OIB_TOTAL": "Total oficial de OIB menos fontes disponíveis fora do recorte",
    "T_TOTAL": "Total oficial de Transformação menos fontes disponíveis fora do recorte",
    "GN_CF_EXT": "Consumo Final de GN de fonte externa independente — cenário controlado",
}

R = np.array([
    [1, 1, 1, -1, 0, 0, 0, 0, 0, 0, 0, 0],
    [0, 0, 0, 0, 1, 1, 1, -1, 0, 0, 0, 0],
    [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, -1],
    [0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1],
    [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0],
    [0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0],
    [0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0],
], dtype=float)

B = np.array([
    -70.9,
    0.0,
    -77.6,
    3247.1,
    2950.6,
    284.2,
    1151.5,
], dtype=float)

ORIGEM_RESTRICAO = {
    "BAL_GN": "Balanço por energético",
    "BAL_GAS": "Balanço por energético",
    "BAL_EL": "Balanço por energético",
    "CF_TOTAL": "Total agregado oficial com demais fontes movidas para b",
    "OIB_TOTAL": "Total agregado oficial com demais fontes movidas para b",
    "T_TOTAL": "Total agregado oficial com demais fontes movidas para b",
    "GN_CF_EXT": "Informação externa independente — cenário metodológico controlado",
}

# Totais oficiais e complementos externos ao recorte de três energéticos.
TOTAIS = [
    ["Consumo Final", 8291.2, 5044.1, 3247.1],
    ["Oferta Interna Bruta", 10275.1, 7324.5, 2950.6],
    ["Total Transformação", -2001.7, -2285.9, 284.2],
]


# ---------------------------------------------------------------------------
# Cenários de determinação
# ---------------------------------------------------------------------------
CENARIOS = {
    "S1": {
        "nome": "Uma lacuna em uma cadeia",
        "ausentes": ["GN_OIB"],
        "restricoes": ["BAL_GN"],
        "interpretacao": "Caso mínimo: uma variável ausente e uma relação independente.",
    },
    "S2": {
        "nome": "Duas lacunas na mesma cadeia",
        "ausentes": ["GN_OIB", "GN_CF"],
        "restricoes": ["BAL_GN"],
        "interpretacao": "Uma relação para duas variáveis ausentes: permanece um grau de liberdade.",
    },
    "S3": {
        "nome": "Duas lacunas + total de consumo",
        "ausentes": ["GN_OIB", "GN_CF"],
        "restricoes": ["BAL_GN", "CF_TOTAL"],
        "interpretacao": "O total agregado acrescenta a relação independente necessária à determinação.",
    },
    "S4": {
        "nome": "Uma lacuna em cada cadeia",
        "ausentes": ["GN_OIB", "GAS_CF", "EL_T"],
        "restricoes": ["BAL_GN", "BAL_GAS", "BAL_EL"],
        "interpretacao": "Três relações independentes para três variáveis ausentes.",
    },
    "S5": {
        "nome": "Quatro lacunas em duas cadeias",
        "ausentes": ["GN_OIB", "GN_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_EL", "CF_TOTAL"],
        "interpretacao": "Mesmo com o total de consumo, permanece um grau de liberdade.",
    },
    "S6": {
        "nome": "Quatro lacunas + OIB total",
        "ausentes": ["GN_OIB", "GN_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_EL", "CF_TOTAL", "OIB_TOTAL"],
        "interpretacao": "A relação adicional de OIB eleva o posto e permite determinação exata única.",
    },
    "S7": {
        "nome": "Seis lacunas, duas por cadeia",
        "ausentes": ["GN_OIB", "GN_CF", "GAS_OIB", "GAS_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_GAS", "BAL_EL", "CF_TOTAL"],
        "interpretacao": "As relações disponíveis são insuficientes para seis variáveis ausentes.",
    },
    "S8": {
        "nome": "Seis lacunas + OIB total",
        "ausentes": ["GN_OIB", "GN_CF", "GAS_OIB", "GAS_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_GAS", "BAL_EL", "CF_TOTAL", "OIB_TOTAL"],
        "interpretacao": "A informação adicional reduz, mas não elimina, os graus de liberdade.",
    },
    "S9": {
        "nome": "Seis lacunas + três totais agregados",
        "ausentes": ["GN_OIB", "GN_CF", "GAS_OIB", "GAS_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_GAS", "BAL_EL", "CF_TOTAL", "OIB_TOTAL", "T_TOTAL"],
        "interpretacao": "Seis equações não garantem determinação: há dependência linear e inconsistência de 0,1 mil tep.",
    },
    "S10": {
        "nome": "Seis lacunas + informação externa independente",
        "ausentes": ["GN_OIB", "GN_CF", "GAS_OIB", "GAS_CF", "EL_T", "EL_CF"],
        "restricoes": ["BAL_GN", "BAL_GAS", "BAL_EL", "CF_TOTAL", "OIB_TOTAL", "T_TOTAL", "GN_CF_EXT"],
        "interpretacao": "A informação externa eleva o posto a seis; a discrepância de 0,1 mil tep impede solução exata, restando mínimos quadrados.",
    },
}


def subproblema(ausentes: list[str], restricoes: list[str]):
    """Monta R_a x_a = d a partir do sistema completo R x = b."""
    idx_a = [VARIAVEIS.index(v) for v in ausentes]
    idx_d = [i for i in range(len(VARIAVEIS)) if i not in idx_a]
    idx_r = [RESTRICOES_IDS.index(r) for r in restricoes]

    R_a = R[np.ix_(idx_r, idx_a)]
    R_d = R[np.ix_(idx_r, idx_d)]
    x_d = X_REF[idx_d]
    d = B[idx_r] - R_d @ x_d
    return R_a, d, idx_a, idx_r


def analisar_cenario(codigo: str, cfg: dict) -> dict:
    R_a, d, idx_a, idx_r = subproblema(cfg["ausentes"], cfg["restricoes"])

    posto = int(np.linalg.matrix_rank(R_a))
    aumentada = np.column_stack([R_a, d])
    posto_aug = int(np.linalg.matrix_rank(aumentada))
    n_a = len(cfg["ausentes"])
    g = n_a - posto
    consistente = posto == posto_aug

    # lstsq é usado para obter:
    # - a solução única quando o sistema é consistente e posto=n_a;
    # - a aproximação única de mínimos quadrados quando posto=n_a e inconsistente;
    # - apenas uma solução de norma mínima quando posto<n_a (não é determinação).
    x_sol, *_ = np.linalg.lstsq(R_a, d, rcond=None)
    residuo = R_a @ x_sol - d
    residuo_max = float(np.max(np.abs(residuo))) if len(residuo) else 0.0

    ref = X_REF[idx_a]
    erro = x_sol - ref
    rmse_ref = float(np.sqrt(np.mean(erro**2)))
    erro_max_ref = float(np.max(np.abs(erro)))

    if consistente and posto == n_a:
        status = "SIM — exata"
        pares = "; ".join(f"{v}={x_sol[i]:.3f}" for i, v in enumerate(cfg["ausentes"]))
        diagnostico = pares
    elif consistente and posto < n_a:
        status = "NÃO"
        diagnostico = (
            f"Subdeterminado: g={g}. Uma solução de norma mínima existe, "
            "mas não é determinação única."
        )
    elif (not consistente) and posto == n_a:
        status = "NÃO — mínimos quadrados"
        pares = "; ".join(f"{v}={x_sol[i]:.3f}" for i, v in enumerate(cfg["ausentes"]))
        diagnostico = (
            f"Aproximação única de mínimos quadrados: {pares}. "
            f"Resíduo máximo={residuo_max:.4f} mil tep."
        )
    else:
        status = "NÃO"
        diagnostico = (
            f"Sistema inconsistente e subdeterminado: posto(R_a)={posto}, "
            f"posto([R_a|d])={posto_aug}, g={g}. "
            f"Resíduo mínimo máximo≈{residuo_max:.4f} mil tep."
        )

    return {
        "codigo": codigo,
        "nome": cfg["nome"],
        "ausentes": cfg["ausentes"],
        "restricoes": cfg["restricoes"],
        "n_a": n_a,
        "n_eq": len(cfg["restricoes"]),
        "posto": posto,
        "posto_aug": posto_aug,
        "g": g,
        "consistente": consistente,
        "status": status,
        "x_sol": x_sol,
        "rmse_ref": rmse_ref,
        "erro_max_ref": erro_max_ref,
        "residuo_max": residuo_max,
        "diagnostico": diagnostico,
        "interpretacao": cfg["interpretacao"],
        "R_a": R_a,
        "d": d,
    }


def reconciliar_duas_variaveis(x0: np.ndarray, d: float) -> np.ndarray:
    """
    Projeção WLS com pesos iguais para a restrição x1 - x2 = d.
    Demonstra que, num sistema subdeterminado, uma estimativa inicial adicional
    seleciona uma solução, mas não cria determinação pelas relações do balanço.
    """
    a = np.array([1.0, -1.0])
    residuo = float(a @ x0 - d)
    return x0 - a * residuo / float(a @ a)


def construir_workbook():
    wb = Workbook.create()

    analises = {codigo: analisar_cenario(codigo, cfg) for codigo, cfg in CENARIOS.items()}

    # ------------------------------------------------------------------
    # 1. LEIA-ME
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("LEIA-ME")
    aplicar_titulo(ws, "PRODUTO 08 — DETERMINAÇÃO DE VARIÁVEIS PELAS RELAÇÕES DO BALANÇO", "B")
    leia = [
        ["Objetivo", "Verificar formalmente quando as relações físicas e contábeis de um balanço energético permitem determinar variáveis ausentes sem estimação estatística."],
        ["Partição", "x = [x_d, x_a], em que x_d reúne variáveis disponíveis e x_a reúne variáveis ausentes."],
        ["Sistema", "R_d x_d + R_a x_a = b."],
        ["Problema reduzido", "R_a x_a = d, com d = b − R_d x_d."],
        ["Critério de determinação", "Para um sistema linear consistente, há determinação exata e única quando posto(R_a) = n_a."],
        ["Consistência", "Há solução exata quando posto([R_a|d]) = posto(R_a). Se o posto da matriz aumentada for maior, o sistema é inconsistente."],
        ["Graus de liberdade", "g = n_a − posto(R_a). Quando g>0, permanecem variáveis não determinadas pelas restrições disponíveis."],
        ["Sequência metodológica", "As relações internas do balanço são verificadas antes da estimação. Estimação só é empregada quando permanecem graus de liberdade."],
        ["Base numérica", "Gás natural, gasolina e eletricidade do BEES 2025, com os mesmos valores de referência utilizados nos Produtos 05–07."],
        ["Totais usados", "CF total=8.291,2; OIB total=10.275,1; Transformação total=−2.001,7 mil tep. Os subtotais são obtidos após mover para o outro lado as demais fontes disponíveis."],
        ["Resultado estrutural", "S1, S3, S4 e S6 mostram determinação exata única quando as relações independentes são suficientes."],
        ["Resultado S9", "Seis variáveis e seis equações resultam em posto(R_a)=5; além disso, a diferença de 0,1 mil tep torna o sistema inconsistente."],
        ["Resultado S10", "Uma informação externa independente eleva posto(R_a) a 6, mas a discrepância de 0,1 mil tep impede solução exata; obtém-se uma solução única por mínimos quadrados."],
        ["Uso na dissertação", "O Produto 08 fundamenta a Seção 5.4 e sustenta a regra: determinar pelas relações do balanço antes de estimar."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "vertical_alignment": "top",
        "wrap_text": True,
    }
    ajustar_colunas(ws, {"A": 26, "B": 105})
    ws.freeze_panes.freeze_rows(2)

    # ------------------------------------------------------------------
    # 2. BASE_SISTEMA
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("BASE_SISTEMA")
    aplicar_titulo(ws, "BASE DO SISTEMA LINEAR — BEES 2025", "H")
    headers = ["Variável", "Descrição", "Valor publicado", "Unidade", "Coef. balanço", "Cadeia", "Status no experimento", "Fonte"]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))

    rows = []
    for i, nome in enumerate(VARIAVEIS):
        coef = 1 if nome.endswith(("OIB", "_T", "_P")) else -1
        rows.append([
            nome, DESCRICOES[nome], float(X_REF[i]), "mil tep", coef, CADEIA[nome],
            "Disponível ou temporariamente retirada conforme o cenário",
            "ARSP (2026a)",
        ])
    ws.get_range(f"A4:H{3+len(rows)}").values = rows
    corpo(ws.get_range(f"A4:H{3+len(rows)}"))
    ws.get_range(f"C4:C{3+len(rows)}").format.number_format = "0.0"

    r0 = 18
    ws.get_range(f"A{r0}:D{r0}").values = [["Total agregado", "Valor oficial", "Complemento fora do recorte", "Subtotal usado como restrição"]]
    cabecalho(ws.get_range(f"A{r0}:D{r0}"))
    ws.get_range(f"A{r0+1}:D{r0+3}").values = TOTAIS
    corpo(ws.get_range(f"A{r0+1}:D{r0+3}"))
    ws.get_range(f"B{r0+1}:D{r0+3}").format.number_format = "0.0"
    ws.get_range(f"A{r0+5}:H{r0+5}").merge()
    ws.get_range(f"A{r0+5}").values = [[
        "Nota: os subtotais não são novas medições; representam o total oficial após mover para o lado direito as demais fontes consideradas disponíveis."
    ]]
    ws.get_range(f"A{r0+5}:H{r0+5}").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ajustar_colunas(ws, {"A": 18, "B": 38, "C": 16, "D": 14, "E": 14, "F": 15, "G": 36, "H": 18})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 3. RESTRICOES
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RESTRICOES")
    aplicar_titulo(ws, "MATRIZ DE RESTRIÇÕES R x = b", "P")
    headers = ["ID", "Descrição"] + VARIAVEIS + ["b", "Origem"]
    ws.get_range("A3:P3").values = [headers]
    cabecalho(ws.get_range("A3:P3"))
    restr_rows = []
    for i, rid in enumerate(RESTRICOES_IDS):
        restr_rows.append([rid, RESTRICOES_DESC[rid]] + [float(v) for v in R[i]] + [float(B[i]), ORIGEM_RESTRICAO[rid]])
    ws.get_range(f"A4:P{3+len(restr_rows)}").values = restr_rows
    corpo(ws.get_range(f"A4:P{3+len(restr_rows)}"))
    ws.get_range(f"C4:O{3+len(restr_rows)}").format.number_format = "0.0##"
    ajustar_colunas(ws, {
        "A": 14, "B": 45, "C": 11, "D": 10, "E": 10, "F": 11, "G": 11, "H": 10,
        "I": 10, "J": 11, "K": 11, "L": 10, "M": 10, "N": 11, "O": 13, "P": 38
    })
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 4. CENARIOS_RANK
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("CENARIOS_RANK")
    aplicar_titulo(ws, "DETERMINAÇÃO DE VARIÁVEIS: POSTO, CONSISTÊNCIA E GRAUS DE LIBERDADE", "O")
    headers = [
        "ID", "Cenário", "Variáveis ausentes", "n_a", "Restrições usadas", "n_eq",
        "posto(R_a)", "posto([R_a|d])", "g = n_a−posto", "Consistente?",
        "Determinação exata única?", "RMSE vs publicado", "Erro máx. vs publicado",
        "Solução/diagnóstico", "Interpretação"
    ]
    ws.get_range("A3:O3").values = [headers]
    cabecalho(ws.get_range("A3:O3"))

    cen_rows = []
    for codigo in CENARIOS:
        a = analises[codigo]
        cen_rows.append([
            codigo,
            a["nome"],
            ", ".join(a["ausentes"]),
            a["n_a"],
            ", ".join(a["restricoes"]),
            a["n_eq"],
            a["posto"],
            a["posto_aug"],
            a["g"],
            "SIM" if a["consistente"] else "NÃO",
            a["status"],
            a["rmse_ref"] if (a["consistente"] and a["posto"] == a["n_a"]) or ((not a["consistente"]) and a["posto"] == a["n_a"]) else None,
            a["erro_max_ref"] if (a["consistente"] and a["posto"] == a["n_a"]) or ((not a["consistente"]) and a["posto"] == a["n_a"]) else None,
            a["diagnostico"],
            a["interpretacao"],
        ])
    ws.get_range("A4:O13").values = cen_rows
    corpo(ws.get_range("A4:O13"))
    ws.get_range("L4:M13").format.number_format = "0.0000"
    # Destaques: determinação exata, subdeterminação e inconsistência
    for row_idx, codigo in enumerate(CENARIOS, start=4):
        a = analises[codigo]
        if a["consistente"] and a["posto"] == a["n_a"]:
            ws.get_range(f"A{row_idx}:O{row_idx}").format.fill = COR_VERDE_CLARO
        elif not a["consistente"]:
            ws.get_range(f"A{row_idx}:O{row_idx}").format.fill = COR_VERMELHO_CLARO
        else:
            ws.get_range(f"A{row_idx}:O{row_idx}").format.fill = COR_AZUL_CLARO
    ajustar_colunas(ws, {
        "A": 8, "B": 30, "C": 46, "D": 8, "E": 43, "F": 8, "G": 12, "H": 14,
        "I": 14, "J": 12, "K": 20, "L": 15, "M": 17, "N": 62, "O": 48
    })
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 5. MATRIZES_Ra
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("MATRIZES_Ra")
    aplicar_titulo(ws, "SUBMATRIZES R_a POR CENÁRIO — COEFICIENTES DAS VARIÁVEIS AUSENTES", "J")
    headers = ["Cenário", "Restrição", "Descrição", "u1", "u2", "u3", "u4", "u5", "u6", "d"]
    ws.get_range("A3:J3").values = [headers]
    cabecalho(ws.get_range("A3:J3"))

    mat_rows = []
    for codigo in CENARIOS:
        a = analises[codigo]
        for i, rid in enumerate(a["restricoes"]):
            vals = [float(v) for v in a["R_a"][i]]
            vals = vals + [None] * (6 - len(vals))
            mat_rows.append([codigo, rid, RESTRICOES_DESC[rid]] + vals + [float(a["d"][i])])
    end = 3 + len(mat_rows)
    ws.get_range(f"A4:J{end}").values = mat_rows
    corpo(ws.get_range(f"A4:J{end}"))
    ws.get_range(f"D4:J{end}").format.number_format = "0.0000"
    ws.get_range(f"A{end+2}:J{end+2}").merge()
    ws.get_range(f"A{end+2}").values = [[
        "Em cada cenário, u1…u6 seguem a ordem das variáveis ausentes indicada na aba CENARIOS_RANK."
    ]]
    ws.get_range(f"A{end+2}:J{end+2}").format = {"fill": COR_DOURADO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ajustar_colunas(ws, {"A": 10, "B": 15, "C": 56, "D": 10, "E": 10, "F": 10, "G": 10, "H": 10, "I": 10, "J": 16})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 6. DEPENDENCIA_PRIOR
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("DEPENDENCIA_PRIOR")
    aplicar_titulo(ws, "SISTEMA SUBDETERMINADO — DEPENDÊNCIA DE INFORMAÇÃO ADICIONAL", "G")
    headers = ["Estimativa inicial", "OIB inicial", "CF inicial", "OIB reconciliada", "CF reconciliado", "Resíduo da restrição", "RMSE vs publicado"]
    ws.get_range("A3:G3").values = [headers]
    cabecalho(ws.get_range("A3:G3"))

    # S2: GN_OIB - GN_CF = 270,8 (aprox.; d calculado a partir dos dados).
    a_s2 = analises["S2"]
    d_s2 = float(a_s2["d"][0])
    iniciais = [
        ("Estimativa A — valores 2024", np.array([1133.1, 1002.6])),
        ("Estimativa B — cenário alto", np.array([1500.0, 1200.0])),
        ("Estimativa C — cenário baixo", np.array([1200.0, 900.0])),
    ]
    dep_rows = []
    ref_s2 = X_REF[[VARIAVEIS.index("GN_OIB"), VARIAVEIS.index("GN_CF")]]
    for nome, x0 in iniciais:
        xr = reconciliar_duas_variaveis(x0, d_s2)
        resid = float(xr[0] - xr[1] - d_s2)
        rmse = float(np.sqrt(np.mean((xr - ref_s2) ** 2)))
        dep_rows.append([nome, float(x0[0]), float(x0[1]), float(xr[0]), float(xr[1]), resid, rmse])
    ws.get_range("A4:G6").values = dep_rows
    corpo(ws.get_range("A4:G6"))
    ws.get_range("B4:G6").format.number_format = "0.0000"

    info = [
        ["Cenário", "S2: GN_OIB e GN_CF ausentes; apenas BAL_GN disponível."],
        ["Equação", f"GN_OIB − GN_CF = {d_s2:.1f} mil tep, após mover T, P e Ajuste para o lado direito."],
        ["Conclusão", "Existem infinitos pares OIB/CF que satisfazem a mesma relação."],
        ["Demonstração", "Cada estimativa inicial produz uma solução reconciliada diferente, embora todas satisfaçam a restrição."],
        ["Significado", "A reconciliação com informação adicional não transforma um sistema subdeterminado em determinação pelas relações internas."],
        ["Regra", "Distinguir valor determinado pelas restrições de valor estimado/reconciliado com informação adicional."],
    ]
    ws.get_range("A9:B14").values = info
    corpo(ws.get_range("A9:B14"))
    ws.get_range("A9:A14").format = {"fill": COR_VERDE_CLARO, "font": {"name": FONTE, "bold": True}, "wrap_text": True}
    ajustar_colunas(ws, {"A": 34, "B": 20, "C": 20, "D": 22, "E": 22, "F": 21, "G": 22})

    # ------------------------------------------------------------------
    # 7. ARVORE_DECISAO
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("ARVORE_DECISAO")
    aplicar_titulo(ws, "ALGORITMO DE DETERMINAÇÃO ANTES DA ESTIMAÇÃO", "H")
    headers = ["Etapa", "Pergunta/Teste", "Cálculo", "Condição", "Decisão", "Classificação", "Próximo passo", "Referência"]
    ws.get_range("A3:H3").values = [headers]
    cabecalho(ws.get_range("A3:H3"))
    arvore = [
        [1, "Quais variáveis estão ausentes?", "Definir x_a", "n_a ≥ 1", "Particionar o sistema", "Ausente inicialmente", "Montar R_a e d", "Seção 3.7"],
        [2, "Quais restrições permanecem válidas?", "Selecionar relações físicas/contábeis", "—", "Montar R_a x_a = d", "—", "Calcular postos", "Narasimhan; Jordache (2000)"],
        [3, "posto([R_a|d]) = posto(R_a)?", "Teste de consistência", "NÃO", "Não há solução exata", "Sistema inconsistente", "Revisar dados ou usar aproximação explicitamente", "Álgebra linear"],
        [4, "posto(R_a) = n_a?", "Posto de R_a", "SIM e consistente", "Determinação exata única", "Variável determinável", "Resolver diretamente", "Stanley; Mah (1981); Crowe (1989)"],
        [5, "posto(R_a) < n_a?", "g = n_a − posto(R_a)", "SIM e consistente", "Sistema subdeterminado", "Não totalmente determinável", "Buscar informação independente", "Stanley; Mah (1981)"],
        [6, "Existe total agregado ou outra informação independente?", "Adicionar relação", "Posto aumenta", "Recalcular posto e consistência", "—", "Voltar às etapas 3–5", "BEES / fontes auxiliares"],
        [7, "Persistem graus de liberdade?", "g > 0", "SIM", "Estimação torna-se necessária", "Estimada", "Aplicar método + incerteza empírica", "Produtos 03 e 06"],
        [8, "Há informações incertas e restrições a satisfazer?", "Reconciliação WLS", "Quando aplicável", "Reconciliar", "Reconciliada", "Resolver sob R x=b", "Produtos 04 e 07"],
        [9, "Relatar resultado", "Registrar posto, consistência, g, fonte e método", "—", "Auditoria e rastreabilidade", "Metadado", "Aplicar à base estadual", "Metodologia da dissertação"],
    ]
    ws.get_range("A4:H12").values = arvore
    corpo(ws.get_range("A4:H12"))
    ajustar_colunas(ws, {"A": 8, "B": 38, "C": 28, "D": 22, "E": 28, "F": 26, "G": 35, "H": 31})
    ws.freeze_panes.freeze_rows(3)

    # ------------------------------------------------------------------
    # 8. RESULTADOS
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("RESULTADOS")
    aplicar_titulo(ws, "SÍNTESE CIENTÍFICA — PRODUTO 08", "B")
    resultados = [
        ["Resultado 1", "S1 e S4 confirmam que variáveis ausentes podem ser determinadas diretamente quando as relações independentes são suficientes e o sistema é consistente."],
        ["Resultado 2", "S2 demonstra que duas variáveis ausentes na mesma cadeia com uma única relação deixam g=1 e, portanto, infinitas soluções exatas."],
        ["Resultado 3", "S3 mostra que o total agregado de Consumo Final acrescenta a relação independente necessária e torna GN_OIB e GN_CF determináveis."],
        ["Resultado 4", "S5 permanece subdeterminado com quatro variáveis ausentes e apenas três relações independentes."],
        ["Resultado 5", "S6 torna-se determinável ao incorporar a relação independente de OIB total."],
        ["Resultado 6", "S7–S9 mostram que o número de equações, isoladamente, não garante determinação: em S9 há seis equações, posto(R_a)=5 e g=1."],
        ["Resultado 7", "Em S9, posto([R_a|d])=6 > posto(R_a)=5, evidenciando inconsistência associada à discrepância de 0,1 mil tep nos dados publicados."],
        ["Resultado 8", "S10 acrescenta uma informação externa independente: posto(R_a)=6 e g=0, mas posto([R_a|d])=7; a solução é única por mínimos quadrados, não uma determinação exata."],
        ["Decisão metodológica", "Verificar posto e consistência antes da estimação. Se a variável puder ser determinada pelas relações do balanço, sua estimação estatística é desnecessária."],
        ["Classificação operacional", "Dado disponível; variável ausente determinável; variável ausente ainda não determinável; valor estimado; valor reconciliado."],
        ["Implicação para Pernambuco", "A aplicação ao BEPE deve explorar inicialmente identidades e totais disponíveis; apenas os graus de liberdade remanescentes justificam estimação."],
        ["Implicação estatística", "Quando o sistema é subdeterminado, dados adicionais ou estimação externa são necessários para completar os graus de liberdade, com incerteza explicitada."],
        ["Contribuição", "O Produto 08 formaliza a etapa 'determinação pelas relações do balanço antes da estimação', integrada depois à quantificação de incerteza e à reconciliação."],
    ]
    ws.get_range(f"A3:B{2+len(resultados)}").values = resultados
    corpo(ws.get_range(f"A3:B{2+len(resultados)}"))
    ws.get_range(f"A3:A{2+len(resultados)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    ajustar_colunas(ws, {"A": 28, "B": 110})

    # ------------------------------------------------------------------
    # 9. REFERENCIAS_ABNT
    # ------------------------------------------------------------------
    ws = wb.worksheets.add("REFERENCIAS_ABNT")
    aplicar_titulo(ws, "REFERÊNCIAS ABNT — PRODUTO 08", "E")
    headers = ["Chave", "Citação", "Referência ABNT", "Uso", "URL/DOI"]
    ws.get_range("A3:E3").values = [headers]
    cabecalho(ws.get_range("A3:E3"))
    refs = [
        [
            "ARSP2026a", "(ARSP, 2026a)",
            "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026.",
            "Valores e totais do balanço de 2025.",
            "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf",
        ],
        [
            "NARASIMHAN2000", "(NARASIMHAN; JORDACHE, 2000)",
            "NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.",
            "Partição do sistema, reconciliação e tratamento de variáveis disponíveis e ausentes.",
            "",
        ],
        [
            "STANLEY1981", "(STANLEY; MAH, 1981)",
            "STANLEY, G. M.; MAH, R. S. H. Observability and redundancy in process data estimation. Chemical Engineering Science, v. 36, n. 2, p. 259–272, 1981. DOI: 10.1016/0009-2509(81)85004-X.",
            "Independência das relações e condição de determinação das variáveis ausentes.",
            "https://doi.org/10.1016/0009-2509(81)85004-X",
        ],
        [
            "CROWE1989", "(CROWE, 1989)",
            "CROWE, C. M. Observability and redundancy of process data for steady state reconciliation. Chemical Engineering Science, v. 44, n. 12, p. 2909–2917, 1989. DOI: 10.1016/0009-2509(89)85100-0.",
            "Análise estrutural de variáveis em sistemas de reconciliação.",
            "https://doi.org/10.1016/0009-2509(89)85100-0",
        ],
    ]
    ws.get_range(f"A4:E{3+len(refs)}").values = refs
    corpo(ws.get_range(f"A4:E{3+len(refs)}"))
    ajustar_colunas(ws, {"A": 18, "B": 28, "C": 100, "D": 55, "E": 58})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 08 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_08_Determinacao_Variaveis_BEES.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
