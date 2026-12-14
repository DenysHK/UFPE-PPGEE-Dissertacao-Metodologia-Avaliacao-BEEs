#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Produto 09 — Backtesting estadual do BEESP
==========================================

Dissertação:
    METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E
    RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS:
    validação em balanços consolidados e aplicação a Pernambuco.

Função na pesquisa
------------------
Validar, em base estadual distinta daquela usada no desenvolvimento preliminar,
os métodos temporais de estimação adotados na dissertação.

Base de validação
-----------------
Balanço Energético do Estado de São Paulo 2025, ano-base 2024
(SÃO PAULO, 2025b).

Séries:
    - Produção de energia primária
    - Importação de energia
    - Exportação de energia
    - Consumo final

Período-base:
    2015–2024

Lacunas controladas:
    2017–2022

Métodos:
    1. Persistência
    2. Interpolação linear
    3. Regressão linear local usando dois anos anteriores e dois posteriores

Métricas:
    MAE, RMSE, EM e WAPE

Convenção do erro:
    e = y_observado - y_estimado
    EM > 0 -> tendência de subestimação
    EM < 0 -> tendência de superestimação

Observação sobre a regressão local
----------------------------------
Como os quatro anos usados no ajuste estão simetricamente posicionados em torno
do ano mascarado (-2, -1, +1, +2), a previsão OLS no ponto central coincide com
a média aritmética das quatro observações. O script calcula a regressão de forma
explícita em Python e registra o valor resultante na planilha.

Uso:
    python Produto_09.py
    python Produto_09.py --output Produto_09_Backtesting_Estadual_BEESP.xlsx
"""

from __future__ import annotations

import argparse
from pathlib import Path
import math

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados de entrada — São Paulo (2025b)
# ---------------------------------------------------------------------------

ANOS = list(range(2015, 2025))

SERIES = {
    "Produção": {
        2015: 56993, 2016: 59931, 2017: 61363, 2018: 60110, 2019: 60017,
        2020: 57293, 2021: 51998, 2022: 52954, 2023: 58758, 2024: 52163,
    },
    "Importação": {
        2015: 49393, 2016: 44407, 2017: 44241, 2018: 36440, 2019: 37098,
        2020: 40437, 2021: 48643, 2022: 56980, 2023: 56052, 2024: 59823,
    },
    "Exportação": {
        2015: 26635, 2016: 28439, 2017: 31086, 2018: 21954, 2019: 21026,
        2020: 26436, 2021: 28693, 2022: 35037, 2023: 34589, 2024: 30125,
    },
    "Consumo final": {
        2015: 70261, 2016: 67947, 2017: 67513, 2018: 67240, 2019: 68453,
        2020: 65441, 2021: 64867, 2022: 68422, 2023: 72798, 2024: 75953,
    },
}

FONTE_SERIE = {
    "Produção": "BEESP 2025, Tabela 2.01, p. 27",
    "Importação": "BEESP 2025, Tabela 2.03, p. 28",
    "Exportação": "BEESP 2025, Tabela 2.04, p. 28; total sem eletricidade",
    "Consumo final": "BEESP 2025, Tabela 2.09, p. 31",
}

ANOS_MASCARADOS = list(range(2017, 2023))
METODOS = ["Persistência", "Interpolação linear", "Regressão linear local"]

# Identidade visual preservando o padrão dos produtos anteriores.
COR_VERDE = "#355E2F"
COR_VERDE_CLARO = "#EAF1E3"
COR_DOURADO = "#DDD9C4"
COR_BRANCO = "#FFFFFF"
COR_CINZA = "#F2F2F2"
FONTE = "Arial"


# ---------------------------------------------------------------------------
# Métodos estatísticos
# ---------------------------------------------------------------------------

def persistencia(serie: dict[int, float], ano: int) -> float:
    """Repete o valor do ano imediatamente anterior."""
    return float(serie[ano - 1])


def interpolacao_linear(serie: dict[int, float], ano: int) -> float:
    """Interpolação entre os anos adjacentes ao ano mascarado."""
    return (float(serie[ano - 1]) + float(serie[ano + 1])) / 2.0


def regressao_linear_local(serie: dict[int, float], ano: int) -> float:
    """
    Ajusta y = a + b*x aos anos ano-2, ano-1, ano+1 e ano+2
    e prediz y no ano mascarado.
    """
    xs = [ano - 2, ano - 1, ano + 1, ano + 2]
    ys = [float(serie[x]) for x in xs]
    x_bar = sum(xs) / len(xs)
    y_bar = sum(ys) / len(ys)
    num = sum((x - x_bar) * (y - y_bar) for x, y in zip(xs, ys))
    den = sum((x - x_bar) ** 2 for x in xs)
    b = num / den
    a = y_bar - b * x_bar
    return a + b * ano


def estimar(serie: dict[int, float], ano: int, metodo: str) -> float:
    if metodo == "Persistência":
        return persistencia(serie, ano)
    if metodo == "Interpolação linear":
        return interpolacao_linear(serie, ano)
    if metodo == "Regressão linear local":
        return regressao_linear_local(serie, ano)
    raise ValueError(f"Método desconhecido: {metodo}")


def metricas(erros: list[float], observados: list[float]) -> dict[str, float]:
    n = len(erros)
    mae = sum(abs(e) for e in erros) / n
    rmse = math.sqrt(sum(e * e for e in erros) / n)
    em = sum(erros) / n
    den = sum(abs(y) for y in observados)
    wape = 100.0 * sum(abs(e) for e in erros) / den if den else math.nan
    return {"MAE": mae, "RMSE": rmse, "EM": em, "WAPE": wape, "n": n}


def executar_backtesting():
    linhas = []
    for nome_serie, serie in SERIES.items():
        for ano in ANOS_MASCARADOS:
            real = float(serie[ano])
            estimativas = {m: estimar(serie, ano, m) for m in METODOS}
            erros = {m: real - estimativas[m] for m in METODOS}
            linhas.append({
                "serie": nome_serie,
                "ano": ano,
                "real": real,
                "ano_m2": ano - 2,
                "ano_m1": ano - 1,
                "ano_p1": ano + 1,
                "ano_p2": ano + 2,
                "valor_m2": float(serie[ano - 2]),
                "valor_m1": float(serie[ano - 1]),
                "valor_p1": float(serie[ano + 1]),
                "valor_p2": float(serie[ano + 2]),
                "estimativas": estimativas,
                "erros": erros,
            })

    resumo = {}
    for nome_serie in SERIES:
        for metodo in METODOS:
            sub = [r for r in linhas if r["serie"] == nome_serie]
            erros = [r["erros"][metodo] for r in sub]
            obs = [r["real"] for r in sub]
            resumo[(nome_serie, metodo)] = metricas(erros, obs)

    agregado = {}
    for metodo in METODOS:
        erros = [r["erros"][metodo] for r in linhas]
        obs = [r["real"] for r in linhas]
        agregado[metodo] = metricas(erros, obs)

    return linhas, resumo, agregado


# ---------------------------------------------------------------------------
# Formatação
# ---------------------------------------------------------------------------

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
    }


def corpo(rng) -> None:
    rng.format = {
        "font": {"name": FONTE, "size": 10},
        "vertical_alignment": "top",
        "wrap_text": True,
    }


def ajustar_colunas(ws, larguras: dict[str, float]) -> None:
    for col, largura in larguras.items():
        ws.get_range(f"{col}:{col}").format.column_width = largura


# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------

def construir_workbook():
    linhas, resumo, agregado = executar_backtesting()

    # Verificações numéricas que correspondem à Tabela 7 da dissertação.
    esperados = {
        "Persistência": (3168.2916666666665, 4276.6471826654115, 527.875, 6.478340214459395),
        "Interpolação linear": (2224.9375, 2688.6995094438003, -110.9375, 4.549423979034574),
        "Regressão linear local": (2950.03125, 3600.041733337384, -542.1979166666666, 6.03205389259309),
    }
    for metodo, vals in esperados.items():
        obt = agregado[metodo]
        for chave, esperado in zip(("MAE", "RMSE", "EM", "WAPE"), vals):
            if abs(obt[chave] - esperado) > 1e-9:
                raise AssertionError(f"{metodo} {chave}: {obt[chave]} != {esperado}")

    wb = Workbook.create()

    # 1. LEIA-ME
    ws = wb.worksheets.add("LEIA-ME")
    aplicar_titulo(ws, "PRODUTO 09 — BACKTESTING ESTADUAL DO BEESP", "B")
    leia = [
        ["Objetivo", "Validar de forma independente os métodos de estimação temporal em uma base estadual distinta daquela utilizada no desenvolvimento e na avaliação preliminar."],
        ["Fonte", "Balanço Energético do Estado de São Paulo 2025: ano-base 2024 — São Paulo (2025b)."],
        ["Função na pesquisa", "O BEESP constitui a base de validação dos métodos de estimação; o BEES foi utilizado no desenvolvimento e na avaliação preliminar."],
        ["Séries", "Produção de energia primária; Importação de energia; Exportação de energia; Consumo final."],
        ["Período-base", "2015 a 2024."],
        ["Experimento", "Supressão controlada dos anos de 2017 a 2022. Cada valor conhecido é temporariamente retirado e reconstruído sem uso do valor real."],
        ["Métodos", "Persistência; interpolação linear; regressão linear local com dois anos anteriores e dois posteriores."],
        ["Regressão local", "Como os quatro anos estão simetricamente posicionados ao redor do ano mascarado, a previsão linear no centro coincide com a média das quatro observações usadas; o script calcula o ajuste explicitamente."],
        ["Amostra", "4 séries × 6 anos mascarados = 24 casos de validação por método."],
        ["Métricas", "MAE, RMSE, EM e WAPE, conforme a metodologia final da dissertação."],
        ["Convenção do erro", "e = observado − estimado. EM > 0 indica tendência de subestimação; EM < 0 indica tendência de superestimação."],
        ["Unidade", "10³ tep (mil tep)."],
        ["Nota sobre exportação", "A série corresponde ao total da Tabela 2.04 do BEESP; a publicação informa que o total desconsidera eletricidade."],
        ["Resultado principal", "A interpolação linear apresentou os menores MAE, RMSE e WAPE agregados e EM mais próximo de zero."],
        ["Uso na dissertação", "Seções 5.7 e 5.8 — validação com o Balanço Energético do Estado de São Paulo; resultados consolidados na Tabela 7."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
        "vertical_alignment": "top",
    }
    ajustar_colunas(ws, {"A": 27, "B": 112})
    ws.freeze_panes.freeze_rows(2)

    # 2. BASE_BEESP
    ws = wb.worksheets.add("BASE_BEESP")
    aplicar_titulo(ws, "BEESP 2025 — SÉRIES ESTADUAIS UTILIZADAS NO BACKTESTING (10³ tep)", "L")
    headers = ["Série"] + ANOS + ["Fonte / observação"]
    ws.get_range("A3:L3").values = [headers]
    cabecalho(ws.get_range("A3:L3"))
    base_rows = []
    for nome, serie in SERIES.items():
        base_rows.append([nome] + [serie[a] for a in ANOS] + [FONTE_SERIE[nome]])
    ws.get_range("A4:L7").values = base_rows
    corpo(ws.get_range("A4:L7"))
    ws.get_range("B4:K7").format.number_format = "#,##0"
    ws.get_range("A10:B13").values = [
        ["Fonte oficial", "SÃO PAULO (Estado). Secretaria de Meio Ambiente, Infraestrutura e Logística. Balanço Energético do Estado de São Paulo 2025: ano base 2024. São Paulo: SEMIL, 2025b."],
        ["Página institucional", "https://semil.sp.gov.br/sem/balanco-energetico-do-estado-de-sao-paulo/"],
        ["Acesso na dissertação", "19 nov. 2026"],
        ["Unidade", "10³ tep (mil tep)"],
    ]
    corpo(ws.get_range("A10:B13"))
    ws.get_range("A10:A13").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
    }
    ajustar_colunas(ws, {"A": 22, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "J": 13, "K": 13, "L": 42})
    ws.freeze_panes.freeze_rows(3)

    # 3. BACKTEST_SP
    ws = wb.worksheets.add("BACKTEST_SP")
    aplicar_titulo(ws, "EXPERIMENTO DE VALIDAÇÃO — ANOS TEMPORARIAMENTE RETIRADOS (2017–2022)", "W")
    headers = [
        "Série","Ano mascarado","Valor real","Ano -2","Ano -1","Ano +1","Ano +2",
        "Valor -2","Valor -1","Valor +1","Valor +2",
        "Persistência","Interpolação","Regressão local",
        "Erro Persist.","Erro Interp.","Erro Reg.",
        "|Erro Persist.|","|Erro Interp.|","|Erro Reg.|",
        "Erro² Persist.","Erro² Interp.","Erro² Reg."
    ]
    ws.get_range("A3:W3").values = [headers]
    cabecalho(ws.get_range("A3:W3"))

    out_rows = []
    for r in linhas:
        ep = r["estimativas"]["Persistência"]
        ei = r["estimativas"]["Interpolação linear"]
        er = r["estimativas"]["Regressão linear local"]
        e_p = r["erros"]["Persistência"]
        e_i = r["erros"]["Interpolação linear"]
        e_r = r["erros"]["Regressão linear local"]
        out_rows.append([
            r["serie"], r["ano"], r["real"],
            r["ano_m2"], r["ano_m1"], r["ano_p1"], r["ano_p2"],
            r["valor_m2"], r["valor_m1"], r["valor_p1"], r["valor_p2"],
            ep, ei, er,
            e_p, e_i, e_r,
            abs(e_p), abs(e_i), abs(e_r),
            e_p**2, e_i**2, e_r**2
        ])
    ws.get_range("A4:W27").values = out_rows
    corpo(ws.get_range("A4:W27"))
    ws.get_range("B4:W27").format.number_format = "#,##0.00"
    ws.get_range("B4:G27").format.number_format = "0"
    ws.get_range("C4:C27").format.number_format = "#,##0"
    ws.get_range("H4:K27").format.number_format = "#,##0"
    ws.freeze_panes.freeze_rows(3)
    ajustar_colunas(ws, {
        "A": 19, "B": 13, "C": 14, "D": 10, "E": 10, "F": 10, "G": 10,
        "H": 13, "I": 13, "J": 13, "K": 13, "L": 15, "M": 15, "N": 17,
        "O": 14, "P": 14, "Q": 14, "R": 15, "S": 15, "T": 15,
        "U": 16, "V": 16, "W": 16
    })

    # 4. RESUMO_METRICAS
    ws = wb.worksheets.add("RESUMO_METRICAS")
    aplicar_titulo(ws, "RESULTADOS DO BACKTESTING — 24 CASOS POR MÉTODO", "G")
    headers = ["Série","Método","MAE (mil tep)","RMSE (mil tep)","EM (mil tep)","WAPE (%)","n"]
    ws.get_range("A3:G3").values = [headers]
    cabecalho(ws.get_range("A3:G3"))

    resumo_rows = []
    for nome in SERIES:
        for metodo in METODOS:
            m = resumo[(nome, metodo)]
            resumo_rows.append([nome, metodo, m["MAE"], m["RMSE"], m["EM"], m["WAPE"], m["n"]])
    ws.get_range("A4:G15").values = resumo_rows
    corpo(ws.get_range("A4:G15"))

    ws.get_range("A17:G17").merge()
    ws.get_range("A17").values = [["RESULTADO AGREGADO"]]
    ws.get_range("A17:G17").format = {
        "fill": COR_DOURADO,
        "font": {"name": FONTE, "bold": True},
        "horizontal_alignment": "center",
    }
    agg_rows = []
    for metodo in METODOS:
        m = agregado[metodo]
        agg_rows.append(["Conjunto completo", metodo, m["MAE"], m["RMSE"], m["EM"], m["WAPE"], m["n"]])
    ws.get_range("A18:G20").values = agg_rows
    corpo(ws.get_range("A18:G20"))
    ws.get_range("C4:F20").format.number_format = "#,##0.00"
    ws.get_range("G4:G20").format.number_format = "0"

    # Destacar o melhor resultado agregado.
    ws.get_range("A19:G19").format.fill = COR_VERDE_CLARO

    ajustar_colunas(ws, {"A": 22, "B": 27, "C": 17, "D": 18, "E": 17, "F": 14, "G": 8})
    ws.freeze_panes.freeze_rows(3)

    # 5. RESULTADOS
    ws = wb.worksheets.add("RESULTADOS")
    aplicar_titulo(ws, "SÍNTESE DOS RESULTADOS — VALIDAÇÃO INDEPENDENTE EM SÃO PAULO", "B")
    p = agregado["Persistência"]
    i = agregado["Interpolação linear"]
    r = agregado["Regressão linear local"]
    red_mae = 100 * (p["MAE"] - i["MAE"]) / p["MAE"]
    red_rmse = 100 * (p["RMSE"] - i["RMSE"]) / p["RMSE"]

    resultados = [
        ["Resultado 1", f"A interpolação linear apresentou o menor MAE agregado: {i['MAE']:.2f} mil tep."],
        ["Resultado 2", f"A interpolação linear apresentou o menor RMSE agregado: {i['RMSE']:.2f} mil tep."],
        ["Resultado 3", f"O WAPE agregado da interpolação foi {i['WAPE']:.2f}%."],
        ["Resultado 4", f"Em relação à persistência, a interpolação reduziu o MAE em {red_mae:.1f}% e o RMSE em {red_rmse:.1f}%."],
        ["Resultado 5", "A interpolação apresentou os menores MAE, RMSE e WAPE nas quatro séries avaliadas."],
        ["Resultado 6", f"O EM agregado foi {i['EM']:.2f} mil tep para interpolação, {p['EM']:.2f} para persistência e {r['EM']:.2f} para regressão local."],
        ["Interpretação", "A validação em uma base estadual distinta confirmou o bom desempenho agregado da interpolação para as lacunas internas analisadas; a seleção do método, contudo, deve continuar condicionada à série e à posição da lacuna."],
        ["Relação com a avaliação preliminar", "Nos dois balanços avaliados, a interpolação linear apresentou o menor erro agregado para lacunas internas, embora o BEES tenha mostrado variação do melhor método entre as séries."],
    ]
    ws.get_range(f"A3:B{2+len(resultados)}").values = resultados
    corpo(ws.get_range(f"A3:B{2+len(resultados)}"))
    ws.get_range(f"A3:A{2+len(resultados)}").format = {
        "fill": COR_VERDE_CLARO,
        "font": {"name": FONTE, "bold": True},
        "wrap_text": True,
    }
    ajustar_colunas(ws, {"A": 31, "B": 110})

    # 6. REFERENCIAS_ABNT
    ws = wb.worksheets.add("REFERENCIAS_ABNT")
    aplicar_titulo(ws, "REFERÊNCIAS E FONTES — PRODUTO 09", "E")
    headers = ["Chave","Citação","Referência ABNT","Uso","URL"]
    ws.get_range("A3:E3").values = [headers]
    cabecalho(ws.get_range("A3:E3"))

    refs = [
        [
            "SP2025b",
            "(SÃO PAULO, 2025b)",
            "SÃO PAULO (Estado). Secretaria de Meio Ambiente, Infraestrutura e Logística. Balanço Energético do Estado de São Paulo 2025: ano base 2024. São Paulo: SEMIL, 2025b. Acesso em: 19 nov. 2026.",
            "Base estadual da validação; Tabelas 2.01, 2.03, 2.04 e 2.09.",
            "https://semil.sp.gov.br/sem/balanco-energetico-do-estado-de-sao-paulo/",
        ],
        [
            "HYNDMAN2021",
            "(HYNDMAN; ATHANASOPOULOS, 2021)",
            "HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021. Acesso em: 20 nov. 2026.",
            "Fundamentação dos métodos temporais e avaliação retrospectiva.",
            "https://otexts.com/fpp3/",
        ],
        [
            "KABBAZ2026",
            "(KABBAZ, 2026)",
            "KABBAZ, Denys Haluli. UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs. GitHub, 2026. Acesso em: 21 nov. 2026.",
            "Repositório dos produtos computacionais da dissertação.",
            "https://github.com/DenysHK/UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs",
        ],
    ]
    ws.get_range(f"A4:E{3+len(refs)}").values = refs
    corpo(ws.get_range(f"A4:E{3+len(refs)}"))
    ajustar_colunas(ws, {"A": 16, "B": 27, "C": 100, "D": 55, "E": 65})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 09 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_09_Backtesting_Estadual_BEESP.xlsx",
        help="Arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    destino = Path(args.output)
    wb = construir_workbook()
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
