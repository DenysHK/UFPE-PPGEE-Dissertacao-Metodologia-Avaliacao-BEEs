# -*- coding: utf-8 -*-
"""
Produto_05.py
=============
Gerador do Produto 05 — Pipeline multicélula no BEES (versão alinhada à Dissertação v16).

Finalidade
----------
Demonstrar, em três cadeias energéticas, a integração entre:
1) lacuna controlada;
2) estimação inicial por persistência;
3) incertezas/ponderações preliminares;
4) restrição física do balanço;
5) reconciliação WLS;
6) comparação com o valor conhecido.

O Produto 05 é uma etapa intermediária da dissertação. Os pesos Q1–Q4 são
hipóteses experimentais. A versão final da metodologia substitui a incerteza
arbitrária da variável estimada por medidas empíricas derivadas do backtesting
(Produto 06) e avalia as estratégias por Monte Carlo no Produto 07.

Nota sobre o Monte Carlo histórico
----------------------------------
A planilha original do Produto 05 contém os resultados de um Monte Carlo com
5.000 repetições por cadeia, mas não registra a semente aleatória. Para não
inventar uma semente e modificar os resultados históricos, este script preserva
o resumo publicado nessa planilha e documenta explicitamente essa limitação.
A avaliação final da dissertação (Produto 07 / Apêndice B) possui delineamento
e parâmetros reprodutíveis próprios.
"""

from math import sqrt
from pathlib import Path
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent
OUTPUT = BASE_DIR / "Produto_05_Pipeline_Multicelula_BEES.xlsx"
# ---------------------------------------------------------------------
# 1. BASE OFICIAL — MATRIZES BEES 2024 E 2025
# ---------------------------------------------------------------------

URL_BEES = "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf"

VARIAVEIS = ["Oferta Interna Bruta", "Total Transformação", "Perdas", "Consumo Final", "Ajustes"]
R = [1, 1, 1, -1, 1]

BASE = {
    "Gás Natural": {
        "2024": [1133.1, -179.2, 0.0, 1002.6, 30.1],
        "2025": [1422.4, -341.7, 0.0, 1151.5, 70.9],
        "mascarada": 0,
    },
    "Gasolina": {
        "2024": [599.4, 0.0, 0.0, 599.4, 0.0],
        "2025": [627.2, 0.0, 0.0, 627.2, 0.0],
        "mascarada": 3,
    },
    "Eletricidade": {
        "2024": [916.8, 583.5, -135.1, 1391.3, 48.6],
        "2025": [901.0, 625.9, -136.1, 1468.4, 77.6],
        "mascarada": 1,
    },
}

# Classes preliminares do Produto 05.
CLASSES = {
    "Q1 — observado principal": (0.01, 5.0),
    "Q2 — perdas": (0.05, 3.0),
    "Q3 — ajuste residual": (0.20, 5.0),
    "Q4 — estimado por persistência": (0.15, 10.0),
}

def classe_para(indice, mascarado):
    if mascarado:
        return "Q4 — estimado por persistência"
    if VARIAVEIS[indice] == "Perdas":
        return "Q2 — perdas"
    if VARIAVEIS[indice] == "Ajustes":
        return "Q3 — ajuste residual"
    return "Q1 — observado principal"

def sigma(valor, classe):
    cv, piso = CLASSES[classe]
    return max(abs(valor) * cv, piso)

def reconciliar(x0, sigmas):
    """WLS linear para uma única restrição R x = 0."""
    residuo = sum(r*x for r,x in zip(R,x0))
    denom = sum((s**2)*(r**2) for s,r in zip(sigmas,R))
    delta = [-(s**2)*r*residuo/denom for s,r in zip(sigmas,R)]
    xr = [x+d for x,d in zip(x0,delta)]
    return residuo, denom, delta, xr

# ---------------------------------------------------------------------
# 2. EXPERIMENTO DETERMINÍSTICO
# ---------------------------------------------------------------------

DET = {}
for energetico, d in BASE.items():
    x_ini = d["2025"][:]
    idx = d["mascarada"]
    x_ini[idx] = d["2024"][idx]  # persistência
    classes = [classe_para(i, i == idx) for i in range(5)]
    sigmas = [sigma(x_ini[i], classes[i]) for i in range(5)]
    residuo, denom, delta, xr = reconciliar(x_ini, sigmas)
    erro_ini = [y-x for y,x in zip(d["2025"], x_ini)]
    erro_rec = [y-x for y,x in zip(d["2025"], xr)]
    rmse_ini = sqrt(sum(e*e for e in erro_ini)/5)
    rmse_rec = sqrt(sum(e*e for e in erro_rec)/5)
    DET[energetico] = {
        "x_ini": x_ini, "classes": classes, "sigmas": sigmas,
        "residuo": residuo, "denom": denom, "delta": delta, "xr": xr,
        "erro_ini": erro_ini, "erro_rec": erro_rec,
        "rmse_ini": rmse_ini, "rmse_rec": rmse_rec,
    }

# ---------------------------------------------------------------------
# 3. RESUMO HISTÓRICO DO MONTE CARLO DO PRODUTO 05
# ---------------------------------------------------------------------
# Preservado exatamente do XLSX fornecido. A semente não constava no arquivo.

MC = {
    "Gás Natural": {
        "rmse_ini": 94.50468459141777, "rmse_rec": 24.323583139580055,
        "mae_ini": 46.14106335342044, "mae_rec": 15.43280971680331,
        "fech_ini": 200.28264129050132, "fech_rec": 1.2829062256969336e-13,
        "n": 5000,
    },
    "Gasolina": {
        "rmse_ini": 13.200366719949127, "rmse_rec": 6.255781002240744,
        "mae_ini": 8.646405091665406, "mae_rec": 4.648754290378285,
        "fech_ini": 27.849657416594866, "fech_rec": 6.411079930823683e-14,
        "n": 5000,
    },
    "Eletricidade": {
        "rmse_ini": 22.310689124140612, "rmse_rec": 13.201851207038292,
        "mae_ini": 13.627816471957974, "mae_rec": 9.60763965053441,
        "fech_ini": 40.069086696523684, "fech_rec": 1.350308309611137e-13,
        "n": 5000,
    },
}
MC["CONJUNTO"] = {
    "rmse_ini": 56.577828226430846, "rmse_rec": 16.381497367343414,
    "mae_ini": 22.80509497234794, "mae_rec": 9.896401219238669,
    "fech_ini": 89.40046180120663, "fech_rec": 1.0914408427968129e-13,
    "n": 15000,
}
CONTAGENS_MASCARA = [
    ["Gás Natural","Oferta Interna Bruta",1675],
    ["Gás Natural","Total Transformação",1676],
    ["Gás Natural","Consumo Final",1649],
    ["Gasolina","Oferta Interna Bruta",2518],
    ["Gasolina","Consumo Final",2482],
    ["Eletricidade","Oferta Interna Bruta",1289],
    ["Eletricidade","Total Transformação",1276],
    ["Eletricidade","Perdas",1230],
    ["Eletricidade","Consumo Final",1205],
]

# ---------------------------------------------------------------------
# 4. ESTILO
# ---------------------------------------------------------------------

VERDE = "#4F5D3A"
VERDE_MEDIO = "#7A8A5A"
VERDE_CLARO = "#E9EEDF"
DOURADO = "#C4A35A"
BRANCO = "#FFFFFF"

TITLE_FMT = {
    "fill": VERDE,
    "font": {"bold": True, "color": BRANCO, "name": "Arial", "size": 13},
    "horizontal_alignment": "center", "vertical_alignment": "center",
    "wrap_text": True,
}
HEADER_FMT = {
    "fill": VERDE_MEDIO,
    "font": {"bold": True, "color": BRANCO, "name": "Arial", "size": 9.2},
    "horizontal_alignment": "center", "vertical_alignment": "center",
    "wrap_text": True,
}
LABEL_FMT = {
    "fill": VERDE_CLARO,
    "font": {"bold": True, "color": VERDE, "name": "Arial", "size": 11},
    "vertical_alignment": "top",
}
BODY_FMT = {"font": {"name": "Arial", "size": 10}, "vertical_alignment": "top", "wrap_text": True}
SECTION_FMT = {
    "fill": DOURADO, "font": {"bold": True, "name": "Arial", "size": 11},
    "horizontal_alignment": "center", "vertical_alignment": "center",
}

def basefmt(ws, area):
    ws.get_range(area).format.font = {"name": "Arial", "size": 10}
    ws.get_range(area).format.vertical_alignment = "center"

wb = Workbook.create()

# ---------------------------------------------------------------------
# 5. LEIA-ME
# ---------------------------------------------------------------------
ws = wb.worksheets.add("LEIA-ME")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["PRODUTO 05 — PIPELINE MULTICÉLULA: ESTIMAÇÃO → PESOS → RECONCILIAÇÃO"]]
ws.get_range("A1:H1").format = TITLE_FMT
dados = [
    ["Objetivo","Integrar, em um único experimento, lacunas controladas, estimação temporal, classes preliminares de qualidade, pesos estatísticos e reconciliação física para três cadeias energéticas."],
    ["Cadeias","Gás Natural, Gasolina e Eletricidade."],
    ["Base","Matrizes consolidadas do BEES 2024 e 2025 (10³ tep), publicadas no BEES 2026."],
    ["Variáveis por cadeia","Oferta Interna Bruta (OIB), Total Transformação (T), Perdas (Perd), Consumo Final (CF) e Ajustes (Aj)."],
    ["Restrição","OIB + T + Perd − CF + Aj = 0, usando os sinais da matriz publicada."],
    ["Lacunas controladas","GN: OIB 2025 ocultada; Gasolina: CF 2025 ocultado; Eletricidade: Transformação 2025 ocultada."],
    ["Estimação inicial","Persistência temporal: a célula ocultada recebe inicialmente o valor publicado em 2024."],
    ["Pesos preliminares","Classes Q1–Q4 com CV e piso de σ definidos apenas para este experimento. Não são incertezas oficiais da ARSP e não constituem os pesos finais da dissertação."],
    ["Reconciliação","WLS linear por cadeia: minₓ (x−x̂)ᵀ P (x−x̂), sujeito a R x = b (b = 0); P = C⁻¹."],
    ["Validação","O registro publicado de 2025 é a referência. Erro = observado − estimado, conforme a Equação (4) da dissertação."],
    ["Monte Carlo histórico","5.000 repetições por cadeia. A planilha original registra o resumo, mas não a semente; por isso os valores são preservados como resultado histórico do Produto 05."],
    ["Resultado agregado","RMSE multicélula: 56,58 → 16,38 mil tep; redução de 71,0% sob as hipóteses preliminares do experimento."],
    ["Cuidado científico","Experimento preliminar controlado. Não valida as classes de incerteza nem demonstra exatidão em dados reais não observados."],
]
ws.get_range("A3:B15").values = dados
ws.get_range("A3:A15").format = LABEL_FMT
ws.get_range("B3:B15").format = BODY_FMT
ws.merge_cells("A17:H17")
ws.get_range("A17").values = [["RESULTADO CENTRAL"]]
ws.get_range("A17:H17").format = SECTION_FMT
centro = [
    ["Gás Natural","RMSE Monte Carlo histórico: 94,50 → 24,32 mil tep."],
    ["Gasolina","RMSE Monte Carlo histórico: 13,20 → 6,26 mil tep."],
    ["Eletricidade","RMSE Monte Carlo histórico: 22,31 → 13,20 mil tep."],
    ["Conjunto","RMSE: 56,58 → 16,38 mil tep; MAE: 22,81 → 9,90 mil tep."],
    ["Interpretação","A restrição física fornece informação adicional e, quando os pesos são compatíveis com o modelo simulado, pode corrigir parte relevante do erro introduzido por lacunas e perturbações."],
    ["Relação com a versão final","Nos Produtos 06–07, a incerteza da variável estimada passa a ser fundamentada empiricamente pelo backtesting; o experimento final usa 30.000 realizações."],
]
ws.get_range("A19:B24").values = centro
ws.get_range("A19:A24").format = LABEL_FMT
ws.get_range("B19:B24").format = BODY_FMT
ws.get_range("A:A").format.column_width = 28
ws.get_range("B:B").format.column_width = 105

# ---------------------------------------------------------------------
# 6. BASE_MULTICELULA
# ---------------------------------------------------------------------
ws = wb.worksheets.add("BASE_MULTICELULA")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["BASE MULTICÉLULA OFICIAL — BEES 2024 E 2025 (10³ tep)"]]
ws.get_range("A1:H1").format = TITLE_FMT
ws.get_range("A3:H3").values = [["Energético","Variável","Coeficiente R","2024","2025 (referência)","Diferença 2025−2024","Fonte/Página","URL"]]
ws.get_range("A3:H3").format = HEADER_FMT
rr=4
for en,d in BASE.items():
    for i,var in enumerate(VARIAVEIS):
        ws.get_range(f"A{rr}:H{rr}").values = [[
            en,var,R[i],d["2024"][i],d["2025"][i],d["2025"][i]-d["2024"][i],
            "BEES 2026, matrizes 9.17 (p. 73) e 9.18 (p. 74)",URL_BEES
        ]]
        rr+=1
ws.get_range("A22:B27").values = [
    ["Nota de origem","Os valores foram transcritos das matrizes consolidadas de 2024 e 2025 do relatório oficial BEES 2026."],
    ["Série consolidada","A ARSP também disponibiliza o arquivo XLSX 'Balanços Consolidados ES (mil tep) 2008 a 2025'."],
    ["Atualização informada no arquivo original","23/10/2026."],
    ["Escopo deste produto","O Produto 05 utiliza células selecionadas para testar o tratamento multicélula; a avaliação histórica dos pesos é desenvolvida no Produto 06."],
    ["Sinais","Transformações e perdas podem ser negativas na matriz; a equação utiliza os sinais publicados."],
    ["Unidade","10³ tep (mil tep)."],
]
ws.get_range("A22:A27").format = LABEL_FMT
ws.get_range("B22:B27").format = BODY_FMT
basefmt(ws,"A4:H18")
ws.get_range("A:B").format.column_width = 30
ws.get_range("C:F").format.column_width = 18
ws.get_range("G:G").format.column_width = 55
ws.get_range("H:H").format.column_width = 65
ws.freeze_panes.freeze_rows(3)

# ---------------------------------------------------------------------
# 7. CLASSES_PESOS
# ---------------------------------------------------------------------
ws = wb.worksheets.add("CLASSES_PESOS")
ws.merge_cells("A1:G1")
ws.get_range("A1").values = [["CLASSES PRELIMINARES DE QUALIDADE E PESOS — HIPÓTESES DO PRODUTO 05"]]
ws.get_range("A1:G1").format = TITLE_FMT
ws.get_range("A3:G3").values = [["Classe","Uso","CV assumido","Piso σ (mil tep)","Fórmula σ","Peso Pᵢᵢ","Status na dissertação"]]
ws.get_range("A3:G3").format = HEADER_FMT
rows = [
    ["Q1 — observado principal","Valor observado/publicado de fluxo principal",0.01,5,"σ = max(|x|×CV; piso)","Pᵢᵢ = 1/σᵢ²","Critério mantido para dados observados no experimento final."],
    ["Q2 — perdas","Perdas",0.05,3,"σ = max(|x|×CV; piso)","Pᵢᵢ = 1/σᵢ²","Critério mantido para perdas no experimento final."],
    ["Q3 — ajuste residual","Linha Ajustes",0.20,5,"σ = max(|x|×CV; piso)","Pᵢᵢ = 1/σᵢ²","Hipótese preliminar; no experimento final os Ajustes são mantidos fixos."],
    ["Q4 — estimado por persistência","Célula mascarada, inicialmente estimada pelo valor de 2024",0.15,10,"σ = max(|x|×CV; piso)","Pᵢᵢ = 1/σᵢ²","Hipótese preliminar; substituída por incerteza empírica no Produto 06."],
]
ws.get_range("A4:G7").values = rows
basefmt(ws,"A4:G7")
ws.get_range("A10:B14").values = [
    ["Por que classes?","A reconciliação ponderada requer uma medida de confiabilidade; neste produto, as classes permitem testar a mecânica antes da calibração empírica."],
    ["Q1","Representa as informações observadas principais do piloto."],
    ["Q2","Perdas recebem hipótese de maior incerteza relativa e piso de 3 mil tep."],
    ["Q3","A linha Ajustes participa da versão preliminar, mas é mantida fixa no experimento final da dissertação."],
    ["Q4","A variável mascarada recebe maior σ nesta etapa; posteriormente o σ passa a ser derivado do backtesting."],
]
ws.get_range("A10:A14").format = LABEL_FMT
ws.get_range("B10:B14").format = BODY_FMT
ws.get_range("A:A").format.column_width = 34
ws.get_range("B:B").format.column_width = 52
ws.get_range("C:G").format.column_width = 25

# ---------------------------------------------------------------------
# 8. CENARIO_DETERMINISTICO
# ---------------------------------------------------------------------
ws = wb.worksheets.add("CENARIO_DETERMINISTICO")
ws.merge_cells("A1:R1")
ws.get_range("A1").values = [["EXPERIMENTO DETERMINÍSTICO — UMA CÉLULA OCULTA POR CADEIA"]]
ws.get_range("A1:R1").format = TITLE_FMT
headers = ["Energético","Variável","Rᵢ","2024","2025 referência","Status","Valor inicial x̂",
           "Classe","CV","Piso σ","σ","Rᵢ·x̂","Resíduo da cadeia","Σσ²R²","Δx WLS",
           "Valor reconciliado","Erro inicial (obs. − est.)","Erro reconc. (obs. − rec.)"]
ws.get_range("A3:R3").values = [headers]
ws.get_range("A3:R3").format = HEADER_FMT

starts = {"Gás Natural":4,"Gasolina":11,"Eletricidade":18}
for en,start in starts.items():
    d=BASE[en]; det=DET[en]; idx=d["mascarada"]
    for j,var in enumerate(VARIAVEIS):
        r=start+j
        masked=(j==idx)
        classe=det["classes"][j]
        cv,piso=CLASSES[classe]
        status="MASCARADO → estimado por 2024" if masked else "OBSERVADO 2025"
        ws.get_range(f"A{r}:J{r}").values = [[
            en,var,R[j],d["2024"][j],d["2025"][j],status,det["x_ini"][j],
            classe,cv,piso
        ]]
        ws.get_range(f"K{r}").formulas = [[f"=MAX(ABS(G{r})*I{r},J{r})"]]
        ws.get_range(f"L{r}").formulas = [[f"=C{r}*G{r}"]]
        ws.get_range(f"M{r}").formulas = [[f"=SUM(L{start}:L{start+4})"]]
        ws.get_range(f"N{r}").formulas = [[f"=SUMPRODUCT(K{start}:K{start+4},K{start}:K{start+4},C{start}:C{start+4},C{start}:C{start+4})"]]
        ws.get_range(f"O{r}").formulas = [[f"=-(K{r}^2)*C{r}*M{r}/N{r}"]]
        ws.get_range(f"P{r}").formulas = [[f"=G{r}+O{r}"]]
        ws.get_range(f"Q{r}").formulas = [[f"=E{r}-G{r}"]]
        ws.get_range(f"R{r}").formulas = [[f"=E{r}-P{r}"]]
    sr=start+5
    ws.get_range(f"A{sr}").values = [[en+" — resumo"]]
    ws.get_range(f"M{sr}").formulas = [[f"=M{start}"]]
    ws.get_range(f"P{sr}").formulas = [[f"=SUMPRODUCT(C{start}:C{start+4},P{start}:P{start+4})"]]
    ws.get_range(f"Q{sr}").formulas = [[f"=SQRT(SUMSQ(Q{start}:Q{start+4})/5)"]]
    ws.get_range(f"R{sr}").formulas = [[f"=SQRT(SUMSQ(R{start}:R{start+4})/5)"]]

basefmt(ws,"A4:R23")
ws.get_range("A:B").format.column_width = 28
ws.get_range("C:E").format.column_width = 16
ws.get_range("F:F").format.column_width = 29
ws.get_range("G:R").format.column_width = 18
ws.get_range("D4:R23").format.number_format = "0.0000"
ws.freeze_panes.freeze_rows(3)

# ---------------------------------------------------------------------
# 9. RESULTADOS_DET
# ---------------------------------------------------------------------
ws = wb.worksheets.add("RESULTADOS_DET")
ws.merge_cells("A1:J1")
ws.get_range("A1").values = [["RESULTADOS — EXPERIMENTO DETERMINÍSTICO"]]
ws.get_range("A1:J1").format = TITLE_FMT
ws.get_range("A3:J3").values = [["Energético","Célula mascarada","Valor verdadeiro","Estimativa 2024","Valor reconciliado","Erro abs. inicial","Erro abs. reconc.","RMSE vetor inicial","RMSE vetor reconc.","Redução RMSE (%)"]]
ws.get_range("A3:J3").format = HEADER_FMT
for r,(en,d) in enumerate(BASE.items(),start=4):
    idx=d["mascarada"]; det=DET[en]
    ws.get_range(f"A{r}:J{r}").values = [[
        en,VARIAVEIS[idx],d["2025"][idx],d["2024"][idx],det["xr"][idx],
        abs(det["erro_ini"][idx]),abs(det["erro_rec"][idx]),det["rmse_ini"],det["rmse_rec"],
        100*(1-det["rmse_rec"]/det["rmse_ini"])
    ]]
ws.get_range("A9:B13").values = [
    ["Leitura","O experimento verifica se a equação de balanço consegue recuperar informação de uma célula deliberadamente ocultada."],
    ["Gás Natural","A OIB foi estimada por persistência usando 2024; a reconciliação aproximou o vetor do estado de referência de 2025."],
    ["Gasolina","A identidade é especialmente informativa porque, em 2025, OIB e Consumo Final são iguais e não há transformação/perdas/ajuste relevantes."],
    ["Eletricidade","A transformação foi mascarada; OIB, perdas, consumo e ajustes forneceram informação complementar para o WLS."],
    ["Limite","A melhora depende das classes de σ assumidas; o Produto 06 substitui a incerteza arbitrária da estimativa por evidência empírica."],
]
ws.get_range("A9:A13").format = LABEL_FMT
ws.get_range("B9:B13").format = BODY_FMT
basefmt(ws,"A4:J6")
ws.get_range("A:B").format.column_width = 30
ws.get_range("C:J").format.column_width = 18
ws.get_range("C4:J6").format.number_format = "0.00"

# ---------------------------------------------------------------------
# 10. MONTE_CARLO — RESUMO HISTÓRICO
# ---------------------------------------------------------------------
ws = wb.worksheets.add("MONTE_CARLO")
ws.merge_cells("A1:Q1")
ws.get_range("A1").values = [["MONTE CARLO MULTICÉLULA — RESUMO HISTÓRICO (5.000 REPETIÇÕES POR CADEIA)"]]
ws.get_range("A1:Q1").format = TITLE_FMT
ws.get_range("A3:Q3").values = [[
    "Energético","RMSE inicial","RMSE reconc.","Redução RMSE (%)","MAE inicial","MAE reconc.",
    "|Fechamento| inicial médio","|Fechamento| reconc. médio","N",None,
    "Energético","Variável mascarada","Contagem",None,
    "Energético","Fechamento inicial","Fechamento reconc."
]]
ws.get_range("A3:Q3").format = HEADER_FMT

for r,en in enumerate(["Gás Natural","Gasolina","Eletricidade","CONJUNTO"],start=4):
    x=MC[en]
    ws.get_range(f"A{r}:I{r}").values = [[
        en,x["rmse_ini"],x["rmse_rec"],100*(1-x["rmse_rec"]/x["rmse_ini"]),
        x["mae_ini"],x["mae_rec"],x["fech_ini"],x["fech_rec"],x["n"]
    ]]
for r,row in enumerate(CONTAGENS_MASCARA,start=4):
    ws.get_range(f"K{r}:M{r}").values = [[*row]]
for r,en in enumerate(["Gás Natural","Gasolina","Eletricidade"],start=4):
    ws.get_range(f"O{r}:Q{r}").values = [[en,MC[en]["fech_ini"],MC[en]["fech_rec"]]]
ws.get_range("A10:I12").values = [
    ["Nota de reprodutibilidade","A planilha original não registra a semente aleatória do experimento; os valores desta aba são preservados como resumo histórico do Produto 05.",None,None,None,None,None,None,None],
    ["Uso na dissertação","Os resultados do Produto 05 são preliminares. A avaliação final da reconciliação é documentada no Produto 07 e no Apêndice B.",None,None,None,None,None,None,None],
    ["Correção metodológica","A variável estimada deixa de usar σ arbitrário no Produto 06, que deriva incerteza do backtesting.",None,None,None,None,None,None,None],
]
ws.get_range("A10:A12").format = LABEL_FMT
ws.get_range("B10:B12").format = BODY_FMT
basefmt(ws,"A4:Q12")
ws.get_range("A:A").format.column_width = 26
ws.get_range("B:I").format.column_width = 18
ws.get_range("J:J").format.column_width = 4
ws.get_range("K:M").format.column_width = 25
ws.get_range("N:N").format.column_width = 4
ws.get_range("O:Q").format.column_width = 23
ws.get_range("B4:H7").format.number_format = "0.00"

# ---------------------------------------------------------------------
# 11. PIPELINE_METODO
# ---------------------------------------------------------------------
ws = wb.worksheets.add("PIPELINE_METODO")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["PIPELINE METODOLÓGICO — PAPEL DO PRODUTO 05 NA METODOLOGIA FINAL"]]
ws.get_range("A1:H1").format = TITLE_FMT
ws.get_range("A3:H3").values = [["Etapa","Entrada","Procedimento","Saída","Critério de qualidade","Aplicação no Produto 05","Situação na dissertação","Referência"]]
ws.get_range("A3:H3").format = HEADER_FMT
pipe = [
    ["1. Identificação da lacuna","Matriz energética","Classificar informação e verificar se pode ser obtida/determinada.","Tipo de tratamento","Origem e método rastreáveis","Três células 2025 ocultadas deliberadamente","A metodologia final prioriza dado disponível, fonte alternativa e determinação antes da estimação.","LITTLE; RUBIN, 2019"],
    ["2. Estimação inicial","Série histórica","Aplicar persistência como baseline reproduzível.","Valor estimado","Erro mensurável no backtesting","Persistência: valor de 2024","Persistência, interpolação e regressão local são avaliadas por backtesting.","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["3. Quantificação da incerteza","Metadados / erro histórico","Atribuir σ e peso.","C / P","Hipótese explicitada","Q1–Q4 preliminares","Produto 06 deriva σ da avaliação empírica para as estimativas.","NARASIMHAN; JORDACHE, 2000"],
    ["4. Restrição física","Estrutura BEES","Montar R x = b.","Matriz R","Identidades verificadas","Uma equação por energético","Determinação e reconciliação usam as relações internas do balanço.","ARSP, 2026a"],
    ["5. Reconciliação","x̂, P, R","Resolver WLS sujeito às restrições.","Valor reconciliado","Fechamento ≈ 0","Três cadeias","Mantido como núcleo da reconciliação.","CROWE; GARCIA CAMPOS; HRYMAK, 1983"],
    ["6. Validação","Valores conhecidos ocultados","Comparar estimativas/reconciliados com a referência.","MAE / RMSE","Avaliação fora da amostra","2025 conhecido","BEES: avaliação preliminar; BEESP: validação dos métodos de estimação.","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["7. Avaliação por simulação","Erros e hipóteses","Monte Carlo / bootstrap.","Distribuição das métricas","Hipóteses explícitas","Monte Carlo preliminar 5.000×3","Produto 07: normal para observados + bootstrap dos erros históricos; 30.000 realizações.","MORRIS; WHITE; CROWTHER, 2019"],
    ["8. Publicação","Resultados + metadados","Salvar valor, fonte, método, incerteza e versão.","Base auditável","Reprodutibilidade","Workbook documentado","Produtos e scripts publicados no repositório da dissertação.","KABBAZ, 2026"],
]
ws.get_range("A4:H11").values = pipe
basefmt(ws,"A4:H11")
ws.get_range("A:A").format.column_width = 25
ws.get_range("B:H").format.column_width = 38
ws.get_range("A4:H11").format.wrap_text = True

# ---------------------------------------------------------------------
# 12. RESULTADOS
# ---------------------------------------------------------------------
ws = wb.worksheets.add("RESULTADOS")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["SÍNTESE CIENTÍFICA — PRODUTO 05"]]
ws.get_range("A1:H1").format = TITLE_FMT
sintese = [
    ["Resultado 1","O pipeline integrado foi testado em três cadeias com estruturas distintas: gás natural, gasolina e eletricidade."],
    ["Resultado 2","No Monte Carlo preliminar preservado do produto original, o RMSE agregado foi reduzido de 56,58 para 16,38 mil tep."],
    ["Resultado 3","O MAE agregado foi reduzido de 22,81 para 9,90 mil tep."],
    ["Resultado 4","O resíduo de fechamento foi praticamente zerado nas soluções reconciliadas, como consequência da imposição de R x = 0."],
    ["Gás Natural","RMSE 94,50 → 24,32 mil tep."],
    ["Gasolina","RMSE 13,20 → 6,26 mil tep."],
    ["Eletricidade","RMSE 22,31 → 13,20 mil tep."],
    ["Interpretação","A reconciliação utiliza a informação das identidades do balanço para ajustar estimativas e observações, condicionada à qualidade dos pesos atribuídos."],
    ["Limitação 1","Os pesos Q1–Q4 são hipóteses preliminares; não foram fornecidos pela ARSP."],
    ["Limitação 2","A persistência 2024→2025 é apenas baseline deste produto; a seleção de métodos é avaliada nos Produtos 03 e 09."],
    ["Lacuna metodológica refinada","O problema não é apenas preencher células vazias: é integrar estimação, incerteza e restrições físicas de forma reproduzível."],
    ["Próximo passo","Produto 06: obter pesos empíricos por backtesting, reduzindo a dependência de CVs arbitrários."],
]
ws.get_range("A3:B14").values = sintese
ws.get_range("A3:A14").format = LABEL_FMT
ws.get_range("B3:B14").format = BODY_FMT
ws.get_range("A:A").format.column_width = 34
ws.get_range("B:B").format.column_width = 105

# ---------------------------------------------------------------------
# 13. REFERENCIAS
# ---------------------------------------------------------------------
ws = wb.worksheets.add("REFERENCIAS_ABNT")
ws.merge_cells("A1:E1")
ws.get_range("A1").values = [["REFERÊNCIAS ABNT — PRODUTO 05"]]
ws.get_range("A1:E1").format = TITLE_FMT
ws.get_range("A3:E3").values = [["Chave","Citação","Referência ABNT","Uso","URL/DOI"]]
ws.get_range("A3:E3").format = HEADER_FMT
refs = [
    ["ARSP2026a","(ARSP, 2026a)","ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026.","Dados oficiais das matrizes consolidadas de 2024 e 2025.",URL_BEES],
    ["ARSP2026b","(ARSP, 2026b)","ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo: balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026.","Disponibilidade oficial da série histórica consolidada.","https://arsp.es.gov.br/balancoenergetico"],
    ["LITTLE2019","(LITTLE; RUBIN, 2019)","LITTLE, Roderick J. A.; RUBIN, Donald B. Statistical analysis with missing data. 3. ed. Hoboken: Wiley, 2019. DOI: 10.1002/9781119482260.","Dados incompletos.","https://doi.org/10.1002/9781119482260"],
    ["NARASIMHAN2000","(NARASIMHAN; JORDACHE, 2000)","NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.","Reconciliação ponderada.",""],
    ["CROWE1983","(CROWE; GARCIA CAMPOS; HRYMAK, 1983)","CROWE, C. M.; GARCIA CAMPOS, Y. A.; HRYMAK, A. Reconciliation of process flow rates by matrix projection. Part I: the linear case. AIChE Journal, v. 29, n. 6, p. 881–888, 1983. DOI: 10.1002/aic.690290602.","Reconciliação linear.","https://doi.org/10.1002/aic.690290602"],
    ["EPE2022","(EPE, 2022)","EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, 2022.","Estrutura metodológica dos balanços.","https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"],
    ["HYNDMAN2021","(HYNDMAN; ATHANASOPOULOS, 2021)","HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021.","Persistência, avaliação fora da amostra e backtesting.","https://otexts.com/fpp3/"],
    ["MORRIS2019","(MORRIS; WHITE; CROWTHER, 2019)","MORRIS, Tim P.; WHITE, Ian R.; CROWTHER, Michael J. Using simulation studies to evaluate statistical methods. Statistics in Medicine, v. 38, n. 11, p. 2074–2102, 2019. DOI: 10.1002/sim.8086.","Fundamentação da avaliação por simulação de Monte Carlo.","https://doi.org/10.1002/sim.8086"],
    ["KABBAZ2026","(KABBAZ, 2026)","KABBAZ, Denys Haluli. UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs. GitHub, 2026.","Repositório computacional da dissertação e encadeamento entre os Produtos 05, 06 e 07.","https://github.com/DenysHK/UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs"],
]
ws.get_range("A4:E12").values = refs
basefmt(ws,"A4:E12")
ws.get_range("A:E").format.wrap_text = True
ws.get_range("A:A").format.column_width = 20
ws.get_range("B:B").format.column_width = 31
ws.get_range("C:C").format.column_width = 90
ws.get_range("D:D").format.column_width = 50
ws.get_range("E:E").format.column_width = 65

SpreadsheetFile.export_xlsx(wb).save(str(OUTPUT))
print(f"Arquivo gerado: {OUTPUT}")
