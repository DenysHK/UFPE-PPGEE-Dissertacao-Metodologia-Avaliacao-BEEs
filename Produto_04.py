# -*- coding: utf-8 -*-
"""
Produto_04.py
=============

Gera o arquivo:
    Produto_04_Reconciliacao_WLS_BEES.xlsx

Produto computacional associado à dissertação:
"Metodologia estatístico-computacional para estimação e reconciliação de dados
em balanços energéticos estaduais: validação em balanços consolidados e aplicação
a Pernambuco".

Objetivo do Produto 04
----------------------
Documentar a demonstração determinística da reconciliação de dados por mínimos
quadrados ponderados (WLS) aplicada ao fechamento agregado do BEES 2025.

A versão aqui implementada está alinhada à Dissertacao_v16:
- matriz de restrições: R;
- matriz de pesos: P = Sigma^{-1};
- desvios-padrão do cenário S2 são ilustrativos, não incertezas oficiais da ARSP;
- o exemplo determinístico reproduz as correções apresentadas na Seção 4.6;
- o Monte Carlo desta planilha é preservado somente como teste exploratório do
  Produto 04. A avaliação final por Monte Carlo da dissertação pertence ao
  Produto 07 / Apêndice B e totaliza 30.000 realizações.

Dependências
------------
numpy
artifact_tool

Autor: Denys Haluli Kabbaz
Versão: alinhada à Dissertacao_v16 (dez. 2026)
"""

from pathlib import Path
import numpy as np
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


ARQUIVO_SAIDA = "Produto_04_Reconciliacao_WLS_BEES.xlsx"
# ---------------------------------------------------------------------------
# 1. DADOS DE REFERÊNCIA
# ---------------------------------------------------------------------------
# BEES 2026, ano-base 2025 (ARSP, 2026a), mil tep.
variaveis = [
    ("Oferta Interna Bruta", "OIB", 10275.1,  1.0),
    ("Total Transformação",  "T",  -2001.7,  1.0),
    ("Perdas na distribuição e armazenagem", "P", -136.1, 1.0),
    ("Consumo Final",        "CF",  8291.2, -1.0),
]
ajuste_publicado = 153.9

x_obs = np.array([v[2] for v in variaveis], dtype=float)
R = np.array([v[3] for v in variaveis], dtype=float)
residuo_inicial = float(R @ x_obs)

# Três cenários ilustrativos mantidos do Produto 04 histórico.
cenarios = {
    "S1 — σ absoluto igual": np.array([100.0, 100.0, 100.0, 100.0]),
    "S2 — confiança diferenciada": np.array([
        0.01 * abs(x_obs[0]),  # 1% OIB
        0.03 * abs(x_obs[1]),  # 3% Transformação
        0.10 * abs(x_obs[2]),  # 10% Perdas
        0.01 * abs(x_obs[3]),  # 1% Consumo Final
    ]),
    "S3 — transformação menos confiável": np.array([50.0, 100.0, 30.0, 50.0]),
}


def reconciliar_wls(x, r, sigma):
    """Reconcilia um vetor x sujeito à restrição r @ x = 0.

    Para matriz de covariância diagonal Sigma = diag(sigma^2), a solução é:
        x* = x - Sigma R^T (R Sigma R^T)^(-1) (R x)

    No caso de uma única restrição, o denominador é escalar.
    """
    var = sigma ** 2
    residuo = float(r @ x)
    denominador = float(np.sum(var * r**2))
    delta = -(var * r * residuo) / denominador
    return x + delta, delta, residuo, denominador


resultados = {}
for nome, sigma in cenarios.items():
    xr, dx, resid, den = reconciliar_wls(x_obs, R, sigma)
    resultados[nome] = {
        "sigma": sigma,
        "var": sigma**2,
        "residuo": resid,
        "den": den,
        "delta": dx,
        "xrec": xr,
        "residuo_final": float(R @ xr),
    }

# ---------------------------------------------------------------------------
# 2. MONTE CARLO EXPLORATÓRIO DO PRODUTO 04
# ---------------------------------------------------------------------------
# Este experimento foi preservado por rastreabilidade histórica, mas NÃO é o
# experimento de Monte Carlo final da dissertação. O experimento final é Produto 07.
sigma_s2 = cenarios["S2 — confiança diferenciada"]
verdade_s2 = resultados["S2 — confiança diferenciada"]["xrec"]

n_mc = 10_000
semente_mc = 20261119
rng = np.random.default_rng(semente_mc)
erros = rng.normal(loc=0.0, scale=sigma_s2, size=(n_mc, 4))
bruto = verdade_s2 + erros

var_s2 = sigma_s2**2
den_s2 = float(np.sum(var_s2 * R**2))
residuos_mc = bruto @ R
correcoes_mc = -(residuos_mc[:, None]) * (var_s2 * R) / den_s2
reconciliado = bruto + correcoes_mc

erro_bruto = bruto - verdade_s2
erro_rec = reconciliado - verdade_s2

rmse_bruto = np.sqrt(np.mean(erro_bruto**2, axis=0))
rmse_rec = np.sqrt(np.mean(erro_rec**2, axis=0))
mae_bruto = np.mean(np.abs(erro_bruto), axis=0)
mae_rec = np.mean(np.abs(erro_rec), axis=0)

rmse_ag_bruto = float(np.sqrt(np.mean(erro_bruto**2)))
rmse_ag_rec = float(np.sqrt(np.mean(erro_rec**2)))
reducao_rmse = 100.0 * (1.0 - rmse_ag_rec / rmse_ag_bruto)
residuo_bruto_abs_medio = float(np.mean(np.abs(residuos_mc)))


# ---------------------------------------------------------------------------
# 3. ESTILO
# ---------------------------------------------------------------------------
VERDE = "#5C6F32"
VERDE_CLARO = "#E8EEDB"
DOURADO = "#C6A15B"
DOURADO_CLARO = "#F2E7CC"
CINZA = "#F2F2F2"
BRANCO = "#FFFFFF"
TEXTO = "#222222"

def fmt_titulo(rng):
    rng.format.fill = VERDE
    rng.format.font = {"name": "Arial", "bold": True, "color": BRANCO, "size": 11}
    rng.format.horizontal_alignment = "center"
    rng.format.vertical_alignment = "center"
    rng.format.row_height = 22

def fmt_cabecalho(rng):
    rng.format.fill = VERDE_CLARO
    rng.format.font = {"name": "Arial", "bold": True, "color": TEXTO, "size": 10}
    rng.format.horizontal_alignment = "center"
    rng.format.vertical_alignment = "center"
    rng.format.wrap_text = True

def fmt_rotulo(rng):
    rng.format.font = {"name": "Arial", "bold": True, "color": TEXTO, "size": 10}
    rng.format.fill = CINZA
    rng.format.vertical_alignment = "top"
    rng.format.wrap_text = True

def fmt_corpo(rng):
    rng.format.font = {"name": "Arial", "color": TEXTO, "size": 10}
    rng.format.vertical_alignment = "top"
    rng.format.wrap_text = True

def bordas_leves(rng):
    rng.format.borders = {
        "top": {"style": "continuous", "color": "#D9D9D9"},
        "bottom": {"style": "continuous", "color": "#D9D9D9"},
        "left": {"style": "continuous", "color": "#D9D9D9"},
        "right": {"style": "continuous", "color": "#D9D9D9"},
    }


# ---------------------------------------------------------------------------
# 4. CRIAÇÃO DO WORKBOOK
# ---------------------------------------------------------------------------
wb = Workbook.create()

# --- LEIA-ME ---------------------------------------------------------------
ws = wb.worksheets.add("LEIA-ME")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [[
    "PRODUTO 04 — RECONCILIAÇÃO DO BALANÇO ENERGÉTICO POR MÍNIMOS QUADRADOS PONDERADOS"
]]
fmt_titulo(ws.get_range("A1:H1"))

leia = [
    ["Objetivo", "Demonstrar, com os totais oficiais do BEES 2025, a reconciliação por mínimos quadrados ponderados sob uma restrição linear de fechamento."],
    ["Base oficial", "ARSP (2026a), Balanço Energético do Estado do Espírito Santo 2026: ano-base 2025, totais em mil tep."],
    ["Valores utilizados", "OIB = 10.275,1; Transformação = −2.001,7; Perdas = −136,1; Consumo Final = 8.291,2; Ajustes publicados = +153,9 mil tep."],
    ["Restrição utilizada", "OIB + Transformação + Perdas − Consumo Final = 0. Sem a linha Ajustes, o resíduo é −153,9 mil tep."],
    ["Método", "Reconciliação por mínimos quadrados ponderados (WLS), com matriz de pesos P = Σ⁻¹."],
    ["Formulação", "min (x−x̂)ᵀ P (x−x̂), sujeito a R x = 0; para Σ diagonal, P = diag(1/σ²)."],
    ["Cenário reproduzido na dissertação", "S2: σ = 1% da OIB, 3% da transformação, 10% das perdas e 1% do consumo final."],
    ["Cuidado científico", "Os σ do cenário S2 são hipóteses ilustrativas. Não correspondem a incertezas de medição publicadas pela ARSP."],
    ["Resultado determinístico", "Correções S2: +76,6; +26,1; +1,3; −49,8 mil tep. Valores reconciliados: 10.351,7; −1.975,6; −134,8; 8.241,4 mil tep."],
    ["Uso na dissertação", "Este resultado é o exemplo determinístico apresentado na Seção 4.6 para ilustrar a mecânica da reconciliação ponderada."],
    ["Monte Carlo desta planilha", "Teste exploratório histórico do Produto 04, com 10.000 simulações e semente 20261119. NÃO corresponde ao Monte Carlo final da dissertação."],
    ["Monte Carlo final", "A avaliação final está no Produto 07 / Apêndice B: três cadeias energéticas, 10.000 repetições por cadeia e 30.000 realizações no total."],
    ["Conclusão válida", "O WLS distribui a correção entre as variáveis de acordo com as variâncias atribuídas e satisfaz exatamente a restrição de fechamento."],
    ["Limitação", "O exemplo não demonstra que os valores reconciliados sejam mais próximos dos valores físicos verdadeiros sem informação empírica sobre as incertezas."],
]
ws.get_range(f"A3:B{2+len(leia)}").values = leia
fmt_rotulo(ws.get_range(f"A3:A{2+len(leia)}"))
fmt_corpo(ws.get_range(f"B3:B{2+len(leia)}"))
bordas_leves(ws.get_range(f"A3:B{2+len(leia)}"))

r0 = 18
ws.merge_cells(f"A{r0}:H{r0}")
ws.get_range(f"A{r0}").values = [["RESULTADO-CHAVE UTILIZADO NA DISSERTAÇÃO"]]
ws.get_range(f"A{r0}:H{r0}").format.fill = DOURADO
ws.get_range(f"A{r0}:H{r0}").format.font = {"name":"Arial","bold":True,"color":TEXTO,"size":10}
ws.get_range(f"A{r0}:H{r0}").format.horizontal_alignment = "center"

resultado_chave = [
    ["Fechamento agregado", "Sem Ajustes: −153,9 mil tep. O ajuste publicado de +153,9 mil tep fecha a identidade."],
    ["WLS — cenário S2", "Δx = (+76,6; +26,1; +1,3; −49,8) mil tep, com resíduo final ≈ 0."],
    ["Interpretação", "A maior incerteza relativa das perdas não implica maior correção absoluta, pois a ponderação depende da variância absoluta."],
]
ws.get_range(f"A{r0+2}:B{r0+4}").values = resultado_chave
fmt_rotulo(ws.get_range(f"A{r0+2}:A{r0+4}"))
fmt_corpo(ws.get_range(f"B{r0+2}:B{r0+4}"))
bordas_leves(ws.get_range(f"A{r0+2}:B{r0+4}"))
ws.get_range("A:A").format.column_width = 27
ws.get_range("B:B").format.column_width = 105
ws.freeze_panes.freeze_rows(1)

# --- BASE_BEES_2025 --------------------------------------------------------
ws = wb.worksheets.add("BASE_BEES_2025")
ws.merge_cells("A1:G1")
ws.get_range("A1").values = [["BASE OFICIAL — FECHAMENTO AGREGADO DO BEES 2025 (mil tep)"]]
fmt_titulo(ws.get_range("A1:G1"))
headers = [["Variável","Símbolo","Valor publicado","Coeficiente R","Contribuição R·x","Natureza","Fonte"]]
ws.get_range("A3:G3").values = headers
fmt_cabecalho(ws.get_range("A3:G3"))
dados = [
    [variaveis[0][0],variaveis[0][1],variaveis[0][2],variaveis[0][3],variaveis[0][2]*variaveis[0][3],"Agregado publicado","ARSP (2026a), seção 9.18, p. 74"],
    [variaveis[1][0],variaveis[1][1],variaveis[1][2],variaveis[1][3],variaveis[1][2]*variaveis[1][3],"Agregado publicado","ARSP (2026a), seção 9.18, p. 74"],
    [variaveis[2][0],variaveis[2][1],variaveis[2][2],variaveis[2][3],variaveis[2][2]*variaveis[2][3],"Agregado publicado","ARSP (2026a), seção 9.18, p. 74"],
    [variaveis[3][0],variaveis[3][1],variaveis[3][2],variaveis[3][3],variaveis[3][2]*variaveis[3][3],"Agregado publicado","ARSP (2026a), seção 9.18, p. 74"],
]
ws.get_range("A4:G7").values = dados
fmt_corpo(ws.get_range("A4:G7"))
bordas_leves(ws.get_range("A3:G7"))
ws.get_range("A9:B12").values = [
    ["Resíduo sem Ajustes", residuo_inicial],
    ["Ajuste publicado", ajuste_publicado],
    ["Fechamento com Ajuste", residuo_inicial + ajuste_publicado],
    ["Taxa de ajuste / OIB (%)", abs(ajuste_publicado/x_obs[0])*100.0],
]
fmt_rotulo(ws.get_range("A9:A12"))
fmt_corpo(ws.get_range("B9:B12"))
ws.get_range("B9:B11").format.number_format = "0.0"
ws.get_range("B12").format.number_format = "0.00"
bordas_leves(ws.get_range("A9:B12"))
ws.get_range("A15:B19").values = [
    ["Observação de sinais","Com os sinais publicados na matriz, a identidade numérica usada é OIB + T + P − CF + Ajuste = 0."],
    ["Nota","Na reconciliação demonstrativa, a linha Ajustes é retirada da restrição e o resíduo é distribuído entre as quatro variáveis segundo as variâncias assumidas."],
    ["URL","https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf"],
    ["Página da matriz","p. 74 (seção 9.18)."],
    ["Referência","ARSP (2026a)."],
]
fmt_rotulo(ws.get_range("A15:A19"))
fmt_corpo(ws.get_range("B15:B19"))
bordas_leves(ws.get_range("A15:B19"))
for col,w in zip(list("ABCDEFG"),[36,12,18,16,20,24,38]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# --- WLS_RECONCILIACAO -----------------------------------------------------
ws = wb.worksheets.add("WLS_RECONCILIACAO")
ws.merge_cells("A1:N1")
ws.get_range("A1").values = [["RECONCILIAÇÃO WLS — TRÊS CENÁRIOS ILUSTRATIVOS DE INCERTEZA"]]
fmt_titulo(ws.get_range("A1:N1"))
headers = [["Cenário","Variável","x observado","R_i","σ","σ²","Resíduo inicial",
            "Denominador Σσ²R²","Δx WLS","x reconciliado","R_i·x rec.","Δx/x (%)","Peso 1/σ²","Observação"]]
ws.get_range("A3:N3").values = headers
fmt_cabecalho(ws.get_range("A3:N3"))

linha = 4
for nome in ["S1 — σ absoluto igual","S2 — confiança diferenciada","S3 — transformação menos confiável"]:
    res = resultados[nome]
    rows=[]
    for i,(var,simb,xv,ri) in enumerate(variaveis):
        rows.append([
            nome,var,xv,ri,float(res["sigma"][i]),float(res["var"][i]),
            float(res["residuo"]),float(res["den"]),float(res["delta"][i]),
            float(res["xrec"][i]),float(ri*res["xrec"][i]),
            float(res["delta"][i]/abs(xv)*100.0),float(1.0/res["var"][i]),
            "σ ilustrativo; não oficial",
        ])
    ws.get_range(f"A{linha}:N{linha+3}").values=rows
    fmt_corpo(ws.get_range(f"A{linha}:N{linha+3}"))
    bordas_leves(ws.get_range(f"A{linha}:N{linha+3}"))
    ws.get_range(f"A{linha+4}:N{linha+4}").values=[[
        nome+" — resumo",None,None,None,None,None,float(res["residuo"]),None,None,None,
        float(res["residuo_final"]),None,None,"Resíduo final; deve ser ≈ 0"
    ]]
    ws.get_range(f"A{linha+4}:N{linha+4}").format.fill = DOURADO_CLARO
    ws.get_range(f"A{linha+4}:N{linha+4}").format.font = {"name":"Arial","bold":True,"size":9}
    linha += 6

for col,w in zip([chr(ord('A')+i) for i in range(14)],[30,38,15,10,12,14,17,22,15,18,15,14,16,28]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.get_range("C4:M20").format.number_format = "0.000"
ws.freeze_panes.freeze_rows(3)

# --- COMPARACAO ------------------------------------------------------------
ws = wb.worksheets.add("COMPARACAO")
ws.merge_cells("A1:M1")
ws.get_range("A1").values = [["AJUSTE RESIDUAL PUBLICADO × RECONCILIAÇÃO WLS"]]
fmt_titulo(ws.get_range("A1:M1"))
ws.get_range("A3:M3").values=[["Abordagem","OIB","Transformação","Perdas","Consumo Final",
                               "Linha Ajustes","Resíduo final","Soma |Δx| nas 4 variáveis",
                               "Máx. ajuste relativo (%)","Interpretação",None,"Variável","Δx — S2"]]
fmt_cabecalho(ws.get_range("A3:M3"))

s2=resultados["S2 — confiança diferenciada"]
comp=[
    ["Ajuste residual publicado",x_obs[0],x_obs[1],x_obs[2],x_obs[3],ajuste_publicado,0.0,0.0,0.0,
     "Mantém os quatro agregados e concentra o fechamento na linha Ajustes.",None,"OIB",float(s2["delta"][0])],
]
for nome in ["S1 — σ absoluto igual","S2 — confiança diferenciada","S3 — transformação menos confiável"]:
    res=resultados[nome]
    comp.append([
        nome,*[float(v) for v in res["xrec"]],0.0,float(res["residuo_final"]),
        float(np.sum(np.abs(res["delta"]))),
        float(np.max(np.abs(res["delta"]/np.abs(x_obs))*100.0)),
        "Redistribui a inconsistência conforme as variâncias atribuídas e impõe fechamento.",
        None,
        ["Transformação","Perdas","Consumo Final"][len(comp)-1] if len(comp)-1 < 3 else None,
        float(s2["delta"][len(comp)]) if len(comp) < 4 else None
    ])
# Corrige colunas auxiliares da direita para listar os quatro deltas de S2.
for idx,row in enumerate(comp):
    if idx==0:
        row[11],row[12]="OIB",float(s2["delta"][0])
    elif idx==1:
        row[11],row[12]="Transformação",float(s2["delta"][1])
    elif idx==2:
        row[11],row[12]="Perdas",float(s2["delta"][2])
    elif idx==3:
        row[11],row[12]="Consumo Final",float(s2["delta"][3])

ws.get_range("A4:M7").values=comp
fmt_corpo(ws.get_range("A4:M7"))
bordas_leves(ws.get_range("A3:M7"))
for col,w in zip(list("ABCDEFGHIJKLM"),[33,15,18,14,18,15,15,22,20,58,3,22,16]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.get_range("B4:I7").format.number_format = "0.000"
ws.get_range("M4:M7").format.number_format = "0.000"
ws.freeze_panes.freeze_rows(3)

# --- MONTE_CARLO -----------------------------------------------------------
ws = wb.worksheets.add("MONTE_CARLO")
ws.merge_cells("A1:I1")
ws.get_range("A1").values = [["MONTE CARLO EXPLORATÓRIO DO PRODUTO 04 — NÃO É O EXPERIMENTO FINAL DA DISSERTAÇÃO"]]
fmt_titulo(ws.get_range("A1:I1"))
ws.get_range("A3:I3").values=[["Parâmetro","Valor",None,"Variável","RMSE bruto","RMSE reconciliado",
                               "Redução RMSE (%)","MAE bruto","MAE reconciliado"]]
fmt_cabecalho(ws.get_range("A3:I3"))

nomes=[v[0] for v in variaveis]
param_rows=[
    ["Número de simulações",n_mc,None,nomes[0],float(rmse_bruto[0]),float(rmse_rec[0]),float((1-rmse_rec[0]/rmse_bruto[0])*100),float(mae_bruto[0]),float(mae_rec[0])],
    ["Semente aleatória",semente_mc,None,nomes[1],float(rmse_bruto[1]),float(rmse_rec[1]),float((1-rmse_rec[1]/rmse_bruto[1])*100),float(mae_bruto[1]),float(mae_rec[1])],
    ["Hipótese de erro","Normal, média zero, independente",None,nomes[2],float(rmse_bruto[2]),float(rmse_rec[2]),float((1-rmse_rec[2]/rmse_bruto[2])*100),float(mae_bruto[2]),float(mae_rec[2])],
    ["σ OIB (mil tep)",float(sigma_s2[0]),None,nomes[3],float(rmse_bruto[3]),float(rmse_rec[3]),float((1-rmse_rec[3]/rmse_bruto[3])*100),float(mae_bruto[3]),float(mae_rec[3])],
    ["σ Transformação (mil tep)",float(sigma_s2[1]),None,None,None,None,None,None,None],
    ["σ Perdas (mil tep)",float(sigma_s2[2]),None,None,None,None,None,None,None],
    ["σ Consumo Final (mil tep)",float(sigma_s2[3]),None,"Indicador agregado","Resultado",None,None,None,None],
    [None,None,None,"RMSE bruto (mil tep)",rmse_ag_bruto,None,None,None,None],
    [None,None,None,"RMSE reconciliado (mil tep)",rmse_ag_rec,None,None,None,None],
    ["Interpretação","Teste interno do reconciliador usando como referência o cenário S2 e os σ ilustrativos.",None,"Redução do RMSE (%)",reducao_rmse,None,None,None,None],
    ["O que demonstra","Sob o modelo assumido, impor a restrição reduz o erro esperado.",None,"|resíduo bruto| médio (mil tep)",residuo_bruto_abs_medio,None,None,None,None],
    ["O que NÃO demonstra","Não valida os σ como incertezas reais do BEES e não constitui o resultado final de Monte Carlo da dissertação.",None,None,None,None,None,None,None],
    ["Uso correto","Registro exploratório do desenvolvimento metodológico. O experimento final está no Produto 07 / Apêndice B.",None,None,None,None,None,None,None],
]
ws.get_range(f"A4:I{3+len(param_rows)}").values=param_rows
fmt_corpo(ws.get_range(f"A4:I{3+len(param_rows)}"))
bordas_leves(ws.get_range(f"A3:I{3+len(param_rows)}"))
for col,w in zip(list("ABCDEFGHI"),[30,55,3,36,18,20,18,18,20]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.get_range("E4:I16").format.number_format = "0.000"
ws.freeze_panes.freeze_rows(3)

# --- FORMULACAO ------------------------------------------------------------
ws = wb.worksheets.add("FORMULACAO")
ws.merge_cells("A1:B1")
ws.get_range("A1").values = [["FORMULAÇÃO MATEMÁTICA — RECONCILIAÇÃO LINEAR"]]
fmt_titulo(ws.get_range("A1:B1"))
formulacao=[
    ["Vetor disponível","x̂ = [OIB, T, P, CF]ᵀ"],
    ["Restrição","R x = 0, com R = [1, 1, 1, −1]"],
    ["Problema WLS","minₓ (x − x̂)ᵀ P (x − x̂), sujeito a R x = 0"],
    ["Matriz de pesos","P = Σ⁻¹ = diag(1/σ₁², …, 1/σₙ²)"],
    ["Solução linear","x* = x̂ − Σ Rᵀ (R Σ Rᵀ)⁻¹ R x̂"],
    ["Interpretação","Informações associadas a maiores variâncias recebem menor peso na função objetivo e podem sofrer maior correção."],
    ["Caso de uma restrição","Com Σ diagonal e uma única restrição, Δxᵢ = −σᵢ² Rᵢ r / Σ(σⱼ² Rⱼ²), em que r = R x̂."],
    ["Linha Ajustes","No balanço publicado, a linha Ajustes fecha a identidade. No exemplo WLS, ela é retirada para distribuir o resíduo entre as quatro variáveis."],
    ["Hipótese do Produto 04","Os σ são ilustrativos; não são incertezas de medição das fontes originais."],
    ["Vínculo com a dissertação","A formulação geral está na Seção 3.6; a dedução por Lagrange está no Apêndice A; o exemplo numérico aparece na Seção 4.6."],
    ["Monte Carlo final","A avaliação final da ponderação e do tratamento da variável ausente é realizada no Produto 07 / Apêndice B."],
]
ws.get_range(f"A3:B{2+len(formulacao)}").values=formulacao
fmt_rotulo(ws.get_range(f"A3:A{2+len(formulacao)}"))
fmt_corpo(ws.get_range(f"B3:B{2+len(formulacao)}"))
bordas_leves(ws.get_range(f"A3:B{2+len(formulacao)}"))
ws.get_range("A:A").format.column_width = 30
ws.get_range("B:B").format.column_width = 105

# --- DECISOES_DISSERTACAO --------------------------------------------------
ws = wb.worksheets.add("DECISOES_DISSERTACAO")
ws.merge_cells("A1:D1")
ws.get_range("A1").values = [["DECISÕES METODOLÓGICAS CONSOLIDADAS A PARTIR DO PRODUTO 04"]]
fmt_titulo(ws.get_range("A1:D1"))
ws.get_range("A3:D3").values=[["Decisão","Status","Justificativa","Encaminhamento na dissertação"]]
fmt_cabecalho(ws.get_range("A3:D3"))
decisoes=[
    ["Manter WLS sob restrições como núcleo da reconciliação","ADOTADO","A formulação incorpora explicitamente as incertezas e preserva as restrições físicas/contábeis.","Seção 3.6 e Apêndice A."],
    ["Não interpretar automaticamente a linha Ajustes como erro aleatório","ADOTADO","A linha pode refletir diferenças de fontes, fronteiras e procedimentos, não apenas erro de medição.","Produto 04 usa o ajuste apenas para identificar o resíduo do exemplo."],
    ["Separar estimação de reconciliação","ADOTADO","Estimação trata informação ausente; reconciliação ajusta valores disponíveis/estimados sob restrições.","Fluxo metodológico das Seções 3.8 e 4.1."],
    ["Usar σ ilustrativos apenas no exemplo determinístico","ADOTADO","Os percentuais 1%/3%/10%/1% não são incertezas oficiais.","Na metodologia final, pesos das estimativas são ligados ao RMSE do backtesting."],
    ["Transferir a avaliação final por Monte Carlo para o Produto 07","ADOTADO","O Produto 07 incorpora pesos empíricos, variável determinável e 30.000 realizações.","Seção 5.5 e Apêndice B."],
    ["Determinar variáveis pelas relações do balanço antes da estimação","ADOTADO","Evita introduzir estimativa quando as próprias restrições são suficientes e independentes.","Seções 3.7, 3.8 e Produto 08."],
]
ws.get_range(f"A4:D{3+len(decisoes)}").values=decisoes
fmt_corpo(ws.get_range(f"A4:D{3+len(decisoes)}"))
bordas_leves(ws.get_range(f"A3:D{3+len(decisoes)}"))
for col,w in zip(list("ABCD"),[50,16,72,55]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# --- REFERENCIAS_ABNT ------------------------------------------------------
ws = wb.worksheets.add("REFERENCIAS_ABNT")
ws.merge_cells("A1:E1")
ws.get_range("A1").values = [["REFERÊNCIAS ABNT — PRODUTO 04"]]
fmt_titulo(ws.get_range("A1:E1"))
ws.get_range("A3:E3").values=[["Chave","Citação","Referência ABNT","Uso neste produto","URL/DOI"]]
fmt_cabecalho(ws.get_range("A3:E3"))
refs=[
    ["ARSP2026a","(ARSP, 2026a)",
     "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026.",
     "Valores do balanço consolidado de 2025 e estrutura dos fluxos.",
     "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf"],
    ["NARASIMHAN2000","(NARASIMHAN; JORDACHE, 2000)",
     "NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.",
     "Formulação de reconciliação por mínimos quadrados ponderados e uso da matriz de covariância.",
     ""],
    ["CROWE1983","(CROWE; GARCIA CAMPOS; HRYMAK, 1983)",
     "CROWE, C. M.; GARCIA CAMPOS, Y. A.; HRYMAK, A. Reconciliation of process flow rates by matrix projection. Part I: the linear case. AIChE Journal, v. 29, n. 6, p. 881–888, 1983. DOI: 10.1002/aic.690290602.",
     "Reconciliação linear sob leis de conservação.",
     "https://doi.org/10.1002/aic.690290602"],
    ["TAMHANE1985","(TAMHANE; MAH, 1985)",
     "TAMHANE, Ajit C.; MAH, Richard S. H. Data reconciliation and gross error detection in chemical process networks. Technometrics, v. 27, n. 4, p. 409–422, 1985.",
     "Fundamentação estatística da reconciliação de dados.",
     "https://doi.org/10.2307/1270208"],
]
ws.get_range(f"A4:E{3+len(refs)}").values=refs
fmt_corpo(ws.get_range(f"A4:E{3+len(refs)}"))
bordas_leves(ws.get_range(f"A3:E{3+len(refs)}"))
for col,w in zip(list("ABCDE"),[20,34,100,55,70]):
    ws.get_range(f"{col}:{col}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# ---------------------------------------------------------------------------
# 5. EXPORTAÇÃO
# ---------------------------------------------------------------------------
dest = BASE_DIR / ARQUIVO_SAIDA
SpreadsheetFile.export_xlsx(wb).save(str(dest))
print(f"Arquivo gerado: {dest}")
