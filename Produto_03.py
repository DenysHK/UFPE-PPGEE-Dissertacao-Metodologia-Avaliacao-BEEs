# -*- coding: utf-8 -*-
"""
Produto_03.py
=============
Gerador do Produto 03 — Backtesting piloto com dados do Balanço Energético
do Estado do Espírito Santo (BEES).

Objetivo
--------
Reproduzir o experimento de avaliação preliminar dos métodos de estimação
descrito nas Seções 4.5, 5.1 e 5.2 da dissertação:
    - persistência;
    - interpolação linear;
    - regressão linear local.

O experimento mascara, um a um, os anos de 2014 a 2023 em quatro séries
agregadas do BEES (Produção, Importação, Exportação e Consumo final),
totalizando 40 casos por método. As estimativas são avaliadas por MAE,
RMSE, EM e WAPE.

Fontes principais
-----------------
ARSP (2026a): Balanço Energético do Estado do Espírito Santo 2026,
ano-base 2025.
ARSP (2026b): séries consolidadas 2008–2025.
Hyndman e Athanasopoulos (2021): métodos de previsão/validação.
Little e Rubin (2019): tratamento de dados incompletos.

Observação de reprodutibilidade
-------------------------------
Os valores oficiais necessários ao experimento são incorporados
explicitamente no script para que o produto possa ser regenerado sem
dependências externas ou caminhos locais.
"""

from math import sqrt
from pathlib import Path
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent

OUTPUT = BASE_DIR / "Produto_03_Backtesting_ES_Piloto.xlsx"
# ---------------------------------------------------------------------
# 1. DADOS OFICIAIS
# ---------------------------------------------------------------------

ANOS_FLUXOS = list(range(2012, 2026))
FLUXOS = {
    "Produção":      [21676, 22230, 25404, 25766, 25713, 25050, 22393, 18742, 16373, 14281, 9808, 11846, 10861, 13392],
    "Importação":    [ 6283,  5905,  6791,  7204,  6718,  7148,  6706,  6928,  5625,  6444, 7032,  6927,  7565,  7500],
    "Exportação":    [17959, 18537, 21735, 22455, 22834, 21716, 19014, 16008, 13585, 11176, 7352,  8880,  8099, 10408],
    "Consumo final": [ 7009,  7102,  7417,  7595,  7063,  7357,  7484,  7141,  6472,  7048, 6949,  7569,  7952,  8291],
}

ANOS_FONTES = list(range(2016, 2026))
PRODUCAO_FONTES = {
    "Não renovável":                              [24268, 23486, 20745, 17509, 15097, 12862, 8350, 10284, 9347, 11807],
    "Petróleo":                                   [20401, 19493, 17307, 14856, 12792, 10878, 7115,  8769, 8023,  9964],
    "Gás natural":                                [ 3867,  3993,  3439,  2653,  2306,  1983, 1235,  1516, 1324,  1843],
    "Outros não renováveis":                      [    0,     0,     0,     0,     0,     0,    0,     0,    0,     0],
    "Renovável":                                  [ 1444,  1564,  1648,  1233,  1275,  1420, 1458,  1562, 1513,  1585],
    "Energia hidráulica":                         [   79,    89,   163,   111,   190,   180,  208,   181,  178,   158],
    "Lenha":                                      [  159,   160,   139,   182,    65,    68,   65,    61,   57,    59],
    "Produtos da cana-de-açúcar":                 [  138,   242,   323,   294,   270,   270,  281,   287,  273,   338],
    "Lixívia":                                    [ 1035,  1036,   989,   621,   725,   860,  853,   946,  886,   871],
    "Solar FV/Eólica/Biogás/Outros renováveis":   [   34,    36,    33,    26,    25,    42,   52,    87,  120,   159],
    "Total":                                      [25713, 25050, 22393, 18742, 16373, 14281, 9808, 11846,10861, 13392],
}

# ---------------------------------------------------------------------
# 2. FUNÇÕES DE CÁLCULO
# ---------------------------------------------------------------------

def regressao_linear_local(ano, xs, ys):
    """Estima y(ano) por mínimos quadrados usando quatro vizinhos temporais."""
    x_bar = sum(xs) / len(xs)
    y_bar = sum(ys) / len(ys)
    den = sum((x - x_bar) ** 2 for x in xs)
    beta = sum((x - x_bar) * (y - y_bar) for x, y in zip(xs, ys)) / den
    alpha = y_bar - beta * x_bar
    return alpha + beta * ano


def montar_casos():
    """Monta os 40 casos de backtesting (4 séries x 10 anos)."""
    idx = {ano: i for i, ano in enumerate(ANOS_FLUXOS)}
    casos = []
    for serie, valores in FLUXOS.items():
        for ano in range(2014, 2024):
            am2, am1, ap1, ap2 = ano - 2, ano - 1, ano + 1, ano + 2
            y = valores[idx[ano]]
            vm2 = valores[idx[am2]]
            vm1 = valores[idx[am1]]
            vp1 = valores[idx[ap1]]
            vp2 = valores[idx[ap2]]
            reg = regressao_linear_local(ano, [am2, am1, ap1, ap2], [vm2, vm1, vp1, vp2])
            casos.append([
                serie, ano, y,
                am2, vm2, am1, vm1, ap1, vp1, ap2, vp2,
                None, None, reg
            ])
    return casos


# ---------------------------------------------------------------------
# 3. ESTILO VISUAL
# ---------------------------------------------------------------------

VERDE = "#4F5D3A"
VERDE_MEDIO = "#7A8A5A"
VERDE_CLARO = "#E9EEDF"
DOURADO = "#C4A35A"
BRANCO = "#FFFFFF"
CINZA = "#F2F2F2"

TITLE_FMT = {
    "fill": VERDE,
    "font": {"bold": True, "color": BRANCO, "name": "Arial", "size": 13},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
    "wrap_text": True,
}
HEADER_FMT = {
    "fill": VERDE_MEDIO,
    "font": {"bold": True, "color": BRANCO, "name": "Arial", "size": 9.2},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
    "wrap_text": True,
}
LABEL_FMT = {
    "fill": VERDE_CLARO,
    "font": {"bold": True, "color": VERDE, "name": "Arial", "size": 11},
    "vertical_alignment": "top",
}
BODY_FMT = {
    "font": {"name": "Arial", "size": 10},
    "vertical_alignment": "top",
    "wrap_text": True,
}
SECTION_FMT = {
    "fill": DOURADO,
    "font": {"bold": True, "name": "Arial", "size": 11},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
}

def aplicar_base(sheet, area):
    sheet.get_range(area).format.font = {"name": "Arial", "size": 10}
    sheet.get_range(area).format.vertical_alignment = "center"


# ---------------------------------------------------------------------
# 4. CONSTRUÇÃO DA PASTA DE TRABALHO
# ---------------------------------------------------------------------

wb = Workbook.create()

# ---------- LEIA-ME ----------
ws = wb.worksheets.add("LEIA-ME")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["PRODUTO 03 — BASE EXPERIMENTAL DO ESPÍRITO SANTO E PRIMEIRO BACKTESTING"]]
ws.get_range("A1:H1").format = TITLE_FMT
ws.get_range("A1:H1").format.row_height = 24

leia = [
    ["Objetivo", "Produzir a avaliação preliminar quantitativa dos métodos de estimação usando dados oficiais do Balanço Energético do Estado do Espírito Santo (BEES)."],
    ["Base usada no piloto", "Tabela 2.1.2 do BEES 2026: evolução da Produção, Importação, Exportação e Consumo Final de 2012 a 2025, em mil tep."],
    ["Base adicional preparada", "Tabela 3.1.1 do BEES 2026: produção de energia primária por fonte no Espírito Santo, 2016–2025."],
    ["Experimento", "Backtesting por supressão controlada de um ano: cada ano de 2014 a 2023 é tratado como ausente e reconstruído sem utilizar seu valor observado."],
    ["Métodos comparados", "Persistência do ano anterior; interpolação linear entre anos adjacentes; regressão linear local usando dois anos anteriores e dois posteriores."],
    ["Amostra", "4 séries × 10 anos mascarados = 40 casos de validação por método."],
    ["Métricas", "MAE, RMSE, EM e WAPE, conforme a Seção 3.4 da dissertação."],
    ["Interpretação", "Avaliação preliminar de lacunas internas em séries temporais. A reconciliação sob restrições físicas e contábeis é tratada nos produtos subsequentes."],
    ["Rastreabilidade da base", "Os valores foram registrados a partir das tabelas oficiais do BEES 2026. A ARSP também disponibiliza a série consolidada 2008–2025 em arquivo próprio."],
    ["Próximo passo", "Os resultados subsidiam a avaliação preliminar da metodologia, complementada pelos Produtos 04 a 08."],
    ["Convenção do erro", "Erro e = y − ŷ (observado menos estimado), conforme a Equação (4). EM positivo indica subestimação; EM negativo indica superestimação. WAPE = 100 × soma dos erros absolutos / soma dos valores observados."],
]
ws.get_range("A3:B13").values = leia
ws.get_range("A3:A13").format = LABEL_FMT
ws.get_range("B3:B13").format = BODY_FMT
ws.merge_cells("A14:H14")
ws.get_range("A14").values = [["ACHADO PRELIMINAR"]]
ws.get_range("A14:H14").format = SECTION_FMT
achados = [
    ["Resultado 1", "A interpolação reduziu o MAE agregado de 1.307,15 para 635,33 mil tep em relação à persistência, queda aproximada de 51%."],
    ["Resultado 2", "A interpolação apresentou o menor WAPE agregado (5,09%) e RMSE (918,15 mil tep). A regressão local também superou a persistência nessas métricas."],
    ["Resultado 3", "Não existe vencedor universal: pelo MAE, a regressão local foi melhor para Importação e Consumo Final, e a interpolação, para Produção e Exportação."],
    ["Implicação", "A escolha do método deve ser condicionada à série e ao tipo de lacuna, considerando múltiplas métricas, como adotado na metodologia da dissertação."],
]
ws.get_range("A16:B19").values = achados
ws.get_range("A16:A19").format = LABEL_FMT
ws.get_range("B16:B19").format = BODY_FMT
ws.get_range("A:A").format.column_width = 22
ws.get_range("B:B").format.column_width = 98
ws.get_range("C:H").format.column_width = 4

# ---------- BASE_FLUXOS ----------
ws = wb.worksheets.add("BASE_FLUXOS")
ws.merge_cells("A1:P1")
ws.get_range("A1").values = [["BEES 2026 — TABELA 2.1.2 — EVOLUÇÃO DO FLUXO ENERGÉTICO (mil tep)"]]
ws.get_range("A1:P1").format = TITLE_FMT
headers = [["Série"] + ANOS_FLUXOS + ["Fonte"]]
ws.get_range("A3:P3").values = headers
ws.get_range("A3:P3").format = HEADER_FMT
rows = []
for serie, vals in FLUXOS.items():
    rows.append([serie] + vals + ["BEES 2026, Tabela 2.1.2, p. 8"])
ws.get_range("A4:P7").values = rows
aplicar_base(ws, "A4:P7")
ws.get_range("A10:B13").values = [
    ["Fonte oficial", "ARSP — Balanço Energético do Estado do Espírito Santo 2026, ano base 2025."],
    ["Tabela", "2.1.2 — Evolução do Fluxo Energético do Espírito Santo."],
    ["URL", "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf"],
    ["Unidade", "mil tep (10³ tep)."],
]
ws.get_range("A10:A13").format = LABEL_FMT
ws.get_range("B10:B13").format = BODY_FMT
ws.get_range("A:A").format.column_width = 21
ws.get_range("B:O").format.column_width = 10
ws.get_range("P:P").format.column_width = 31
ws.freeze_panes.freeze_rows(3)

# ---------- BASE_PRODUCAO_FONTES ----------
ws = wb.worksheets.add("BASE_PRODUCAO_FONTES")
ws.merge_cells("A1:L1")
ws.get_range("A1").values = [["BEES 2026 — TABELA 3.1.1 — PRODUÇÃO DE ENERGIA PRIMÁRIA POR FONTE NO ES (mil tep)"]]
ws.get_range("A1:L1").format = TITLE_FMT
ws.get_range("A3:L3").values = [["Fonte"] + ANOS_FONTES + ["Origem"]]
ws.get_range("A3:L3").format = HEADER_FMT
rows = [[fonte] + vals + ["BEES 2026, Tabela 3.1.1, p. 9"] for fonte, vals in PRODUCAO_FONTES.items()]
ws.get_range(f"A4:L{3+len(rows)}").values = rows
aplicar_base(ws, f"A4:L{3+len(rows)}")
ws.get_range("A:A").format.column_width = 39
ws.get_range("B:K").format.column_width = 10
ws.get_range("L:L").format.column_width = 31
ws.freeze_panes.freeze_rows(3)

# ---------- BACKTEST_E1 ----------
ws = wb.worksheets.add("BACKTEST_E1")
ws.merge_cells("A1:W1")
ws.get_range("A1").values = [["EXPERIMENTO E1 — ANO AUSENTE — 2014 A 2023"]]
ws.get_range("A1:W1").format = TITLE_FMT
headers = [
    "Série","Ano mascarado","Valor real","Ano -2","Valor -2","Ano -1","Valor -1",
    "Ano +1","Valor +1","Ano +2","Valor +2",
    "Persistência","Interpolação","Regressão local",
    "Erro Persist.","Erro Interp.","Erro Reg.",
    "|Erro| Persist.","|Erro| Interp.","|Erro| Reg.",
    "Erro² Persist.","Erro² Interp.","Erro² Reg."
]
ws.get_range("A3:W3").values = [headers]
ws.get_range("A3:W3").format = HEADER_FMT

casos = montar_casos()
# Os campos L e M serão fórmulas; N é calculado por mínimos quadrados no Python.
for i, caso in enumerate(casos, start=4):
    ws.get_range(f"A{i}:K{i}").values = [[*caso[:11]]]
    ws.get_range(f"N{i}").values = [[caso[13]]]
    ws.get_range(f"L{i}").formulas = [[f"=G{i}"]]
    ws.get_range(f"M{i}").formulas = [[f"=(G{i}+I{i})/2"]]
    ws.get_range(f"O{i}:W{i}").formulas = [[
        f"=$C{i}-L{i}", f"=$C{i}-M{i}", f"=$C{i}-N{i}",
        f"=ABS(O{i})", f"=ABS(P{i})", f"=ABS(Q{i})",
        f"=O{i}^2", f"=P{i}^2", f"=Q{i}^2"
    ]]

aplicar_base(ws, "A4:W43")
ws.get_range("A:A").format.column_width = 18
ws.get_range("B:K").format.column_width = 11
ws.get_range("L:N").format.column_width = 15
ws.get_range("O:W").format.column_width = 14
ws.get_range("C4:W43").format.number_format = "0.00"
ws.get_range("B4:B43").format.number_format = "0"
ws.get_range("D4:D43").format.number_format = "0"
ws.get_range("F4:F43").format.number_format = "0"
ws.get_range("H4:H43").format.number_format = "0"
ws.get_range("J4:J43").format.number_format = "0"
ws.freeze_panes.freeze_rows(3)
ws.freeze_panes.freeze_columns(3)

# ---------- RESUMO_METRICAS ----------
ws = wb.worksheets.add("RESUMO_METRICAS")
ws.merge_cells("A1:L1")
ws.get_range("A1").values = [["RESULTADOS DO BACKTESTING — 40 CASOS POR MÉTODO"]]
ws.get_range("A1:L1").format = TITLE_FMT
ws.get_range("A3:G3").values = [["Série","Método","MAE (mil tep)","RMSE (mil tep)","EM (mil tep)","WAPE (%)","n"]]
ws.get_range("A3:G3").format = HEADER_FMT
ws.get_range("J3:L3").values = [["Ranking agregado (WAPE)","WAPE (%)","MAE (mil tep)"]]
ws.get_range("J3:L3").format = HEADER_FMT

series_blocos = [
    ("Produção", 4, 13),
    ("Importação", 14, 23),
    ("Exportação", 24, 33),
    ("Consumo final", 34, 43),
]
metodos = [
    ("Persistência", "O","R","U"),
    ("Interpolação", "P","S","V"),
    ("Regressão local", "Q","T","W"),
]
r = 4
for serie, ini, fim in series_blocos:
    for metodo, col_err, col_abs, col_sq in metodos:
        ws.get_range(f"A{r}:B{r}").values = [[serie, metodo]]
        ws.get_range(f"C{r}").formulas = [[f"=AVERAGE(BACKTEST_E1!{col_abs}{ini}:{col_abs}{fim})"]]
        ws.get_range(f"D{r}").formulas = [[f"=SQRT(AVERAGE(BACKTEST_E1!{col_sq}{ini}:{col_sq}{fim}))"]]
        ws.get_range(f"E{r}").formulas = [[f"=AVERAGE(BACKTEST_E1!{col_err}{ini}:{col_err}{fim})"]]
        ws.get_range(f"F{r}").formulas = [[f'=IF(SUM(BACKTEST_E1!C{ini}:C{fim})=0,"",100*SUM(BACKTEST_E1!{col_abs}{ini}:{col_abs}{fim})/SUM(BACKTEST_E1!C{ini}:C{fim}))']]
        ws.get_range(f"G{r}").formulas = [[f"=COUNT(BACKTEST_E1!{col_err}{ini}:{col_err}{fim})"]]
        r += 1

# Conjunto completo
for metodo, col_err, col_abs, col_sq in metodos:
    ws.get_range(f"A{r}:B{r}").values = [["Conjunto completo", metodo]]
    ws.get_range(f"C{r}").formulas = [[f"=AVERAGE(BACKTEST_E1!{col_abs}4:{col_abs}43)"]]
    ws.get_range(f"D{r}").formulas = [[f"=SQRT(AVERAGE(BACKTEST_E1!{col_sq}4:{col_sq}43))"]]
    ws.get_range(f"E{r}").formulas = [[f"=AVERAGE(BACKTEST_E1!{col_err}4:{col_err}43)"]]
    ws.get_range(f"F{r}").formulas = [[f'=IF(SUM(BACKTEST_E1!C4:C43)=0,"",100*SUM(BACKTEST_E1!{col_abs}4:{col_abs}43)/SUM(BACKTEST_E1!C4:C43))']]
    ws.get_range(f"G{r}").formulas = [[f"=COUNT(BACKTEST_E1!{col_err}4:{col_err}43)"]]
    r += 1

# Ranking agregado por WAPE.
for rr, ordem in zip(range(4, 7), (1, 2, 3)):
    ws.get_range(f"J{rr}").formulas = [[f"=INDEX($B$16:$B$18,MATCH(K{rr},$F$16:$F$18,0))"]]
    ws.get_range(f"K{rr}").formulas = [[f"=SMALL($F$16:$F$18,{ordem})"]]
    ws.get_range(f"L{rr}").formulas = [[f"=INDEX($C$16:$C$18,MATCH(K{rr},$F$16:$F$18,0))"]]

aplicar_base(ws, "A4:G18")
aplicar_base(ws, "J4:L6")
ws.get_range("C4:F18").format.number_format = "0.00"
ws.get_range("K4:L6").format.number_format = "0.00"
ws.get_range("A:A").format.column_width = 20
ws.get_range("B:B").format.column_width = 20
ws.get_range("C:F").format.column_width = 16
ws.get_range("G:G").format.column_width = 8
ws.get_range("H:I").format.column_width = 4
ws.get_range("J:J").format.column_width = 25
ws.get_range("K:L").format.column_width = 16
ws.freeze_panes.freeze_rows(3)

# ---------- RESULTADOS ----------
ws = wb.worksheets.add("RESULTADOS")
ws.merge_cells("A1:H1")
ws.get_range("A1").values = [["INTERPRETAÇÃO DO PRIMEIRO RESULTADO CIENTÍFICO"]]
ws.get_range("A1:H1").format = TITLE_FMT
resultados = [
    ["Pergunta do piloto", "É possível reconstruir valores anuais ausentes de fluxos energéticos estaduais com erro mensurável usando métodos simples e reproduzíveis?"],
    ["Resposta preliminar", "Sim. Nos 40 casos mascarados, métodos que usam informação bilateral reduziram substancialmente o erro em relação à simples persistência."],
    ["Melhor MAE agregado", "Interpolação: 635,33 mil tep, contra 1.307,15 mil tep na persistência."],
    ["Menor WAPE agregado", "Interpolação: 5,09%; regressão local: 5,65%; persistência: 10,46%."],
    ["Produção", "Interpolação apresentou menor MAE, RMSE e WAPE."],
    ["Importação", "Regressão local apresentou menor MAE, RMSE e WAPE."],
    ["Exportação", "Interpolação apresentou menor MAE, RMSE e WAPE."],
    ["Consumo final", "Regressão local apresentou menor MAE e WAPE; interpolação apresentou menor RMSE."],
]
ws.get_range("A3:B10").values = resultados
ws.get_range("A3:A10").format = LABEL_FMT
ws.get_range("B3:B10").format = BODY_FMT
ws.merge_cells("A12:H12")
ws.get_range("A12").values = [["INTERPRETAÇÃO METODOLÓGICA"]]
ws.get_range("A12:H12").format = SECTION_FMT
metodologia = [
    ["1", "Não há evidência, nesta avaliação preliminar, de que um único estimador seja superior para todos os fluxos energéticos."],
    ["2", "Isso sustenta a seleção do método segundo as características da série e da lacuna, em vez da aplicação de um único procedimento de estimação a toda a matriz."],
    ["3", "A etapa seguinte acrescenta as restrições físicas e contábeis do balanço, pois baixo erro de estimação não garante fechamento energético."],
    ["4", "O RMSE do backtesting é adotado como medida empírica da incerteza associada à estimação; seu quadrado aproxima a variância."],
    ["5", "Estes resultados constituem avaliação preliminar com o BEES, não a validação em base estadual distinta, realizada com o BEESP no Produto 09."],
]
ws.get_range("A14:B18").values = metodologia
ws.get_range("A14:A18").format = LABEL_FMT
ws.get_range("B14:B18").format = BODY_FMT
ws.get_range("A:A").format.column_width = 24
ws.get_range("B:B").format.column_width = 98

# ---------- REFERÊNCIAS ----------
ws = wb.worksheets.add("REFERENCIAS_ABNT")
ws.merge_cells("A1:D1")
ws.get_range("A1").values = [["REFERÊNCIAS ABNT — PRODUTO 03"]]
ws.get_range("A1:D1").format = TITLE_FMT
ws.get_range("A3:D3").values = [["Chave","Citação","Referência ABNT","Uso neste produto"]]
ws.get_range("A3:D3").format = HEADER_FMT
refs = [
    ["ARSP2026a", "(ARSP, 2026a)",
     "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026. Disponível em: https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf. Acesso em: 19 nov. 2026.",
     "Fonte dos dados oficiais das Tabelas 2.1.2 e 3.1.1."],
    ["ARSP2026b", "(ARSP, 2026b)",
     "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo: balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026. Disponível em: https://arsp.es.gov.br/balancoenergetico. Acesso em: 19 nov. 2026.",
     "Série consolidada oficial usada como referência complementar de rastreabilidade."],
    ["HYNDMAN2021", "(HYNDMAN; ATHANASOPOULOS, 2021)",
     "HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021. Disponível em: https://otexts.com/fpp3/. Acesso em: 20 nov. 2026.",
     "Referência para persistência, regressão e avaliação fora da amostra."],
    ["LITTLE2019", "(LITTLE; RUBIN, 2019)",
     "LITTLE, Roderick J. A.; RUBIN, Donald B. Statistical analysis with missing data. 3. ed. Hoboken: Wiley, 2019. DOI: 10.1002/9781119482260.",
     "Fundamentação para tratamento de dados incompletos."],
    ["NARASIMHAN2000", "(NARASIMHAN; JORDACHE, 2000)",
     "NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.",
     "Referência para as etapas subsequentes de reconciliação ponderada sob restrições."],
]
ws.get_range("A4:D8").values = refs
aplicar_base(ws, "A4:D8")
ws.get_range("A:A").format.column_width = 20
ws.get_range("B:B").format.column_width = 27
ws.get_range("C:C").format.column_width = 100
ws.get_range("D:D").format.column_width = 50
ws.get_range("A4:D8").format.wrap_text = True
ws.freeze_panes.freeze_rows(3)

# ---------------------------------------------------------------------
# 5. EXPORTAÇÃO
# ---------------------------------------------------------------------

SpreadsheetFile.export_xlsx(wb).save(OUTPUT)
print(f"Arquivo gerado: {OUTPUT}")
