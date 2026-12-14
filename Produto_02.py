# -*- coding: utf-8 -*-
"""
Produto_02.py
==============

Gerador do Produto 02 da dissertação:
"Metodologia estatístico-computacional para estimação e reconciliação
de dados em balanços energéticos estaduais".

Arquivo gerado:
    Produto_02_Lacunas_Metodos_Validacao.xlsx

Objetivo
--------
Documentar a classificação das situações de informação incompleta,
os procedimentos de tratamento, os métodos efetivamente adotados,
o desenho de avaliação/validação e as métricas utilizadas na dissertação.

Requisitos:
    pip install artifact_tool

Observação:
    O conteúdo foi atualizado para refletir a versão v16 da dissertação.
    Elementos exploratórios do planejamento inicial são identificados como
    "não adotados" ou "registro histórico", evitando confundi-los com o
    protocolo metodológico final.
"""

from pathlib import Path
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent

OUTPUT = BASE_DIR / "Produto_02_Lacunas_Metodos_Validacao.xlsx"
# ---------------------------------------------------------------------
# Paleta e padrões visuais
# ---------------------------------------------------------------------
VERDE_ESCURO = "#4F5D3A"
VERDE_MEDIO = "#7A8A5A"
VERDE_CLARO = "#E9EEDF"
DOURADO = "#C4A35A"
CINZA_CLARO = "#F2F2F2"
BRANCO = "#FFFFFF"
TEXTO = "#2F2F2F"

TITLE_FMT = {
    "fill": VERDE_ESCURO,
    "font": {"name": "Arial", "size": 13, "bold": True, "color": BRANCO},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
    "wrap_text": True,
}
HEADER_FMT = {
    "fill": VERDE_MEDIO,
    "font": {"name": "Arial", "size": 9.3, "bold": True, "color": BRANCO},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
    "wrap_text": True,
}
BODY_FMT = {
    "font": {"name": "Arial", "size": 9.3, "color": TEXTO},
    "vertical_alignment": "top",
    "wrap_text": True,
}
LABEL_FMT = {
    "fill": VERDE_CLARO,
    "font": {"name": "Arial", "size": 9.5, "bold": True, "color": VERDE_ESCURO},
    "vertical_alignment": "top",
    "wrap_text": True,
}
SECTION_FMT = {
    "fill": DOURADO,
    "font": {"name": "Arial", "size": 11, "bold": True, "color": TEXTO},
    "horizontal_alignment": "center",
    "vertical_alignment": "center",
    "wrap_text": True,
}

def set_title(sheet, cell_range, text):
    sheet.merge_cells(cell_range)
    top_left = cell_range.split(":")[0]
    sheet.get_range(top_left).values = [[text]]
    sheet.get_range(cell_range).format = TITLE_FMT
    sheet.get_range(cell_range).format.row_height = 24

def set_table(sheet, start_cell, data, header_rows=(0,), widths=None):
    """Escreve matriz 2D e aplica estilo de cabeçalho/corpo."""
    start_col = ord(start_cell[0].upper()) - 65
    start_row = int(start_cell[1:]) - 1
    nrows = len(data)
    ncols = max(len(r) for r in data)
    # normaliza
    matrix = [list(r) + [None] * (ncols - len(r)) for r in data]
    end_col = chr(65 + start_col + ncols - 1)
    end_row = start_row + nrows
    rng = sheet.get_range(f"{start_cell}:{end_col}{end_row}")
    rng.values = matrix
    rng.format = BODY_FMT
    for hr in header_rows:
        rr = start_row + hr + 1
        sheet.get_range(f"{chr(65+start_col)}{rr}:{end_col}{rr}").format = HEADER_FMT
    if widths:
        for i, w in enumerate(widths):
            col = chr(65 + start_col + i)
            sheet.get_range(f"{col}:{col}").format.column_width = w

def apply_common(sheet, freeze_row=3):
    if freeze_row:
        sheet.freeze_panes.freeze_rows(freeze_row)

wb = Workbook.create()

# =====================================================================
# 1) LEIA-ME
# =====================================================================
s = wb.worksheets.add("LEIA-ME")
set_title(s, "A1:B1", "PRODUTO 2 — LACUNAS × MÉTODOS × VALIDAÇÃO")
leia = [
    ["Objetivo", "Relacionar os tipos de ausência, insuficiência e inconsistência de dados aos procedimentos de tratamento utilizados na dissertação, distinguindo recuperação em fonte alternativa, determinação pelas relações do balanço, estimação, avaliação da incerteza e reconciliação."],
    ["Versão", "Atualizado para compatibilidade com a Dissertacao_v16."],
    ["Escopo", "BEN: referência metodológica; BEES: desenvolvimento e avaliação preliminar; BEESP: validação dos métodos de estimação; Pernambuco: aplicação a casos selecionados."],
    ["Sequência metodológica", "1) usar dado disponível; 2) buscar fonte alternativa; 3) verificar determinação pelas relações internas; 4) estimar apenas se necessário; 5) avaliar desempenho/incerteza; 6) reconciliar quando houver inconsistência residual e informação suficiente."],
    ["Métodos temporais adotados", "Persistência, interpolação linear e regressão linear local."],
    ["Outras formas de obtenção", "Coeficientes técnicos com fonte identificável, quando houver relação física/produtiva/operacional compatível; determinação direta mediante análise das relações do balanço."],
    ["Validação", "Backtesting com retirada temporária de valores conhecidos e comparação com os registros originais."],
    ["Métricas principais", "MAE, RMSE, EM e WAPE. O RMSE é utilizado como medida empírica da incerteza das estimativas."],
    ["Reconciliação", "Mínimos quadrados ponderados sob restrições físicas e contábeis, com matriz de pesos baseada na inversa da matriz de covariância; quando não há covariâncias estimáveis, adota-se matriz diagonal."],
    ["Monte Carlo", "Usado para avaliar estratégias de reconciliação; 10.000 repetições por cadeia (gás natural, gasolina e eletricidade), totalizando 30.000 realizações."],
    ["Produto acadêmico", "Subsídio às Seções 3.2–3.9, 4.3–4.7 e 5.1–5.9 da dissertação."],
    ["Próximo produto", "Produto 03 — backtesting do Espírito Santo para avaliação preliminar dos métodos de estimação."],
]
s.get_range("A3:B14").values = leia
s.get_range("A3:A14").format = LABEL_FMT
s.get_range("B3:B14").format = {"font":{"name":"Arial","size":11,"color":TEXTO},"wrap_text":True,"vertical_alignment":"top"}
s.get_range("A:A").format.column_width = 24
s.get_range("B:B").format.column_width = 118
s.freeze_panes.freeze_rows(1)

set_title(s, "A16:B16", "REGISTRO DO PLANEJAMENTO EXPLORATÓRIO — NÃO CONFUNDIR COM O PROTOCOLO FINAL")
s.get_range("A16:B16").format = SECTION_FMT
hist = [
    ["Métodos considerados e não adotados como núcleo", "Rateio proporcional, Ridge/Lasso, RAS, entropia cruzada e Small Area Estimation foram considerados em etapas exploratórias. RAS e entropia cruzada são mencionados na dissertação como alternativas, mas não foram empregados no núcleo do estudo."],
    ["Métricas exploratórias", "sMAPE e outras medidas foram avaliadas no planejamento inicial, mas a dissertação consolidou MAE, RMSE, EM e WAPE como métricas principais."],
    ["Municipalização", "A desagregação municipal não integra o escopo executado da dissertação; a aplicação final concentra-se em casos estaduais de Pernambuco."],
]
s.get_range("A18:B20").values = hist
s.get_range("A18:A20").format = LABEL_FMT
s.get_range("B18:B20").format = {"font":{"name":"Arial","size":10.5},"wrap_text":True,"vertical_alignment":"top"}

# =====================================================================
# 2) TAXONOMIA_LACUNAS
# =====================================================================
s = wb.worksheets.add("TAXONOMIA_LACUNAS")
set_title(s, "A1:J1", "CLASSIFICAÇÃO DAS SITUAÇÕES DE AUSÊNCIA, INSUFICIÊNCIA E INCONSISTÊNCIA")
tax = [
    ["Código","Situação identificada","Caracterização","Exemplo energético","Tratamento inicial","Método/ação subsequente","Pode ser determinado?","Requer estimação?","Risco principal","Base na dissertação"],
    ["T01","Dado disponível","Informação obtida diretamente de fonte identificada.","Vendas de óleo diesel publicadas pela ANP.","Utilizar após verificação de consistência.","Compatibilizar conceito, unidade, período e abrangência.","Não se aplica","Não","Usar dado existente com significado incorreto.","Seções 3.2, 4.3 e 6.3"],
    ["T02","Dado ausente na fonte consultada","Valor não informado na fonte inicialmente utilizada.","Informação elétrica ausente em uma publicação específica.","Buscar fonte alternativa compatível.","Registrar origem e verificar compatibilidade.","Possivelmente","Somente se fonte alternativa e relações não resolverem","Substituir dado sem rastreabilidade.","Seções 3.2 e 4.3"],
    ["T03","Série descontínua","Um ou mais períodos ausentes em série histórica.","Ano ausente em consumo ou produção.","Avaliar posição da lacuna e dados vizinhos.","Persistência, interpolação linear ou regressão linear local.","Em geral, não","Sim, se indeterminada","Quebras estruturais e extrapolação inadequada.","Seções 3.3, 4.4 e 4.5"],
    ["T04","Agregação incompatível","Dado existe em nível territorial, setorial ou temporal distinto do requerido.","Safra de etanol 2025/26 versus ano civil.","Compatibilizar ou registrar limitação.","Desagregação/adequação somente com base técnica identificada.","Às vezes","Às vezes","Converter períodos ou conceitos não equivalentes.","Seções 3.2, 4.3, 6.3"],
    ["T05","Divergência entre fontes","Valores diferentes para mesma variável e período.","Consumo residencial do BEN versus Anuário Elétrico.","Verificar origem, cobertura e critério metodológico.","Selecionar fonte compatível; reconciliar apenas quando pertinente.","Às vezes","Não necessariamente","Escolha arbitrária de fonte.","Seções 3.2, 4.3 e 6.5"],
    ["T06","Inconsistência física/contábil","Valores não satisfazem relações estabelecidas no balanço.","Oferta + transformação + perdas − consumo final ≠ 0.","Diagnosticar resíduo e incertezas.","Reconciliação por mínimos quadrados ponderados, quando aplicável.","Não","Não é estimação de lacuna; é ajuste","Forçar fechamento sem informação suficiente.","Seções 3.6, 4.6 e 5.5"],
    ["T07","Informação determinável","Valor ausente calculável de forma única pelas relações internas.","Variável ausente com posto da matriz igual ao nº de incógnitas.","Determinar antes de estimar.","Análise matricial de posto e consistência.","Sim","Não","Estimar desnecessariamente uma variável determinável.","Seções 3.7 e 5.4"],
    ["T08","Informação indeterminada","Relações disponíveis insuficientes; permanecem graus de liberdade.","Importação líquida de eletricidade de PE com dados públicos.","Identificar graus de liberdade e informação adicional necessária.","Estimar apenas se houver método justificável; caso contrário, registrar limite/ausência.","Não","Possivelmente","Criar falsa precisão.","Seções 3.7 e 6.5"],
    ["T09","Coeficiente técnico necessário","Quantidade física depende de relação técnica identificável.","Bagaço por tonelada de cana processada.","Selecionar coeficiente com fonte e contexto compatíveis.","Estimar quantidade física; depois converter em energia separadamente.","Não","Sim, por relação técnica","Confundir coeficiente físico com equivalência energética.","Seções 4.4, 6.3 e 6.4"],
]
set_table(s,"A3",tax,header_rows=(0,),widths=[10,23,38,34,34,38,18,18,34,24])
apply_common(s,3)

# =====================================================================
# 3) CADEIAS_ENERGETICAS
# =====================================================================
s = wb.worksheets.add("CADEIAS_ENERGETICAS")
set_title(s, "A1:L1", "CADEIAS ENERGÉTICAS — SITUAÇÕES DE DADOS E TRATAMENTO METODOLÓGICO")
chains = [
    ["Cadeia / energético","Situação analisada","Fonte(s) utilizada(s)","Problema principal","Código","Tratamento na dissertação","Método estatístico/técnico","Restrição/checagem","Validação","Prioridade no estudo","Observação metodológica","Seção"],
    ["Eletricidade — casos selecionados","Energia Distribuída em 2025","Neoenergia Pernambuco","Compatibilidade conceitual com consumo final estadual","T01/T05","Obtenção direta + conversão energética + checagem de conceito","Não aplicável","Não interpretar automaticamente como consumo final estadual","Rastreabilidade da fonte","Alta","Dado disponível não garante incorporação direta ao balanço.","6.3–6.4"],
    ["Óleo diesel","Vendas em PE em 2025","ANP","Venda estadual não é automaticamente consumo final do balanço","T01","Obtenção direta + conversão para tep","Não aplicável","Preservar significado original da variável","Rastreabilidade da fonte","Alta","Exemplo de dado diretamente disponível com ressalva conceitual.","6.3–6.4"],
    ["Etanol anidro e hidratado","Safra 2025/26","Conab/Vidal","Período de safra ≠ ano civil","T04","Separação por produto + conversão energética + limitação temporal","Não aplicável","Não usar diretamente como produção anual de 2025","Checagem temporal","Alta","Anidro e hidratado mantidos separados devido a fatores de equivalência distintos.","6.3–6.4"],
    ["Bagaço de cana","Quantidade física não disponível diretamente","IBGE + Tolmasquim/EPE","Necessidade de estimar bagaço a partir da cana processada","T09","Coeficiente técnico de 0,270 t/t + conversão por 0,213 tep/t","Coeficiente técnico","Distinguir geração física de bagaço da equivalência energética","Análise de plausibilidade","Alta","Resultado demonstrativo; coeficiente pode variar regionalmente.","6.3–6.4"],
    ["Eletricidade — balanço 2021–2025","Importação líquida e autoconsumos não medidos","EPE + Neoenergia","Quatro variáveis não medidas e uma relação por ano","T07/T08","Análise do posto e dos graus de liberdade; limite inferior para importação líquida","Determinação matricial; backtesting de séries","Relação oferta-demanda estadual","Backtesting das séries de PE","Muito alta","Reconciliação não se aplica porque faltam informação redundante e determinação completa.","6.5"],
    ["MMGD — teste de consistência","Geração estadual estimada a partir de FC médio nacional","EPE + dados de GD da distribuidora","Estimativa resulta menor que energia injetada e autoconsumo implícito negativo","T09/T08","Estimativa descartada por inconsistência física","Coeficiente/fator técnico","Geração ≥ energia injetada; autoconsumo ≥ 0","Teste físico","Alta","Exemplo de rejeição de estimativa incompatível com a física.","6.5"],
    ["BEES — séries agregadas","Produção, importação, exportação e consumo final","ARSP","Lacunas controladas para avaliação preliminar","T03","Backtesting 2014–2023","Persistência; interpolação; regressão linear local","Comparação com valor publicado","MAE, RMSE, EM, WAPE","Muito alta","Base de desenvolvimento e avaliação preliminar.","5.1–5.3"],
    ["BEESP — séries agregadas","Produção, importação, exportação e consumo final","SEMIL/SP","Lacunas controladas em base estadual distinta","T03","Backtesting 2017–2022","Persistência; interpolação; regressão linear local","Comparação com valor publicado","MAE, RMSE, EM, WAPE","Muito alta","Base de validação externa dos métodos de estimação.","5.7–5.8"],
]
set_table(s,"A3",chains,header_rows=(0,),widths=[27,34,28,38,12,40,31,40,28,18,42,14])
apply_common(s,3)

# =====================================================================
# 4) METODOS_CANDIDATOS
# =====================================================================
s = wb.worksheets.add("METODOS_CANDIDATOS")
set_title(s, "A1:J1", "MÉTODOS — PAPEL, CRITÉRIOS DE USO E STATUS NA DISSERTAÇÃO")
methods = [
    ["Método","Função","Quando usar","Dados exigidos","Restrição incorporada?","Vantagem","Limitação","Status final","Prioridade","Referência"],
    ["Persistência","Baseline temporal","Lacuna temporal; valor anterior disponível","Série temporal","Não","Simples e transparente","Não capta mudança de tendência","ADOTADO","Alta","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["Interpolação linear","Estimação temporal interna","Lacuna entre dois valores conhecidos","Valores anterior e posterior","Não","Simples; bom desempenho agregado nos testes","Restrita a lacunas internas","ADOTADO","Muito alta","BURDEN; FAIRES; BURDEN, 2016"],
    ["Regressão linear local","Estimação temporal local","Há observações vizinhas suficientes","Janela temporal local","Não","Representa tendência local","Sensível à janela e a mudanças abruptas","ADOTADO","Muito alta","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["Coeficiente técnico","Estimação por relação física/produtiva","Há relação técnica identificável e contexto compatível","Variável auxiliar + coeficiente documentado","Pode incorporar relação física","Rastreável e interpretável","Transferência regional pode introduzir viés","ADOTADO em casos específicos","Alta","EPE, 2022; TOLMASQUIM, 2016"],
    ["Determinação pelas relações internas","Determinação de variável ausente","Relações suficientes e independentes","Matriz de restrições + dados disponíveis","SIM","Evita estimação desnecessária","Exige posto suficiente e consistência","ADOTADO — etapa anterior à estimação","Muito alta","STANLEY; MAH, 1981; CROWE, 1989"],
    ["Mínimos quadrados ponderados (WLS)","Reconciliação","Há inconsistência residual e informação suficiente","Valores + variâncias/pesos + restrições","SIM","Pondera correções conforme incerteza","Depende da qualidade dos pesos e da estrutura do sistema","ADOTADO","Muito alta","NARASIMHAN; JORDACHE, 2000"],
    ["Bootstrap","Geração empírica de erros","Há histórico de erros de estimação","Erros históricos","Indireta","Preserva distribuição empírica sem impor normalidade","Não aumenta informação histórica independente","ADOTADO dentro do Monte Carlo","Alta","EFRON; TIBSHIRANI, 1993"],
    ["Monte Carlo","Avaliação de estratégias","Comparar desempenho sob múltiplas realizações","Distribuições/erros históricos + cenário","Pode aplicar restrições por realização","Avalia variabilidade das estratégias","Resultados dependem das hipóteses e amostras históricas","ADOTADO","Alta","MORRIS; WHITE; CROWTHER, 2019"],
    ["RAS / biproporcional","Balanceamento de matriz","Totais marginais conhecidos","Matriz-base + marginais","SIM","Clássico para marginais","Preserva estrutura do prior","NÃO ADOTADO; alternativa discutida","Baixa","BACHARACH, 1970"],
    ["Entropia cruzada","Recuperação de matriz incompleta","Informação parcial e prior","Prior + restrições","SIM","Flexível","Maior complexidade e não necessário ao escopo","NÃO ADOTADO; alternativa discutida","Baixa","GOLAN; JUDGE; ROBINSON, 1994"],
    ["Ridge/Lasso / SAE / rateios","Alternativas exploratórias","Situações específicas","Dados auxiliares adicionais","Variável","Podem ser úteis em outros escopos","Não foram necessários à dissertação executada","PLANEJAMENTO EXPLORATÓRIO","Baixa","Literatura específica"],
]
set_table(s,"A3",methods,header_rows=(0,),widths=[28,25,34,30,22,32,38,30,17,34])
apply_common(s,3)

# =====================================================================
# 5) DESENHO_EXPERIMENTAL
# =====================================================================
s = wb.worksheets.add("DESENHO_EXPERIMENTAL")
set_title(s, "A1:J1", "DESENHO DE AVALIAÇÃO E VALIDAÇÃO — PROCEDIMENTOS EXECUTADOS")
exp = [
    ["Experimento","Objetivo","Base","Retirada/perturbação","Métodos/estratégias","Repetições/casos","Métricas","Critério interpretativo","Limitação","Status"],
    ["E1 — Backtesting BEES","Avaliação preliminar dos métodos de estimação","BEES","Retirar cada ano de 2014 a 2023 em quatro séries","Persistência; interpolação linear; regressão linear local","40 casos por método","MAE, RMSE, EM, WAPE","Comparar desempenho agregado e por série","Desempenho depende da série e do tipo de lacuna","EXECUTADO"],
    ["E2 — Incerteza empírica","Definir incerteza associada às estimativas","Erros do backtesting BEES","Usar erros de reconstrução de valores conhecidos","Selecionar método por série/tipo de lacuna","Por série/tipo","RMSE","RMSE adotado como medida empírica da incerteza","Não é incerteza de medição da fonte original","EXECUTADO"],
    ["E3 — Determinação por posto","Verificar quando variável ausente é determinável","Sistemas de restrições de balanço","Remover informações e analisar independência das equações","Análise matricial de posto","Casos controlados","Posto; graus de liberdade; resíduo","Determinação única quando posto = nº de variáveis ausentes","Equações numerosas podem ser dependentes","EXECUTADO"],
    ["E4 — Reconciliação Monte Carlo","Comparar estratégias de ponderação e tratamento da variável ausente","BEES 2025: gás natural, gasolina e eletricidade","Lacuna controlada + erros gaussianos/reamostrados","S0 sem reconciliação; S1 pesos arbitrários; S2 pesos empíricos; S3 variável não medida","10.000 por cadeia; 30.000 realizações","RMSE e MAE","Menor erro não implica superioridade universal","Condicionado às cadeias e aos erros históricos","EXECUTADO"],
    ["E5 — Sensibilidade de pesos","Avaliar efeito da incerteza atribuída à estimativa","Mesmo experimento Monte Carlo","Multiplicar desvio-padrão empírico por fatores 0,5 a 10","WLS com pesos empíricos","Fatores selecionados","RMSE agregado","Aproximação ao caso de variável não medida quando peso tende a zero","Resultado específico das condições simuladas","EXECUTADO"],
    ["E6 — Backtesting BEESP","Validar métodos em base estadual distinta","BEESP","Retirar anos 2017–2022 em quatro séries","Persistência; interpolação linear; regressão linear local","24 casos por método","MAE, RMSE, EM, WAPE","Verificar manutenção do padrão de desempenho","Validação restrita às séries e lacunas analisadas","EXECUTADO"],
    ["E7 — Aplicações PE","Demonstrar aplicação a dados reais de Pernambuco","PE 2025","Sem mascaramento artificial","Obtenção direta; compatibilização; coeficiente técnico","4 casos","Rastreabilidade e consistência","Resultado coerente com conceito, período e unidade","Não constitui elaboração completa do BEPE","EXECUTADO"],
    ["E8 — Eletricidade PE","Aplicar todas as etapas a uma cadeia estadual","PE 2021–2025","Variáveis não medidas + teste de estimativa MMGD","Posto/graus de liberdade; coeficiente técnico; backtesting","5 séries + anos disponíveis","WAPE no backtesting; consistência física","Não forçar reconciliação quando faltam graus de liberdade/informação redundante","Dados públicos insuficientes para determinar importação líquida","EXECUTADO"],
]
set_table(s,"A3",exp,header_rows=(0,),widths=[26,34,28,40,42,25,26,42,40,18])
apply_common(s,3)

# =====================================================================
# 6) METRICAS
# =====================================================================
s = wb.worksheets.add("METRICAS")
set_title(s, "A1:H1", "MÉTRICAS DE VALIDAÇÃO E DIAGNÓSTICO")
metrics = [
    ["Métrica","Fórmula conceitual","O que mede","Quando usar","Ponto de atenção","Unidade","Principal?","Referência"],
    ["MAE","(1/n) Σ |y − ŷ|","Magnitude média dos erros","Backtesting e Monte Carlo","Depende da escala","mesma unidade","Sim","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["RMSE","sqrt[(1/n) Σ (y − ŷ)²]","Magnitude com maior influência de erros elevados","Backtesting e Monte Carlo","Sensível a desvios grandes","mesma unidade","Sim","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["EM","(1/n) Σ (y − ŷ)","Viés médio; positivo = subestimação, negativo = superestimação","Backtesting","Erros opostos podem se cancelar","mesma unidade","Sim","HYNDMAN; ATHANASOPOULOS, 2021"],
    ["WAPE","100 × Σ|y − ŷ| / Σ|y|","Erro percentual absoluto agregado","Backtesting","Indefinido quando o denominador é zero","%","Sim","KOLASSA; SCHÜTZ, 2007"],
    ["RMSE como incerteza empírica","σ̂_m = RMSE_m","Aproximação empírica da dispersão do método","Definição dos pesos de reconciliação","Não é incerteza de medição da fonte","mesma unidade","Sim","Dissertação v16, Seção 3.5"],
    ["Variância aproximada","σ̂_m² ≈ RMSE_m²","Variância usada na matriz diagonal de covariância","Reconciliação","Assume aproximação empírica","unidade²","Sim","NARASIMHAN; JORDACHE, 2000"],
    ["Resíduo da restrição","r = R x − d","Grau de não fechamento antes da reconciliação","Diagnóstico de consistência","Depende da definição correta da restrição","unidade do balanço","Complementar","Dissertação v16, Seção 3.6"],
    ["Grau de liberdade","g = n_a − posto(R_a)","Número de incógnitas ainda não determinadas","Análise de determinação","Válido para sistema linear consistente","contagem","Sim","STANLEY; MAH, 1981"],
]
set_table(s,"A3",metrics,header_rows=(0,),widths=[28,34,36,34,38,19,16,34])

# Exemplo reproduzível
s.merge_cells("A15:H15")
s.get_range("A15").values = [["EXEMPLO DE CÁLCULO — VALORES OBSERVADOS × ESTIMADOS"]]
s.get_range("A15:H15").format = SECTION_FMT
s.get_range("A17:H17").values = [["Observação","Observado","Estimado","Erro (y−ŷ)",None,"Métrica","Resultado",None]]
s.get_range("A17:D17").format = HEADER_FMT
s.get_range("F17:G17").format = HEADER_FMT
example = [
    [1,100,95,None,None,"MAE",None,None],
    [2,120,126,None,None,"RMSE",None,None],
    [3,80,88,None,None,"EM",None,None],
    [4,150,145,None,None,"WAPE",None,None],
    [5,200,210,None,None,None,None,None],
]
s.get_range("A18:H22").values = example
s.get_range("A18:H22").format = BODY_FMT
s.get_range("D18").formulas = [["=B18-C18"]]
s.get_range("D18:D22").fill_down()
s.get_range("G18").formulas = [["=SUM(ABS(D18),ABS(D19),ABS(D20),ABS(D21),ABS(D22))/5"]]
s.get_range("G19").formulas = [["=SQRT((D18^2+D19^2+D20^2+D21^2+D22^2)/5)"]]
s.get_range("G20").formulas = [["=SUM(D18:D22)/5"]]
s.get_range("G21").formulas = [["=100*SUM(ABS(D18),ABS(D19),ABS(D20),ABS(D21),ABS(D22))/SUM(ABS(B18),ABS(B19),ABS(B20),ABS(B21),ABS(B22))"]]
s.get_range("G18:G21").format.number_format = "0.00"
apply_common(s,3)

# =====================================================================
# 7) ALGORITMO_DECISAO
# =====================================================================
s = wb.worksheets.add("ALGORITMO_DECISAO")
set_title(s, "A1:H1", "ÁRVORE DE DECISÃO PARA TRATAMENTO DA INFORMAÇÃO")
alg = [
    ["Etapa","Pergunta","SIM → ação","NÃO → próxima ação","Método provável","Saída obrigatória","Teste de qualidade","Base na dissertação"],
    [1,"Dado diretamente disponível e compatível?","Utilizar após verificação.","Consultar fonte alternativa.","Verificação de consistência","Valor + metadados","Conceito, unidade, período, abrangência","4.2–4.3"],
    [2,"Há fonte alternativa compatível?","Recuperar e registrar origem.","Verificar relações internas do balanço.","Recuperação em fonte alternativa","Valor + metadados","Compatibilidade entre fontes","4.3"],
    [3,"A variável pode ser determinada de forma única pelas relações internas?","Determinar diretamente; não estimar.","Avaliar necessidade/possibilidade de estimação.","Análise de posto","Valor determinado","posto(R_a) = n_a e sistema consistente","3.7; 5.4"],
    [4,"Há lacuna temporal com dados suficientes?","Aplicar e comparar métodos adequados à posição da lacuna.","Verificar relação técnica ou registrar ausência.","Persistência; interpolação; regressão linear local","Estimativa rastreável","MAE, RMSE, EM, WAPE","3.3–3.5; 4.4–4.5"],
    [5,"Há relação física/produtiva e coeficiente técnico compatível?","Estimar quantidade física com fonte e hipótese explícitas.","Manter como indeterminada ou buscar informação adicional.","Coeficiente técnico","Estimativa + fonte + hipótese","Representatividade regional e dimensional","4.4; 6.3"],
    [6,"A estimativa pode ser avaliada em valores conhecidos?","Executar backtesting e obter RMSE empírico.","Explicitar limitação da incerteza.","Backtesting","Métricas + incerteza empírica","Não confundir com incerteza de medição","3.4–3.5"],
    [7,"Persistem inconsistências físicas/contábeis?","Verificar se a reconciliação é identificável e pertinente.","Registrar resultado sem ajuste.","Diagnóstico de restrições","Resíduo e posto","Informação suficiente e restrições bem definidas","3.6; 4.6"],
    [8,"Há informação suficiente para reconciliar?","Aplicar WLS com pesos justificados.","Não forçar fechamento; registrar graus de liberdade/limite.","WLS; P=C⁻¹","Valores reconciliados ou diagnóstico","Restrições satisfeitas após ajuste","3.6; 5.5; 6.5"],
    [9,"Origem, transformações e limitações estão documentadas?","Concluir e preservar rastreabilidade.","Completar documentação.","Auditoria","Origem, método, parâmetros, incerteza e limites","Reprodutibilidade","4.1–4.8"],
]
set_table(s,"A3",alg,header_rows=(0,),widths=[9,39,40,40,30,30,40,22])
apply_common(s,3)

# =====================================================================
# 8) PLANO_14_DIAS — preservado como registro histórico
# =====================================================================
s = wb.worksheets.add("PLANO_14_DIAS")
set_title(s, "A1:H1", "REGISTRO HISTÓRICO DO PLANEJAMENTO INICIAL — PRODUTO 02")
histplan = [
    ["Item","Planejamento inicial","Situação na dissertação v16","Resultado/encaminhamento","Produto relacionado","Seção","Natureza","Observação"],
    [1,"Conferir métodos candidatos","Concluído","Núcleo consolidado: persistência, interpolação e regressão linear local; WLS para reconciliação","02","3.3–3.6","Executado","Métodos adicionais ficaram fora do núcleo."],
    [2,"Obter e mapear base do Espírito Santo","Concluído","BEES usado no desenvolvimento e avaliação preliminar","03","5.1–5.3","Executado","Base consolidada estadual."],
    [3,"Executar backtesting preliminar","Concluído","40 casos por método no BEES","03/06","5.2–5.3","Executado","Métricas MAE, RMSE, EM e WAPE."],
    [4,"Implementar reconciliação ponderada","Concluído","WLS sob restrições físicas/contábeis","04/05/07","3.6; 5.5","Executado","Pesos empíricos derivados do backtesting."],
    [5,"Avaliar determinação de variáveis","Concluído","Análise de posto e graus de liberdade","08","3.7; 5.4","Executado","Determinar antes de estimar."],
    [6,"Validar em base distinta","Concluído","Backtesting no BEESP","09","5.7–5.8","Executado","24 casos por método."],
    [7,"Aplicar a Pernambuco","Concluído em casos selecionados","Eletricidade, diesel, etanol e bagaço; balanço elétrico 2021–2025","10–14","6","Executado","Não constitui elaboração integral do BEPE."],
    [8,"Municipalização/SAE","Não executado","Retirado do escopo da dissertação","—","1.6","Exploratório","Pode ser continuidade futura, não resultado desta pesquisa."],
    [9,"RAS/entropia cruzada","Não executado","Mantidos apenas como alternativas conceituais à WLS","—","3.6","Exploratório","Não utilizados nos resultados."],
]
set_table(s,"A3",histplan,header_rows=(0,),widths=[9,35,34,40,20,18,18,44])
apply_common(s,3)

# =====================================================================
# 9) REFERENCIAS_ABNT
# =====================================================================
s = wb.worksheets.add("REFERENCIAS_ABNT")
set_title(s, "A1:E1", "REFERÊNCIAS ABNT — PRODUTO 02")
refs = [
    ["Chave","Citação autor-data","Referência ABNT","Uso no Produto 02","URL/DOI"],
    ["EPE2022","(EPE, 2022)","EMPRESA DE PESQUISA ENERGÉTICA (EPE). Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, jun. 2022. (NT-EPE-DEA-SEE 005/2021).","Estrutura do balanço, classificação e compatibilização das informações.","https://www.epe.gov.br"],
    ["ARSP2026A","(ARSP, 2026a)","AGÊNCIA DE REGULAÇÃO DE SERVIÇOS PÚBLICOS DO ESPÍRITO SANTO (ARSP). Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, 2026.","Base de desenvolvimento/avaliação preliminar e dados de referência.","https://arsp.es.gov.br/balancoenergetico"],
    ["ARSP2026B","(ARSP, 2026b)","AGÊNCIA DE REGULAÇÃO DE SERVIÇOS PÚBLICOS DO ESPÍRITO SANTO (ARSP). Balanço Energético do Estado do Espírito Santo: balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026.","Séries históricas consolidadas utilizadas no desenvolvimento e na avaliação preliminar.","https://arsp.es.gov.br/balancoenergetico"],
    ["ARSP2018","(ARSP, 2018)","AGÊNCIA DE REGULAÇÃO DE SERVIÇOS PÚBLICOS DO ESPÍRITO SANTO (ARSP). Norma de Procedimento ARSP nº 001: elaborar o Balanço Energético do Estado do Espírito Santo. Vitória: ARSP, 2018.","Procedimentos de consistência e tratamento de discrepâncias.","https://arsp.es.gov.br"],
    ["SP2025B","(SÃO PAULO, 2025b)","SÃO PAULO (Estado). Secretaria de Meio Ambiente, Infraestrutura e Logística. Balanço Energético do Estado de São Paulo 2025: ano base 2024. São Paulo: SEMIL, 2025.","Base estadual distinta para validação dos métodos.","https://semil.sp.gov.br/sem/balanco-energetico-do-estado-de-sao-paulo/"],
    ["LITTLE2019","(LITTLE; RUBIN, 2019)","LITTLE, Roderick J. A.; RUBIN, Donald B. Statistical analysis with missing data. 3. ed. Hoboken: Wiley, 2019. DOI: 10.1002/9781119482260.","Fundamentação de dados ausentes.","https://doi.org/10.1002/9781119482260"],
    ["HYNDMAN2021","(HYNDMAN; ATHANASOPOULOS, 2021)","HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021.","Persistência, regressão e métricas de erro.","https://otexts.com/fpp3/"],
    ["BURDEN2016","(BURDEN; FAIRES; BURDEN, 2016)","BURDEN, Richard L.; FAIRES, J. Douglas; BURDEN, Annette M. Numerical analysis. 10. ed. Boston: Cengage Learning, 2016.","Interpolação linear.",""],
    ["KOLASSA2007","(KOLASSA; SCHÜTZ, 2007)","KOLASSA, Stephan; SCHÜTZ, Wolfgang. Advantages of the MAD/MEAN ratio over the MAPE. Foresight, n. 6, p. 40–43, 2007.","WAPE.",""],
    ["NARASIMHAN2000","(NARASIMHAN; JORDACHE, 2000)","NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.","Reconciliação por mínimos quadrados ponderados.",""],
    ["STANLEY1981","(STANLEY; MAH, 1981)","STANLEY, G. M.; MAH, R. S. H. Observability and redundancy in process data estimation. Chemical Engineering Science, v. 36, n. 2, p. 259–272, 1981. DOI: 10.1016/0009-2509(81)85004-X.","Posto, determinação e graus de liberdade.","https://doi.org/10.1016/0009-2509(81)85004-X"],
    ["CROWE1989","(CROWE, 1989)","CROWE, C. M. Observability and redundancy of process data for steady state reconciliation. Chemical Engineering Science, v. 44, n. 12, p. 2909–2917, 1989. DOI: 10.1016/0009-2509(89)85100-0.","Determinação de variáveis e independência das relações.","https://doi.org/10.1016/0009-2509(89)85100-0"],
    ["EFRON1993","(EFRON; TIBSHIRANI, 1993)","EFRON, Bradley; TIBSHIRANI, Robert J. An introduction to the bootstrap. New York: Chapman & Hall, 1993.","Reamostragem bootstrap dos erros históricos.",""],
    ["MORRIS2019","(MORRIS; WHITE; CROWTHER, 2019)","MORRIS, Tim P.; WHITE, Ian R.; CROWTHER, Michael J. Using simulation studies to evaluate statistical methods. Statistics in Medicine, v. 38, n. 11, p. 2074–2102, 2019. DOI: 10.1002/sim.8086.","Planejamento e interpretação da simulação de Monte Carlo.","https://doi.org/10.1002/sim.8086"],
    ["BACHARACH1970","(BACHARACH, 1970)","BACHARACH, Michael. Biproportional matrices and input-output change. Cambridge: Cambridge University Press, 1970.","Alternativa RAS discutida, não adotada.",""],
    ["GOLAN1994","(GOLAN; JUDGE; ROBINSON, 1994)","GOLAN, Amos; JUDGE, George; ROBINSON, Sherman. Recovering information from incomplete or partial multisectoral economic data. The Review of Economics and Statistics, v. 76, n. 3, p. 541–549, 1994. DOI: 10.2307/2109978.","Alternativa por entropia cruzada discutida, não adotada.","https://doi.org/10.2307/2109978"],
]
set_table(s,"A3",refs,header_rows=(0,),widths=[20,24,95,48,55])
apply_common(s,3)

# Ajustes gerais de altura
for i in range(9):
    sh = wb.worksheets.get_item_at(i)
    # As tabelas são textuais; altura automática por linha melhora a leitura.
    try:
        sh.get_range(sh.name + "!A1")  # no-op defensivo
    except Exception:
        pass

SpreadsheetFile.export_xlsx(wb).save(OUTPUT)
print(OUTPUT)
