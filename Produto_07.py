# -*- coding: utf-8 -*-
"""
Produto_07.py
=============
Gerador do Produto 07 — comparação de pesos no processo de reconciliação,
incluindo pesos arbitrários, pesos empíricos obtidos por backtesting e o
tratamento de variável ausente determinável como não medida, utilizando
cadeias selecionadas do Balanço Energético do Estado do Espírito Santo (BEES).

Relação com a dissertação
-------------------------
O experimento documenta a avaliação da reconciliação descrita na Seção 5.5
e no Apêndice B da dissertação. São comparadas quatro situações:

    S0 — valores iniciais, sem reconciliação;
    S1 — reconciliação WLS com pesos arbitrários;
    S2 — reconciliação WLS com pesos empíricos derivados do backtesting;
    S3 — variável ausente determinável tratada como não medida.

São realizadas 10.000 repetições para cada uma das três cadeias energéticas
(gás natural, gasolina e eletricidade), totalizando 30.000 realizações e
90.000 componentes de erro para cada situação avaliada.

Reprodutibilidade
-----------------
A simulação original é reproduzida com:

    numpy.random.default_rng(20261120)

O mesmo gerador pseudoaleatório é utilizado sequencialmente nas três cadeias.
Em cada realização:

1. geram-se primeiro os erros gaussianos das informações observadas;
2. em seguida sorteia-se, com reposição, um erro histórico da informação
   temporariamente retirada;
3. os desvios-padrão usados nos pesos WLS são recalculados a partir dos
   valores simulados da própria realização.

Esse terceiro ponto é importante para reproduzir exatamente os resultados,
principalmente na cadeia de eletricidade.

Convenção dos erros históricos
------------------------------
Na geração do Monte Carlo utiliza-se erro histórico = estimativa - referência,
conforme o Apêndice B. Essa convenção é inversa à Equação (4) da dissertação,
mas não altera MAE ou RMSE.

Fontes principais
-----------------
ARSP (2026a): Balanço Energético do Estado do Espírito Santo 2026,
ano-base 2025.
ARSP (2026b): balanços consolidados ES 2008–2025.
Narasimhan e Jordache (2000): reconciliação de dados por mínimos quadrados
ponderados.
Crowe, Garcia Campos e Hrymak (1983): formulação linear de reconciliação.
Efron e Tibshirani (1993): reamostragem bootstrap dos erros históricos.
Morris, White e Crowther (2019): planejamento e avaliação de estudos por
simulação de Monte Carlo.
Hyndman e Athanasopoulos (2021): avaliação fora da amostra/backtesting.

Dependências
------------
- numpy
- artifact_tool
"""

from pathlib import Path
from math import sqrt
import numpy as np
from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent

OUTPUT = BASE_DIR / "Produto_07_Comparacao_Pesos_BEES.xlsx"
SEED = 20261120
N_REP = 10_000

# -----------------------------------------------------------------------------
# 1. RESÍDUOS HISTÓRICOS — ORIUNDOS DO PRODUTO 06
# -----------------------------------------------------------------------------
# R1 — OIB total, lacuna de ponta, persistência; erro relativo.
R1 = np.array([
    0.09360485887817077,
    -0.11452072129073078,
    0.021875,
    -0.05662295415268883,
    -0.017282717282717283,
    -0.02579075425790754,
], dtype=float)

# R2 — consumo final de gasolina, lacuna de ponta, média móvel de 3 anos;
# erro absoluto em mil tep.
R2 = np.array([
    -11.06666666666672,
    -14.500000000000114,
    2.300000000000068,
    14.733333333333348,
    -0.6666666666666288,
    13.700000000000045,
    253.10000000000002,
    -137.3,
    -121.53333333333336,
    -93.59999999999997,
    -22.06666666666672,
], dtype=float)

# R3 — família de transformação, apenas referências |real| >= 100 mil tep;
# erro relativo do melhor método selecionado em cada série.
R3 = np.array([
    -0.07431192660550459, 0.051899101188750366, -0.22478693181818182,
    -0.41935483870967744, -0.22318125770653513, -0.2457757296466974,
    -0.6670934699103713, 0.2312992125984252, -0.2255729794933655,
    0.35686578743211794, 0.09368874950999607, -0.036267472610502456,
    0.22206832871652815, 0.36742424242424243, 0.2,
    0.3469387755102041, 0.5146831530139103, -0.1861635220125786,
    0.1588921282798834, -0.3307317073170732, -0.10208816705336426,
    -0.020454545454545454, 0.10552763819095477, 0.11484593837535013,
    0.4, 0.35638297872340424, 0.8431372549019608,
    -0.32450331125827814, 0.2689075630252101, -0.4166666666666667,
    -0.3003875968992248, 0.07360861759425494, -0.2775229357798165,
    -0.4342105263157895, 0.32891832229580575, 0.233502538071066,
    -0.3493150684931507, -0.9210526315789473, -1.28,
    0.441340782122905, -0.060897435897435896, 0.018867924528301886,
    -0.035830618892508145, -0.1717557251908397, 0.2899728997289973,
    -0.11818181818181818, -0.864406779661017, -0.09259259259259259,
    0.23651452282157676, -0.12363636363636364, -0.09836065573770492,
    0.3034188034188034, -0.35537190082644626, -0.14788732394366197,
    0.4391891891891892, 0.06093189964157706, 0.1722689075630252,
    -0.05179282868525897, -0.4506172839506173, 0.4594594594594595,
    -0.41578947368421054, 0.05555555555555555, -0.1346153846153846,
    0.14917127071823205, 0.016853932584269662, 0.1337579617834395,
    0.2822085889570552, 0.1362007168458782, 0.33799533799533804,
    0.3333333333333333, -0.12403100775193804, -0.4065040650406504,
    -0.012265978050355068, 0.007051282051282051, -0.024294156270518712,
    -0.26916666666666667, -0.056338028169014086, 0.14714714714714713,
    -0.0007513148009015778, 0.05401563610518834, -0.005718370264474625,
    0.0007142857142857143, -0.029616724738675958, 0.0008703220191470844,
    -0.02864816472694718, -0.36552567237163813, 0.012077294685990338,
    0.1375, -0.008403361344537815, 0.09246901811248809,
    -0.023414634146341463, -0.012845849802371542,
], dtype=float)

# -----------------------------------------------------------------------------
# 2. CASOS DE REFERÊNCIA DO BEES — ANO-BASE 2025
# -----------------------------------------------------------------------------
# Somente as variáveis ajustáveis entram nos vetores abaixo. Zeros estruturais
# e a linha Ajustes permanecem fixos, exatamente como descrito no Apêndice B.
CASOS = [
    {
        "nome": "Gás Natural",
        "abreviacao": "GN",
        "variaveis": ["Oferta Interna Bruta", "Total Transformação", "Consumo Final"],
        "referencia": np.array([1422.4, -341.7, 1151.5], dtype=float),
        "coef": np.array([1.0, 1.0, -1.0], dtype=float),
        "fixo": 70.9,  # Ajustes
        "indice_ausente": 0,
        "estimativa_2024": 1133.1,
        "pool": R1,
        "pool_nome": "R1",
        "erro_relativo": True,
        "sigma_emp_tipo": "relativo",
        "sigma_emp_param": 0.06412586771515486,
        "descricao_erro": "Bootstrap relativo OIB total",
        "tipos_observados": {1: "principal", 2: "principal"},
    },
    {
        "nome": "Gasolina",
        "abreviacao": "GAS",
        "variaveis": ["Oferta Interna Bruta", "Consumo Final"],
        "referencia": np.array([627.2, 627.2], dtype=float),
        "coef": np.array([1.0, -1.0], dtype=float),
        "fixo": 0.0,
        "indice_ausente": 1,
        "estimativa_2024": 599.4,
        "pool": R2,
        "pool_nome": "R2",
        "erro_relativo": False,
        "sigma_emp_tipo": "absoluto",
        "sigma_emp_param": 98.93632734585852,
        "descricao_erro": "Bootstrap absoluto gasolina CF",
        "tipos_observados": {0: "principal"},
    },
    {
        "nome": "Eletricidade",
        "abreviacao": "ELE",
        "variaveis": ["Oferta Interna Bruta", "Total Transformação", "Perdas", "Consumo Final"],
        "referencia": np.array([901.0, 625.9, -136.1, 1468.4], dtype=float),
        "coef": np.array([1.0, 1.0, 1.0, -1.0], dtype=float),
        "fixo": 77.6,  # Ajustes
        "indice_ausente": 1,
        "estimativa_2024": 583.5,
        "pool": R3,
        "pool_nome": "R3",
        "erro_relativo": True,
        "sigma_emp_tipo": "relativo",
        "sigma_emp_param": 0.3262527849622724,
        "descricao_erro": "Bootstrap relativo transformação",
        "tipos_observados": {0: "principal", 2: "perdas", 3: "principal"},
    },
]

# -----------------------------------------------------------------------------
# 3. FUNÇÕES NUMÉRICAS
# -----------------------------------------------------------------------------
def sigma_observada(valor, tipo):
    """Hipóteses experimentais do Produto 05, mantidas no Produto 07."""
    if tipo == "perdas":
        return max(0.05 * abs(valor), 3.0)
    return max(0.01 * abs(valor), 5.0)


def sigma_arbitraria(valor_estimado):
    """S1: desvio-padrão arbitrário da informação estimada."""
    return max(0.15 * abs(valor_estimado), 10.0)


def sigma_empirica(caso, valor_estimado, multiplicador=1.0):
    """S2: desvio-padrão empírico, direto ou normalizado, do Produto 06."""
    if caso["sigma_emp_tipo"] == "absoluto":
        base = caso["sigma_emp_param"]
    else:
        base = caso["sigma_emp_param"] * abs(valor_estimado)
    return multiplicador * base


def reconciliar_uma_restricao(x0, sigmas, coef, fixo):
    """
    Solução WLS para uma única restrição linear:
        coef @ x + fixo = 0

    Com matriz de covariância diagonal, a correção é proporcional às variâncias.
    """
    x0 = np.asarray(x0, dtype=float)
    sigmas = np.asarray(sigmas, dtype=float)
    coef = np.asarray(coef, dtype=float)
    variancias = sigmas ** 2
    residuo = float(coef @ x0 + fixo)
    denominador = float(np.sum((coef ** 2) * variancias))
    if denominador <= 0:
        raise ValueError("A soma ponderada das variâncias deve ser positiva.")
    return x0 - (variancias * coef * residuo / denominador)


def resolver_nao_medida(x0, coef, fixo, indice_ausente):
    """
    S3: preserva as informações observadas e determina diretamente a variável
    ausente pela restrição, quando existe uma única incógnita com coeficiente
    não nulo.
    """
    x = np.asarray(x0, dtype=float).copy()
    a = np.asarray(coef, dtype=float)
    i = indice_ausente
    if a[i] == 0:
        raise ValueError("A variável ausente precisa participar da restrição.")
    soma_demais = float(np.dot(np.delete(a, i), np.delete(x, i)) + fixo)
    x[i] = -soma_demais / a[i]
    return x


def metricas(erros):
    erros = np.asarray(erros, dtype=float)
    return {
        "RMSE": float(np.sqrt(np.mean(erros ** 2))),
        "MAE": float(np.mean(np.abs(erros))),
    }


def sigmas_reconciliacao(caso, x0, estrategia, multiplicador_empirico=1.0):
    """
    Calcula os sigmas usados no WLS a partir dos valores simulados da própria
    realização. Esse detalhe reproduz exatamente o experimento original.
    """
    sig = []
    for i, valor in enumerate(x0):
        if i == caso["indice_ausente"]:
            if estrategia == "S1":
                sig.append(sigma_arbitraria(valor))
            elif estrategia == "S2":
                sig.append(sigma_empirica(caso, valor, multiplicador_empirico))
            else:
                raise ValueError("Estratégia inválida para pesos.")
        else:
            sig.append(sigma_observada(valor, caso["tipos_observados"][i]))
    return np.array(sig, dtype=float)


def gerar_realizacao(caso, rng):
    """
    Gera uma realização S0:
    - observadas: erro normal N(0, sigma_ref^2);
    - ausente: bootstrap de resíduo histórico, com reposição.

    A ordem de sorteio é observadas -> bootstrap, reproduzindo o arquivo-base.
    """
    ref = caso["referencia"]
    x0 = ref.copy()

    # Erros gaussianos das informações observadas: o sigma de geração é
    # calculado sobre o valor de referência, e não sobre o valor já perturbado.
    for i in range(len(ref)):
        if i == caso["indice_ausente"]:
            continue
        sig_geracao = sigma_observada(ref[i], caso["tipos_observados"][i])
        x0[i] = ref[i] + rng.normal(0.0, sig_geracao)

    residuo = float(rng.choice(caso["pool"]))
    i = caso["indice_ausente"]
    if caso["erro_relativo"]:
        x0[i] = ref[i] * (1.0 + residuo)
    else:
        x0[i] = ref[i] + residuo
    return x0


def executar_monte_carlo(seed=SEED, n_rep=N_REP):
    """Executa S0–S3 e retorna métricas por cadeia e agregadas."""
    rng = np.random.default_rng(seed)
    estrategias = ["S0", "S1", "S2", "S3"]
    por_cadeia = {}
    todos_erros = {e: [] for e in estrategias}
    todos_erros_ausente = {e: [] for e in estrategias}

    for caso in CASOS:
        erros = {e: [] for e in estrategias}
        erros_ausente = {e: [] for e in estrategias}

        for _ in range(n_rep):
            x0 = gerar_realizacao(caso, rng)
            x_s1 = reconciliar_uma_restricao(
                x0,
                sigmas_reconciliacao(caso, x0, "S1"),
                caso["coef"],
                caso["fixo"],
            )
            x_s2 = reconciliar_uma_restricao(
                x0,
                sigmas_reconciliacao(caso, x0, "S2"),
                caso["coef"],
                caso["fixo"],
            )
            x_s3 = resolver_nao_medida(
                x0, caso["coef"], caso["fixo"], caso["indice_ausente"]
            )

            solucoes = {"S0": x0, "S1": x_s1, "S2": x_s2, "S3": x_s3}
            for estr, x in solucoes.items():
                e = x - caso["referencia"]
                erros[estr].extend(e.tolist())
                erros_ausente[estr].append(float(e[caso["indice_ausente"]]))
                todos_erros[estr].extend(e.tolist())
                todos_erros_ausente[estr].append(float(e[caso["indice_ausente"]]))

        por_cadeia[caso["nome"]] = {}
        for estr in estrategias:
            m = metricas(erros[estr])
            ma = metricas(erros_ausente[estr])
            por_cadeia[caso["nome"]][estr] = {
                "RMSE_vetor": m["RMSE"],
                "MAE_vetor": m["MAE"],
                "RMSE_ausente": ma["RMSE"],
                "MAE_ausente": ma["MAE"],
            }

    agregado = {}
    for estr in estrategias:
        m = metricas(todos_erros[estr])
        ma = metricas(todos_erros_ausente[estr])
        agregado[estr] = {
            "RMSE_vetor": m["RMSE"],
            "MAE_vetor": m["MAE"],
            "RMSE_ausente": ma["RMSE"],
            "MAE_ausente": ma["MAE"],
        }
    return por_cadeia, agregado


def executar_sensibilidade(fatores, seed=SEED, n_rep=N_REP):
    """
    Repete o mesmo experimento para cada multiplicador do sigma empírico.
    A semente é reiniciada em cada fator para que todas as comparações usem
    exatamente as mesmas realizações de S0.
    """
    saida = []
    for fator in fatores:
        rng = np.random.default_rng(seed)
        erros = []
        erros_ausente = []
        for caso in CASOS:
            for _ in range(n_rep):
                x0 = gerar_realizacao(caso, rng)
                sig = sigmas_reconciliacao(caso, x0, "S2", multiplicador_empirico=fator)
                x = reconciliar_uma_restricao(x0, sig, caso["coef"], caso["fixo"])
                e = x - caso["referencia"]
                erros.extend(e.tolist())
                erros_ausente.append(float(e[caso["indice_ausente"]]))
        m = metricas(erros)
        ma = metricas(erros_ausente)
        saida.append([fator, m["RMSE"], m["MAE"], ma["RMSE"], ma["MAE"]])
    return saida


def executar_deterministico():
    """Reproduz o cenário determinístico de 2025 com estimativa por persistência."""
    linhas = []
    for caso in CASOS:
        x0 = caso["referencia"].copy()
        x0[caso["indice_ausente"]] = caso["estimativa_2024"]
        s1 = reconciliar_uma_restricao(
            x0, sigmas_reconciliacao(caso, x0, "S1"), caso["coef"], caso["fixo"]
        )
        s2 = reconciliar_uma_restricao(
            x0, sigmas_reconciliacao(caso, x0, "S2"), caso["coef"], caso["fixo"]
        )
        s3 = resolver_nao_medida(x0, caso["coef"], caso["fixo"], caso["indice_ausente"])
        i = caso["indice_ausente"]
        e0 = x0 - caso["referencia"]
        e1 = s1 - caso["referencia"]
        e2 = s2 - caso["referencia"]
        e3 = s3 - caso["referencia"]
        linhas.append([
            caso["nome"], caso["variaveis"][i], caso["referencia"][i],
            caso["estimativa_2024"], sigma_arbitraria(x0[i]), sigma_empirica(caso, x0[i]),
            s1[i], s2[i], s3[i],
            abs(e0[i]), abs(e1[i]), abs(e2[i]), abs(e3[i]),
            sqrt(float(np.mean(e0 ** 2))), sqrt(float(np.mean(e1 ** 2))),
            sqrt(float(np.mean(e2 ** 2))), sqrt(float(np.mean(e3 ** 2))),
        ])
    return linhas

# -----------------------------------------------------------------------------
# 4. EXECUÇÃO DOS CÁLCULOS
# -----------------------------------------------------------------------------
POR_CADEIA, AGREGADO = executar_monte_carlo()
FATORES = [0.5, 0.75, 1.0, 1.25, 1.5, 2.0, 3.0, 5.0, 10.0]
SENSIBILIDADE = executar_sensibilidade(FATORES)
DETERMINISTICO = executar_deterministico()

# Verificações reprodutíveis dos quatro RMSE agregados publicados.
ALVOS = {
    "S0": 81.49829213047167,
    "S1": 30.198021068904396,
    "S2": 19.365065380712146,
    "S3": 10.953711218979416,
}
for chave, alvo in ALVOS.items():
    obtido = AGREGADO[chave]["RMSE_vetor"]
    if not np.isclose(obtido, alvo, rtol=0.0, atol=1e-12):
        raise RuntimeError(f"Falha de reprodução em {chave}: {obtido} != {alvo}")

# -----------------------------------------------------------------------------
# 5. ESTILO VISUAL
# -----------------------------------------------------------------------------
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
    "font": {"bold": True, "color": VERDE, "name": "Arial", "size": 10},
    "vertical_alignment": "top",
    "wrap_text": True,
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
    "wrap_text": True,
}


def formatar_base(ws, area):
    ws.get_range(area).format.font = {"name": "Arial", "size": 10}
    ws.get_range(area).format.vertical_alignment = "center"
    ws.get_range(area).format.wrap_text = True


def escrever_titulo(ws, texto, area):
    ws.merge_cells(area)
    primeira = area.split(":")[0]
    ws.get_range(primeira).values = [[texto]]
    ws.get_range(area).format = TITLE_FMT
    ws.get_range(area).format.row_height = 24

# -----------------------------------------------------------------------------
# 6. CONSTRUÇÃO DO ARQUIVO XLSX
# -----------------------------------------------------------------------------
wb = Workbook.create()

# --- LEIA-ME ------------------------------------------------------------------
ws = wb.worksheets.add("LEIA-ME")
escrever_titulo(ws, "PRODUTO 07 — COMPARAÇÃO DE PESOS NA RECONCILIAÇÃO", "A1:B1")
leia = [
    ["Objetivo", "Avaliar a influência dos critérios de ponderação e do tratamento da variável ausente sobre o desempenho da reconciliação de dados energéticos."],
    ["Função na pesquisa", "Comparar, nas mesmas lacunas controladas do BEES 2025, quatro situações: S0 sem reconciliação; S1 com pesos arbitrários; S2 com pesos empíricos; e S3 com a variável ausente determinável tratada como não medida."],
    ["Cadeias", "Gás natural, gasolina e eletricidade."],
    ["Informações temporariamente retiradas", "Gás natural: oferta interna bruta; gasolina: consumo final; eletricidade: total de transformação."],
    ["Ajustes e zeros estruturais", "Os valores publicados na linha Ajustes e os zeros estruturais são preservados. A reconciliação atua somente sobre as informações ajustáveis de cada cadeia."],
    ["S0 — valores iniciais", "As informações observadas recebem perturbações gaussianas; a informação temporariamente retirada recebe erro sorteado, com reposição, dos erros históricos do Produto 06."],
    ["S1 — pesos arbitrários", "Para a informação estimada, σ=max(15%|x̂|; 10 mil tep). Esse critério é uma hipótese comparativa oriunda do Produto 05."],
    ["S2 — pesos empíricos", "A incerteza da informação estimada é obtida do Produto 06: diretamente da própria série quando disponível ou por aproximação normalizada de série/família relacionada."],
    ["S3 — variável não medida", "A variável ausente determinável não recebe penalização própria na função objetivo. Com uma única restrição independente, seu valor decorre das demais informações e da relação do balanço."],
    ["Monte Carlo", f"{N_REP:,} repetições por cadeia, totalizando {3*N_REP:,} realizações e 90.000 componentes de erro por situação; semente reprodutível = {SEED}.".replace(",", ".")],
    ["Reamostragem", "Os erros históricos das informações temporariamente retiradas são reamostrados por bootstrap com reposição, preservando a distribuição empírica disponível sem impor normalidade."],
    ["Resultado principal", f"RMSE agregado: S0={AGREGADO['S0']['RMSE_vetor']:.2f}; S1={AGREGADO['S1']['RMSE_vetor']:.2f}; S2={AGREGADO['S2']['RMSE_vetor']:.2f}; S3={AGREGADO['S3']['RMSE_vetor']:.2f} mil tep."],
    ["Ganho S2 vs S1", f"Os pesos empíricos reduziram o RMSE agregado em {(1-AGREGADO['S2']['RMSE_vetor']/AGREGADO['S1']['RMSE_vetor'])*100:.1f}% e o MAE em {(1-AGREGADO['S2']['MAE_vetor']/AGREGADO['S1']['MAE_vetor'])*100:.1f}% em relação aos pesos arbitrários."],
    ["Variável temporariamente retirada", f"RMSE: {AGREGADO['S1']['RMSE_ausente']:.2f} → {AGREGADO['S2']['RMSE_ausente']:.2f} mil tep, redução de {(1-AGREGADO['S2']['RMSE_ausente']/AGREGADO['S1']['RMSE_ausente'])*100:.1f}%."],
    ["Resultado S3", f"O tratamento como não medida apresentou RMSE agregado de {AGREGADO['S3']['RMSE_vetor']:.2f} mil tep nas condições do experimento."],
    ["Análise de sensibilidade", "Multiplicadores de 0,5 a 10 aplicados ao σ empírico reduziram progressivamente o peso da estimativa. Para fator 10, o RMSE aproxima-se do resultado de S3."],
    ["Interpretação", "Os resultados não demonstram superioridade universal de uma estratégia. Eles mostram que uma informação estimada e uma variável ausente determinável pelas relações do balanço exigem tratamentos distintos."],
    ["Uso na dissertação", "Produto utilizado na Seção 5.5 e no Apêndice B; os resultados agregados correspondem à Tabela 6 e os dados de sensibilidade sustentam a Figura B.1."],
]
ws.get_range(f"A3:B{2+len(leia)}").values = leia
ws.get_range(f"A3:A{2+len(leia)}").format = LABEL_FMT
ws.get_range(f"B3:B{2+len(leia)}").format = BODY_FMT
ws.get_range("A:A").format.column_width = 29
ws.get_range("B:B").format.column_width = 105

# --- PARAMETROS ---------------------------------------------------------------
ws = wb.worksheets.add("PARAMETROS")
escrever_titulo(ws, "PARÂMETROS DAS ESTRATÉGIAS DE PONDERAÇÃO", "A1:J1")
headers = ["Item", "Contexto", "Estratégia", "Regra", "Valor/Parâmetro", "Origem", "Tipo de evidência", "Aplica-se a", "Status", "Observação"]
ws.get_range("A3:J3").values = [headers]
ws.get_range("A3:J3").format = HEADER_FMT
parametros = [
    ["Informação observada", "OIB/T/CF", "S1/S2/S3", "σ=max(1%|x|;5)", 0.01, "Produto 05", "Hipótese experimental", "observadas", "Fixo", "Na geração do erro usa-se o valor de referência; no WLS usa-se o valor simulado da realização."],
    ["Informação observada", "Perdas", "S1/S2/S3", "σ=max(5%|x|;3)", 0.05, "Produto 05", "Hipótese experimental", "perdas observadas", "Fixo", "Na geração do erro usa-se o valor de referência; no WLS usa-se o valor simulado da realização."],
    ["Informação estimada", "Qualquer", "S1", "σ=max(15%|x̂|;10)", 0.15, "Produto 05", "Hipótese comparativa", "variável retirada", "Comparador", "O sigma é recalculado a partir do valor simulado em cada realização."],
    ["Informação estimada", "GN — OIB", "S2", "σ=6,4126%×|x̂|", 0.06412586771515486, "Produto 06 — OIB total, ponta", "Aproximação normalizada", "OIB — gás natural", "Semi-empírico", "Não corresponde a histórico específico da OIB do gás natural."],
    ["Informação estimada", "Gasolina — CF", "S2", "σ=98,936 mil tep", 98.93632734585852, "Produto 06 — própria série", "Backtesting direto", "Consumo final — gasolina", "Empírico", "Valor absoluto proveniente do erro histórico da própria série."],
    ["Informação estimada", "Eletricidade — T", "S2", "σ=32,6253%×|x̂|", 0.3262527849622724, "Produto 06 — família transformação", "Aproximação por família", "Transformação — eletricidade", "Semi-empírico", "Não existe histórico específico da célula de transformação elétrica."],
    ["Variável ausente", "Determinável", "S3", "Sem penalização própria", None, "Seção 3.7 / Apêndice B", "Relação do balanço", "ausente determinável", "Avaliado", "Com uma incógnita e uma restrição independente, a variável é determinada pelas demais informações."],
    ["Linha Ajustes", "Todas", "S1/S2/S3", "Mantida fixa", None, "BEES 2026", "Dado de referência", "restrição", "Fixo", "Evita introduzir incerteza não calibrada na linha residual durante o experimento."],
]
ws.get_range("A4:J11").values = parametros
formatar_base(ws, "A4:J11")
for c,w in zip("ABCDEFGHIJ", [22,18,16,24,16,28,22,20,16,45]):
    ws.get_range(f"{c}:{c}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# --- RESIDUOS_EMPIRICOS -------------------------------------------------------
ws = wb.worksheets.add("RESIDUOS_EMPIRICOS")
escrever_titulo(ws, "RESÍDUOS HISTÓRICOS USADOS NO MONTE CARLO", "A1:H1")
ws.get_range("A3:H3").values = [["Pool", "Série/Família", "Índice", "Resíduo", "Tipo", "Critério", "Uso", "Fonte"]]
ws.get_range("A3:H3").format = HEADER_FMT
linhas = []
for i,v in enumerate(R1,1):
    linhas.append(["R1", "OIB total", i, float(v), "Relativo", "Ponta da série; persistência", "OIB — gás natural", "BEES 2026 / Produto 06"])
for i,v in enumerate(R2,1):
    linhas.append(["R2", "Gasolina — consumo final", i, float(v), "Absoluto (mil tep)", "Ponta da série; MM3", "Consumo final — gasolina", "BEES 2026 / Produto 06"])
for i,v in enumerate(R3,1):
    linhas.append(["R3", "Transformação pooled", i, float(v), "Relativo", "|real|≥100; melhor método por série", "Transformação — eletricidade", "BEES 2026 / Produto 06"])
ws.get_range(f"A4:H{3+len(linhas)}").values = linhas
formatar_base(ws, f"A4:H{3+len(linhas)}")
ws.get_range("A:A").format.column_width = 9
ws.get_range("B:B").format.column_width = 29
ws.get_range("C:C").format.column_width = 9
ws.get_range("D:D").format.column_width = 18
ws.get_range("E:E").format.column_width = 21
ws.get_range("F:F").format.column_width = 35
ws.get_range("G:G").format.column_width = 18
ws.get_range("H:H").format.column_width = 25
ws.freeze_panes.freeze_rows(3)

# --- DETERMINISTICO_2025 ------------------------------------------------------
ws = wb.worksheets.add("DETERMINISTICO_2025")
escrever_titulo(ws, "COMPARAÇÃO DETERMINÍSTICA — MESMAS LACUNAS CONTROLADAS", "A1:Q1")
headers = ["Energético", "Variável retirada", "Referência 2025", "Estimativa 2024", "σ arbitrário", "σ empírico", "Rec. S1", "Rec. S2", "Rec. S3 não medida", "Erro inicial", "Erro S1", "Erro S2", "Erro S3", "RMSE inicial", "RMSE S1", "RMSE S2", "RMSE S3"]
ws.get_range("A3:Q3").values = [headers]
ws.get_range("A3:Q3").format = HEADER_FMT
ws.get_range("A4:Q6").values = DETERMINISTICO
formatar_base(ws, "A4:Q6")
leituras = [
    ["Leitura 1", "No gás natural, S1 foi melhor que S2 no ponto determinístico de 2025; um único ano não é suficiente para declarar superioridade de uma ponderação."],
    ["Leitura 2", "Na gasolina, S1 e S2 produziram resultados praticamente equivalentes."],
    ["Leitura 3", "Na eletricidade, o sigma empírico aproximado por família deslocou maior parcela da correção para a variável retirada e reduziu seu erro."],
    ["Leitura 4", "S3 representa o tratamento da variável ausente determinável como não medida: não se introduz uma estimativa adicional na função objetivo."],
    ["Importante", "A avaliação principal é o experimento de Monte Carlo, e não estes três pontos determinísticos isolados."],
    ["Conclusão", "O comportamento heterogêneo reforça a distinção metodológica entre informação estimada e variável ausente determinável."],
]
ws.get_range("A9:B14").values = leituras
ws.get_range("A9:A14").format = LABEL_FMT
ws.get_range("B9:B14").format = BODY_FMT
ws.get_range("A:A").format.column_width = 20
ws.get_range("B:B").format.column_width = 33
ws.get_range("C:Q").format.column_width = 14
ws.freeze_panes.freeze_rows(3)

# --- MONTE_CARLO --------------------------------------------------------------
ws = wb.worksheets.add("MONTE_CARLO")
escrever_titulo(ws, "MONTE CARLO COM RESÍDUOS HISTÓRICOS — 10.000 REPETIÇÕES POR CADEIA", "A1:O1")
headers = ["Energético", "Estratégia", "RMSE vetor", "MAE vetor", "RMSE variável retirada", "MAE variável retirada", "Δ RMSE vs Inicial (%)", "Δ RMSE vs S1 (%)", "N", "Erro da lacuna", "Ruído observado", "Observação", None, "Estratégia", "RMSE agregado"]
ws.get_range("A3:O3").values = [headers]
ws.get_range("A3:O3").format = HEADER_FMT
rotulo = {"S0":"Inicial", "S1":"WLS arbitrário", "S2":"WLS empírico", "S3":"Não medida"}
rows=[]
for caso in CASOS:
    base = POR_CADEIA[caso["nome"]]["S0"]["RMSE_vetor"]
    s1 = POR_CADEIA[caso["nome"]]["S1"]["RMSE_vetor"]
    for estr in ["S0","S1","S2","S3"]:
        m = POR_CADEIA[caso["nome"]][estr]
        d_ini = 100.0*(1.0-m["RMSE_vetor"]/base) if estr != "S0" else 0.0
        d_s1 = None if estr == "S0" else 100.0*(1.0-m["RMSE_vetor"]/s1)
        rows.append([caso["nome"], rotulo[estr], m["RMSE_vetor"], m["MAE_vetor"], m["RMSE_ausente"], m["MAE_ausente"], d_ini, d_s1, N_REP, caso["descricao_erro"], "Gaussianas nas observadas; mesmas hipóteses em S1–S3", "Ajustes e zeros estruturais fixos", None, None, None])
# Inserir bloco de resumo lateral nas quatro primeiras linhas.
for j,estr in enumerate(["S0","S1","S2","S3"]):
    rows[j][13] = rotulo[estr]
    rows[j][14] = AGREGADO[estr]["RMSE_vetor"]
# Agregado final
base = AGREGADO["S0"]["RMSE_vetor"]
s1 = AGREGADO["S1"]["RMSE_vetor"]
for estr in ["S0","S1","S2","S3"]:
    m=AGREGADO[estr]
    d_ini=100.0*(1.0-m["RMSE_vetor"]/base) if estr!="S0" else 0.0
    d_s1=None if estr=="S0" else 100.0*(1.0-m["RMSE_vetor"]/s1)
    rows.append(["CONJUNTO",rotulo[estr],m["RMSE_vetor"],m["MAE_vetor"],m["RMSE_ausente"],m["MAE_ausente"],d_ini,d_s1,3*N_REP,"Pools históricos combinados","Mesmas hipóteses observadas","Resultado agregado",None,None,None])
ws.get_range("A4:O19").values = rows
formatar_base(ws, "A4:O19")
for c,w in zip("ABCDEFGHIJKLMNO", [18,18,14,14,19,19,18,18,10,31,38,28,4,18,15]):
    ws.get_range(f"{c}:{c}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

try:
    chart = ws.charts.add("bar", ws.get_range("N3:O7"))
    chart.title_text = "RMSE agregado por estratégia"
    chart.has_legend = False
    chart.bar_options.direction = "column"
    chart.bar_options.grouping = "clustered"
    chart.set_position("N9", "U24")
except Exception:
    pass

# --- SENSIBILIDADE_SIGMA ------------------------------------------------------
ws = wb.worksheets.add("SENSIBILIDADE_SIGMA")
escrever_titulo(ws, "SENSIBILIDADE — MULTIPLICADOR DO σ EMPÍRICO DA INFORMAÇÃO ESTIMADA", "A1:E1")
ws.get_range("A3:E3").values = [["Multiplicador σ", "RMSE agregado", "MAE agregado", "RMSE variável retirada", "MAE variável retirada"]]
ws.get_range("A3:E3").format = HEADER_FMT
ws.get_range("A4:E12").values = SENSIBILIDADE
formatar_base(ws, "A4:E12")
notas = [
    ["Achado", "O aumento do σ atribuído à informação estimada reduz seu peso na função objetivo e aproxima a solução do tratamento como variável não medida."],
    ["Resultado", f"Para fator 10, o RMSE agregado é {SENSIBILIDADE[-1][1]:.2f} mil tep, próximo aos {AGREGADO['S3']['RMSE_vetor']:.2f} mil tep de S3."],
    ["Interpretação", "Esse comportamento decorre, nas condições do experimento, da possibilidade de determinar a variável ausente pelas próprias restrições do balanço."],
    ["Cuidado", "O resultado não significa que atribuir maior incerteza às estimativas produza necessariamente melhor desempenho em outras situações."],
    ["Quando usar σ empírico", "Quando existe uma estimativa externa que carrega informação e deve ser conciliada com as restrições."],
    ["Quando tratar como não medida", "Quando a informação está ausente e as relações disponíveis são suficientes e independentes para determiná-la."],
    ["Relação com Produto 08", "O Produto 08 formaliza essa decisão por análise de posto, consistência e graus de liberdade."],
]
ws.get_range("A15:B21").values = notas
ws.get_range("A15:A21").format = LABEL_FMT
ws.get_range("B15:B21").format = BODY_FMT
ws.get_range("A:A").format.column_width = 24
ws.get_range("B:E").format.column_width = 25

try:
    chart = ws.charts.add("line", ws.get_range("A3:B12"))
    chart.title_text = "RMSE × multiplicador do σ empírico"
    chart.has_legend = False
    chart.set_position("G3", "O19")
except Exception:
    pass

# --- DECISAO_METODOLOGICA -----------------------------------------------------
ws = wb.worksheets.add("DECISAO_METODOLOGICA")
escrever_titulo(ws, "DECISÃO METODOLÓGICA APÓS O PRODUTO 07", "A1:E1")
ws.get_range("A3:E3").values = [["Situação", "Tratamento", "Peso/σ", "Justificativa", "Status na dissertação"]]
ws.get_range("A3:E3").format = HEADER_FMT
rows = [
    ["Dado diretamente disponível", "Usar após verificação de consistência", "Incerteza da fonte, quando disponível", "É a informação prioritária da metodologia.", "Adotar"],
    ["Dado disponível, porém inconsistente", "Reconciliar quando existirem restrições e redundância suficientes", "P=Σ⁻¹", "A reconciliação distribui os ajustes conforme as incertezas.", "Adotar"],
    ["Dado ausente determinável", "Determinar pelas relações do balanço antes de estimar", "Sem pseudo-medição", "A relação física/contábil fornece informação suficiente.", "Adotar"],
    ["Dado ausente não determinável", "Estimar e depois reconciliar, se aplicável", "σ do backtesting do estimador", "A informação externa é necessária para completar os graus de liberdade.", "Adotar"],
    ["Valor obtido por coeficiente técnico", "Tratar como estimativa rastreável", "Incerteza/sensibilidade do coeficiente", "O parâmetro adiciona informação externa ao balanço.", "Adotar"],
    ["Sem histórico específico", "Usar aproximação por série/família e declarar a limitação", "RMSE normalizado × escala", "É aproximação, não incerteza específica da célula.", "Adotar com cautela"],
    ["Linha Ajustes neste experimento", "Manter fixa", "Não ponderada", "Evita misturar incerteza não calibrada do residual com o teste dos pesos.", "Somente avaliação"],
    ["Aplicação a Pernambuco", "Classificar origem e tratamento antes da solução", "Depende da classe", "Preserva rastreabilidade e evita estimação desnecessária.", "Núcleo metodológico"],
]
ws.get_range("A4:E11").values = rows
formatar_base(ws, "A4:E11")
for c,w in zip("ABCDE", [30,38,27,55,22]):
    ws.get_range(f"{c}:{c}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# --- PIPELINE_V2 --------------------------------------------------------------
ws = wb.worksheets.add("PIPELINE_V2")
escrever_titulo(ws, "PIPELINE METODOLÓGICO CONSOLIDADO — DISSERTAÇÃO v16", "A1:H1")
ws.get_range("A3:H3").values = [["Etapa", "Pergunta", "Ação", "Classe", "Incerteza", "Restrição", "Saída", "Base"]]
ws.get_range("A3:H3").format = HEADER_FMT
rows = [
    [1, "O dado está disponível?", "Verificar fonte, conceito, unidade, período e abrangência.", "Disponível", "Da fonte, se informada", "Ainda não aplicada", "Dado qualificado", "Seções 4.2–4.3"],
    [2, "Existe fonte alternativa compatível?", "Recuperar a informação antes de estimar.", "Recuperado", "Da fonte alternativa", "Ainda não aplicada", "Dado recuperado", "Seção 4.3"],
    [3, "A variável ausente pode ser determinada?", "Analisar as relações e o posto da matriz das variáveis ausentes.", "Ausente", "—", "R_a x_a = b − R_d x_d", "Classificação estrutural", "Seções 3.7 e 5.4"],
    [4, "O sistema é suficiente e consistente?", "Determinar diretamente a variável pelas relações do balanço.", "Determinada", "Sem estimativa adicional", "Restrições do balanço", "Valor determinado", "Seções 3.7 e 4.3"],
    [5, "Persistem graus de liberdade?", "Aplicar método de estimação adequado à série e à lacuna.", "Estimada", "A avaliar", "Pode ser usada depois", "Estimativa", "Seção 4.4"],
    [6, "A estimativa foi validada?", "Executar backtesting e obter MAE, RMSE, EM e WAPE.", "Estimada", "RMSE empírico", "—", "Desempenho e σ̂", "Seções 3.4–3.5"],
    [7, "Há inconsistência residual e condições para reconciliar?", "Aplicar WLS com matriz de pesos P=Σ⁻¹.", "Ajustável", "Variâncias disponíveis", "R x = r", "Valores reconciliados", "Seções 3.6 e 4.6"],
    [8, "O resultado será incorporado à aplicação?", "Registrar fonte, transformação, método, parâmetro, limitação e versão.", "Metadado", "Auditável", "Auditável", "Resultado rastreável", "Seções 4.8 e 6"],
]
ws.get_range("A4:H11").values = rows
formatar_base(ws, "A4:H11")
for c,w in zip("ABCDEFGH", [9,33,47,18,22,25,24,21]):
    ws.get_range(f"{c}:{c}").format.column_width = w
ws.freeze_panes.freeze_rows(3)

# --- RESULTADOS ---------------------------------------------------------------
ws = wb.worksheets.add("RESULTADOS")
escrever_titulo(ws, "SÍNTESE CIENTÍFICA — PRODUTO 07", "A1:B1")
resultados = [
    ["Resultado 1", f"Pesos empíricos reduziram o RMSE agregado de {AGREGADO['S1']['RMSE_vetor']:.2f} para {AGREGADO['S2']['RMSE_vetor']:.2f} mil tep em relação aos pesos arbitrários ({(1-AGREGADO['S2']['RMSE_vetor']/AGREGADO['S1']['RMSE_vetor'])*100:.1f}%)."],
    ["Resultado 2", f"O MAE agregado caiu de {AGREGADO['S1']['MAE_vetor']:.2f} para {AGREGADO['S2']['MAE_vetor']:.2f} mil tep ({(1-AGREGADO['S2']['MAE_vetor']/AGREGADO['S1']['MAE_vetor'])*100:.1f}%)."],
    ["Resultado 3", f"Considerando apenas as variáveis temporariamente retiradas, o RMSE passou de {AGREGADO['S1']['RMSE_ausente']:.2f} para {AGREGADO['S2']['RMSE_ausente']:.2f} mil tep ({(1-AGREGADO['S2']['RMSE_ausente']/AGREGADO['S1']['RMSE_ausente'])*100:.1f}% de redução)."],
    ["Resultado 4", f"O tratamento da variável ausente determinável como não medida apresentou os menores erros agregados: RMSE={AGREGADO['S3']['RMSE_vetor']:.2f} e MAE={AGREGADO['S3']['MAE_vetor']:.2f} mil tep."],
    ["Resultado 5", "O ganho de S2 sobre S1 concentrou-se principalmente na eletricidade; no gás natural e na gasolina, os dois critérios de peso apresentaram desempenho próximo."],
    ["Resultado 6", "Para gás natural e eletricidade, os pesos empíricos são aproximações por série/família relacionada; para gasolina, a incerteza vem diretamente da própria série."],
    ["Resultado 7", f"Na análise de sensibilidade, o fator 10 levou o RMSE agregado a {SENSIBILIDADE[-1][1]:.2f} mil tep, valor próximo aos {AGREGADO['S3']['RMSE_vetor']:.2f} mil tep de S3."],
    ["Interpretação central", "Uma informação estimada e uma variável ausente determinável não são equivalentes. A primeira entra na reconciliação com incerteza; a segunda deve ser obtida pelas relações do balanço quando essas relações forem suficientes."],
    ["Limitação 1", "As incertezas das informações observadas são hipóteses experimentais, não incertezas de medição fornecidas pelas fontes originais."],
    ["Limitação 2", "Os resultados dependem das três cadeias selecionadas, da representatividade dos erros históricos e das hipóteses probabilísticas adotadas."],
    ["Limitação 3", "O menor erro agregado de S3 não implica superioridade em todas as fontes energéticas ou em outros sistemas de balanço."],
    ["Contribuição", "O Produto 07 sustenta a sequência metodológica final: determinar pelas relações internas antes de estimar; quando a estimação for necessária, quantificar sua incerteza e utilizá-la na reconciliação."],
    ["Uso no texto", "Resultados apresentados na Seção 5.5 e detalhados no Apêndice B da dissertação."],
]
ws.get_range(f"A3:B{2+len(resultados)}").values = resultados
ws.get_range(f"A3:A{2+len(resultados)}").format = LABEL_FMT
ws.get_range(f"B3:B{2+len(resultados)}").format = BODY_FMT
ws.get_range("A:A").format.column_width = 27
ws.get_range("B:B").format.column_width = 108

# --- REFERENCIAS_ABNT ---------------------------------------------------------
ws = wb.worksheets.add("REFERENCIAS_ABNT")
escrever_titulo(ws, "REFERÊNCIAS — PRODUTO 07", "A1:E1")
ws.get_range("A3:E3").values = [["Chave", "Citação", "Referência", "Uso neste produto", "URL/DOI"]]
ws.get_range("A3:E3").format = HEADER_FMT
refs = [
    ["ARSP2026a", "(ARSP, 2026a)", "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026.", "Valores de referência de 2025.", "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf"],
    ["ARSP2026b", "(ARSP, 2026b)", "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo: balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026.", "Séries históricas utilizadas no Produto 06 e nos pools de erros.", "https://arsp.es.gov.br/balancoenergetico"],
    ["NARASIMHAN2000", "(NARASIMHAN; JORDACHE, 2000)", "NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.", "Reconciliação ponderada e tratamento de variáveis não medidas.", ""],
    ["CROWE1983", "(CROWE; GARCIA CAMPOS; HRYMAK, 1983)", "CROWE, C. M.; GARCIA CAMPOS, Y. A.; HRYMAK, A. Reconciliation of process flow rates by matrix projection. Part I: the linear case. AIChE Journal, v. 29, n. 6, p. 881–888, 1983.", "Formulação linear da reconciliação sob restrições.", "https://doi.org/10.1002/aic.690290602"],
    ["EFRON1993", "(EFRON; TIBSHIRANI, 1993)", "EFRON, Bradley; TIBSHIRANI, Robert J. An introduction to the bootstrap. New York: Chapman & Hall, 1993.", "Reamostragem bootstrap com reposição dos erros históricos.", ""],
    ["MORRIS2019", "(MORRIS; WHITE; CROWTHER, 2019)", "MORRIS, Tim P.; WHITE, Ian R.; CROWTHER, Michael J. Using simulation studies to evaluate statistical methods. Statistics in Medicine, v. 38, n. 11, p. 2074–2102, 2019. DOI: 10.1002/sim.8086.", "Planejamento e interpretação do experimento por simulação.", "https://doi.org/10.1002/sim.8086"],
    ["HYNDMAN2021", "(HYNDMAN; ATHANASOPOULOS, 2021)", "HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021.", "Backtesting e avaliação dos erros de estimação utilizados no Produto 06.", "https://otexts.com/fpp3/"],
    ["EPE2022", "(EPE, 2022)", "EPE. Empresa de Pesquisa Energética. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, 2022.", "Estrutura física e contábil dos balanços energéticos.", "https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf"],
    ["KABBAZ2026", "(KABBAZ, 2026)", "KABBAZ, Denys Haluli. UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs. GitHub, 2026.", "Repositório dos produtos computacionais da dissertação.", "https://github.com/DenysHK/UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs"],
]
ws.get_range(f"A4:E{3+len(refs)}").values = refs
formatar_base(ws, f"A4:E{3+len(refs)}")
ws.get_range("A:A").format.column_width = 19
ws.get_range("B:B").format.column_width = 30
ws.get_range("C:C").format.column_width = 82
ws.get_range("D:D").format.column_width = 54
ws.get_range("E:E").format.column_width = 65
ws.freeze_panes.freeze_rows(3)

# -----------------------------------------------------------------------------
# 7. EXPORTAÇÃO
# -----------------------------------------------------------------------------
SpreadsheetFile.export_xlsx(wb).save(str(OUTPUT))
print(f"Arquivo gerado: {OUTPUT}")
print("RMSE agregado:")
for e in ["S0", "S1", "S2", "S3"]:
    print(f"  {e}: {AGREGADO[e]['RMSE_vetor']:.15f} mil tep")
