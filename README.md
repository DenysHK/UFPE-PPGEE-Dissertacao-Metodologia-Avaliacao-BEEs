# Metodologia Estatístico-Computacional para Balanços Energéticos Estaduais

Repositório computacional associado à dissertação de mestrado:

**METODOLOGIA ESTATÍSTICO-COMPUTACIONAL PARA ESTIMAÇÃO E RECONCILIAÇÃO DE DADOS EM BALANÇOS ENERGÉTICOS ESTADUAIS: validação em balanços consolidados e aplicação a Pernambuco**

**Autor:** Denys Haluli Kabbaz  
**Programa:** Programa de Pós-Graduação em Engenharia Elétrica — PPGEE/UFPE  
**Instituição:** Universidade Federal de Pernambuco — UFPE  
**Orientador:** Prof. Dr. Ronaldo Ribeiro Barbosa de Aquino  
**Ano:** 2027

---

## Sobre a pesquisa

A dissertação desenvolve e valida uma metodologia estatístico-computacional para o tratamento de dados incompletos em balanços energéticos estaduais, preservando as relações físicas e contábeis da matriz energética.

Foram adotados:

- **Balanço Energético Nacional — BEN:** referência metodológica e contábil;
- **Balanço Energético do Estado do Espírito Santo — BEES:** desenvolvimento e avaliação preliminar;
- **Balanço Energético do Estado de São Paulo — BEESP:** validação dos métodos de estimação;
- **Pernambuco:** aplicação da metodologia a casos selecionados.

A pesquisa **não tem como objetivo elaborar integralmente o Balanço Energético de Pernambuco — BEPE**, mas desenvolver, avaliar e aplicar procedimentos para tratamento rastreável e reproduzível de informações incompletas.

---

## Sequência metodológica

A metodologia prioriza, nesta ordem:

1. utilização de dados diretamente disponíveis;
2. recuperação de informações em fontes alternativas;
3. determinação de variáveis pelas relações internas do balanço;
4. estimação das informações ainda ausentes;
5. avaliação das estimativas por backtesting;
6. quantificação da incerteza;
7. verificação das restrições físicas e contábeis;
8. reconciliação dos dados, quando necessária e aplicável.

Essa sequência evita estimar estatisticamente uma variável que possa ser determinada diretamente pelas relações do próprio balanço.

---

## Produtos computacionais

O repositório contém **14 Produtos**. Cada Produto possui:

- um script Python (`Produto_nn.py`), responsável pela reprodução do procedimento computacional;
- uma planilha Excel (`.xlsx`), contendo dados, cálculos, hipóteses, resultados e referências.

| Produto | Conteúdo principal | Função na pesquisa |
|---|---|---|
| **01** | Matriz comparativa BEN–BEES–BEESP | Comparar estrutura e disponibilidade das bases energéticas |
| **02** | Lacunas e métodos de tratamento | Relacionar situações de ausência de dados aos procedimentos metodológicos |
| **03** | Backtesting — Espírito Santo | Avaliar preliminarmente os métodos de estimação |
| **04** | Reconciliação WLS — BEES | Testar a reconciliação por mínimos quadrados ponderados |
| **05** | Pipeline multicélula — BEES | Avaliar o tratamento simultâneo de múltiplas informações |
| **06** | Pesos empíricos por backtesting | Relacionar erro de validação, incerteza e ponderação |
| **07** | Comparação de pesos — BEES | Avaliar a influência dos critérios de ponderação na reconciliação |
| **08** | Determinação de variáveis — BEES | Verificar quais informações podem ser determinadas pelas relações internas do balanço |
| **09** | Backtesting estadual — BEESP | Validar os métodos de estimação em uma base estadual distinta |
| **10** | Eletricidade — Pernambuco 2025 | Demonstrar obtenção direta, conversão energética e compatibilidade conceitual |
| **11** | Óleo diesel — Pernambuco 2025 | Demonstrar obtenção direta de dado estadual e conversão energética |
| **12** | Etanol — Pernambuco, safra 2025/26 | Separar anidro e hidratado, converter energeticamente e verificar compatibilidade temporal |
| **13** | Bagaço de cana — Pernambuco 2025 | Estimar quantidade física por coeficiente técnico e realizar conversão energética |
| **14** | Balanço de eletricidade — Pernambuco | Aplicar de forma integrada as etapas metodológicas ao balanço estadual de eletricidade |

---

## Arquivos do repositório

```text
Produto_01.py
Produto_01_Matriz_Comparativa_BEN_ES_SP.xlsx

Produto_02.py
Produto_02_Lacunas_Metodos_Validacao.xlsx

Produto_03.py
Produto_03_Backtesting_ES_Piloto.xlsx

Produto_04.py
Produto_04_Reconciliacao_WLS_BEES.xlsx

Produto_05.py
Produto_05_Pipeline_Multicelula_BEES.xlsx

Produto_06.py
Produto_06_Pesos_Empiricos_Backtesting_BEES.xlsx

Produto_07.py
Produto_07_Comparacao_Pesos_BEES.xlsx

Produto_08.py
Produto_08_Determinacao_Variaveis_BEES.xlsx

Produto_09.py
Produto_09_Backtesting_Estadual_BEESP.xlsx

Produto_10.py
Produto_10_Aplicacao_Eletricidade_PE_2025.xlsx

Produto_11.py
Produto_11_Aplicacao_Oleo_Diesel_PE_2025.xlsx

Produto_12.py
Produto_12_Aplicacao_Etanol_PE_Safra_2025_26.xlsx

Produto_13.py
Produto_13_Aplicacao_Bagaco_Cana_PE_2025.xlsx

Produto_14.py
Produto_14_Balanco_Eletricidade_PE.xlsx
```

Os scripts devem gerar as respectivas planilhas. Para preservar a reprodutibilidade, alterações nos resultados devem ser realizadas no código e refletidas posteriormente pela geração de uma nova planilha, evitando modificações manuais isoladas no `.xlsx`.

---

## Métodos de estimação e métricas

Os métodos temporais avaliados na dissertação são:

- persistência;
- interpolação linear;
- regressão linear local.

O desempenho é avaliado por:

- **MAE** — erro absoluto médio;
- **RMSE** — raiz do erro quadrático médio;
- **EM** — erro médio;
- **WAPE** — erro percentual absoluto ponderado.

O RMSE obtido no backtesting é utilizado como medida empírica da incerteza associada às estimativas.

---

## Determinação e reconciliação

Antes da estimação, verifica-se se as variáveis ausentes podem ser determinadas pelas próprias relações físicas e contábeis do balanço.

Quando as relações disponíveis são suficientes e independentes, a variável é **determinada diretamente**. A estimação é utilizada somente quando permanecem graus de liberdade não determinados.

Quando aplicável, a reconciliação é realizada por **mínimos quadrados ponderados**, ajustando conjuntamente as informações sob as restrições do balanço.

---

## Aplicação a Pernambuco

Os Produtos **10 a 13** representam diferentes situações de disponibilidade e tratamento de informações:

- **eletricidade:** dado institucional disponível com necessidade de verificação conceitual;
- **óleo diesel:** dado estadual diretamente disponível;
- **etanol anidro e hidratado:** dados disponíveis por produto, referentes à safra 2025/26;
- **bagaço de cana:** informação não diretamente disponível, estimada por coeficiente técnico.

O **Produto 14** aplica de forma integrada a metodologia ao balanço de eletricidade de Pernambuco entre 2021 e 2025, incluindo compatibilização de fontes, análise de posto, avaliação de hipóteses de estimação, backtesting e verificação da aplicabilidade da reconciliação.

Com os dados públicos disponíveis, a importação líquida de eletricidade de Pernambuco não pôde ser determinada de forma única, sendo obtido apenas um limite inferior para 2025.

---

## Reprodutibilidade e rastreabilidade

Os Produtos foram estruturados para registrar:

- fonte original dos dados;
- período de referência;
- unidade;
- tratamento aplicado;
- coeficientes e parâmetros utilizados;
- hipóteses adotadas;
- resultados intermediários;
- resultados finais.

A rastreabilidade permite distinguir valores diretamente observados, recuperados em fontes alternativas, determinados pelas relações do balanço e estimados por procedimentos estatísticos.

---

## Citação

**KABBAZ, Denys Haluli. _UFPE-PPGEE-Dissertacao-Metodologia-Avaliacao-BEEs_. GitHub, 2026.**

---

## Observação

Este repositório constitui material computacional de apoio à dissertação de mestrado e deve ser interpretado em conjunto com os critérios metodológicos, hipóteses, limitações e fontes apresentados no texto da pesquisa.
