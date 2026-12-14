# -*- coding: utf-8 -*-
"""
Produto_01.py
=============

Gerador reproduzível do arquivo:
    Produto_01_Matriz_Comparativa_BEN_ES_SP.xlsx

Dissertação
-----------
Metodologia estatístico-computacional para estimação e reconciliação de dados
em balanços energéticos estaduais: validação em balanços consolidados e
aplicação a Pernambuco.

Finalidade do Produto 01
------------------------
Documentar a comparação metodológica entre:
- Balanço Energético Nacional (BEN/EPE);
- Balanço Energético do Estado do Espírito Santo (BEES/ARSP);
- Balanço Energético do Estado de São Paulo (BEESP/SEMIL).

Esta versão foi harmonizada com a Dissertacao_v16. O BEN é tratado como
referência metodológica e contábil; o BEES como base de desenvolvimento e
avaliação preliminar; e o BEESP como segunda base estadual usada na validação
dos métodos de estimação.

Princípios incorporados
-----------------------
1. Dado ausente não implica estimação automática.
2. Primeiro se verificam fonte alternativa e determinação pelas relações internas.
3. Estimação é aplicada apenas às informações que permanecem indeterminadas.
4. O desempenho dos métodos é avaliado por MAE, RMSE, EM e WAPE.
5. O RMSE de backtesting é usado como medida empírica de incerteza.
6. A reconciliação adotada é por mínimos quadrados ponderados quando necessária
   e aplicável; RAS e entropia cruzada permanecem alternativas metodológicas.

Reprodutibilidade
-----------------
O arquivo XLSX é criado integralmente por este script; não é necessário editar
manualmente a planilha depois da execução.

Uso
---
    python Produto_01.py

ou:

    python Produto_01.py --output caminho/Produto_01_Matriz_Comparativa_BEN_ES_SP.xlsx

Dependência
-----------
artifact_tool
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from artifact_tool import Blob, SpreadsheetFile, Workbook

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Paleta visual
# ---------------------------------------------------------------------------
DARK = "#4F5D3A"
MID = "#7A8A5A"
LIGHT = "#E9EEDF"
GOLD = "#C4A35A"
WHITE = "#FFFFFF"
TEXT = "#2F2F2F"

PRIO_MED = "#E4F3E6"
PRIO_HIGH = "#FFF4D6"
PRIO_VHIGH = "#F8D7DA"
PRIO_VHIGH_FONT = "#7A1C1C"


# ---------------------------------------------------------------------------
# Conteúdo canônico alinhado à Dissertacao_v16
# ---------------------------------------------------------------------------
# O Produto 01 é documental. Os textos e referências ficam explícitos no código
# para tornar a versão do repositório auditável e independente de arquivos locais.
DATA = {'LEIA-ME': [['PRODUTO 01 — MATRIZ COMPARATIVA METODOLÓGICA BEN × ESPÍRITO SANTO × SÃO PAULO', None],
             [None, None],
             ['Objetivo',
              'Comparar, de forma rastreável, como BEN/EPE, BEES/ES e BEESP/SP estruturam, organizam, obtêm, tratam e verificam suas '
              'informações energéticas, documentando as diferenças relevantes para a metodologia da dissertação.'],
             ['Versão', 'v1.1 — alinhada à Dissertacao_v16 (14/12/2026)'],
             ['Uso acadêmico',
              'Base documental para a análise dos referenciais, a classificação das informações e a definição das etapas de determinação, '
              'estimação, avaliação da incerteza e reconciliação.'],
             ['Regra de evidência',
              'Cada afirmação relevante está associada a um ID na aba EVIDENCIAS, com documento, página/seção e URL.'],
             ['Status',
              'SIM = procedimento explicitamente documentado; PARCIAL = existe, mas sem protocolo geral/algoritmo completo; NÃO '
              'IDENTIFICADO = não localizado nas fontes revisadas nesta versão.'],
             [None, None],
             ['ACHADOS CONSOLIDADOS NA DISSERTAÇÃO', None],
             [None, None],
             ['1',
              'Os referenciais preservam a lógica matricial de oferta, transformação, perdas e consumo, com relações físicas e contábeis '
              'que permitem verificar a consistência das informações.'],
             ['2',
              'O BEN constitui a referência metodológica e contábil central para a organização das informações e para a definição das '
              'relações consideradas na pesquisa.'],
             ['3',
              'O BEES fornece séries históricas consolidadas e foi utilizado no desenvolvimento e na avaliação preliminar dos '
              'procedimentos de tratamento de dados.'],
             ['4',
              'O BEESP fornece uma segunda base estadual consolidada e foi utilizado para validar os métodos de estimação em uma base '
              'distinta da empregada no desenvolvimento.'],
             ['5',
              'A ausência de um dado não implica automaticamente estimação: primeiro são verificadas fontes alternativas e a possibilidade '
              'de determinação pelas relações internas do balanço.'],
             ['6',
              'A sequência metodológica consolidada é: dado disponível → fonte alternativa → determinação pelas relações do balanço → '
              'estimação quando necessária → avaliação da incerteza → reconciliação.'],
             [None, None],
             ['ENCAMINHAMENTO METODOLÓGICO', None],
             [None, None],
             ['Etapa',
              'Consolidar esta matriz como documentação dos referenciais e utilizar os Produtos subsequentes para avaliação computacional '
              'de estimação, determinação, incerteza e reconciliação.'],
             ['Saída', 'Produto 02 — classificação de lacunas e procedimentos de tratamento.'],
             ['Decisão científica',
              'BEN como referência metodológica; BEES para desenvolvimento e avaliação preliminar; BEESP para validação dos métodos de '
              'estimação; Pernambuco como contexto de aplicação.']],
 'MATRIZ_COMPARATIVA': [['MATRIZ COMPARATIVA METODOLÓGICA — BEN/EPE × ESPÍRITO SANTO/BEES × SÃO PAULO/BEESP',
                         None,
                         None,
                         None,
                         None,
                         None,
                         None,
                         None,
                         None],
                        [None, None, None, None, None, None, None, None, None],
                        ['Eixo',
                         'Critério',
                         'BEN / EPE',
                         'Espírito Santo / BEES',
                         'São Paulo / BEESP',
                         'Síntese crítica',
                         'Oportunidade para a dissertação',
                         'Prioridade',
                         'Evidências'],
                        ['Governança',
                         'Periodicidade / institucionalização',
                         'SIM — publicação anual da EPE; processo formal em etapas.',
                         'SIM — publicação anual da ARSP; existe Norma de Procedimento específica.',
                         'SIM — publicação anual da SEMIL.',
                         'Há institucionalização nos três casos, com diferenças no detalhamento das rotinas de coleta, tratamento e '
                         'revisão.',
                         'Separar governança institucional dos procedimentos estatístico-computacionais de tratamento dos dados.',
                         'Média',
                         'E01; E05; E07'],
                        ['Referencial',
                         'Aderência metodológica',
                         'Referência nacional; manual próprio do BEN.',
                         'SIM — declara seguir a metodologia do BEN, com ajustes às peculiaridades estaduais.',
                         'SIM — declara aderência ao BEN e à metodologia OLADE.',
                         'O BEN é a referência metodológica comum; BEES e BEESP fornecem bases estaduais consolidadas complementares.',
                         'Adotar BEN como referência metodológica; BEES para desenvolvimento/avaliação preliminar; BEESP para validação.',
                         'Alta',
                         'E01; E06; E07'],
                        ['Estrutura',
                         'Blocos da matriz',
                         'Energia primária, transformação, energia secundária e consumo final.',
                         'Reproduz oferta, transformação, perdas, consumo e ajustes em matriz consolidada.',
                         'Explicita quatro partes: energia primária, transformação, energia secundária e consumo final total.',
                         'A estrutura matricial fornece relações físicas e contábeis que podem ser representadas computacionalmente.',
                         'Representar as relações do balanço por matriz de restrições e verificar sua suficiência antes da estimação.',
                         'Alta',
                         'E02; E06; E07'],
                        ['Estrutura',
                         'Convenção de sinais',
                         'SIM — oferta positiva; entradas em transformação/perdas/consumo com sinais definidos; ajustes podem ser ±.',
                         'SIM — convenção explicitada para oferta, transformação, perdas e ajustes.',
                         'SIM — operações e sinais apresentados no capítulo metodológico.',
                         'As convenções de sinais e as identidades do balanço permitem verificações determinísticas de consistência.',
                         'Implementar testes automáticos de sinais, unidades e relações físicas e contábeis.',
                         'Alta',
                         'E02; E06; E09'],
                        ['Unidades',
                         'Unidade energética comum',
                         'tep; fatores baseados em PCI; eletricidade/hidráulica com equivalência de 860 kcal/kWh.',
                         'tep; segue fatores do BEN e PCI; usa 860 kcal/kWh para eletricidade/hidráulica.',
                         'toe/tep como unidade de referência; seção específica de unidades, poderes caloríficos e fatores.',
                         'A utilização de unidade energética comum permite compatibilizar diferentes fontes, desde que os fatores estejam '
                         'documentados.',
                         'Registrar e versionar fatores de conversão, distinguindo coeficientes técnicos de fatores de equivalência '
                         'energética.',
                         'Média',
                         'E03; E06; E08'],
                        ['Classificação',
                         'Classificação setorial / CNAE',
                         'SIM — manual contém correspondência BEN × CNAE 2.0.',
                         'PARCIAL — declara classificação semelhante à do BEN.',
                         'SIM — adota classificação do BEN e informa ajuste do processo para CNAE.',
                         'A compatibilidade de classificações setoriais condiciona a integração de bases administrativas e energéticas.',
                         'Documentar diferenças de classificação e agregação antes de incorporar qualquer informação ao balanço.',
                         'Alta',
                         'E01; E06; E08'],
                        ['Coleta',
                         'Coleta direta estruturada',
                         'SIM — questionários, formulários, ofícios, coleta online e contato com ~750 indústrias energo-intensivas.',
                         'SIM — solicitações por e-mail a agentes e concessionárias; relatório também lista diversas fontes setoriais.',
                         'PARCIAL — informa obtenção direta ou indireta junto a diversas entidades; protocolo operacional menos detalhado '
                         'na edição revisada.',
                         'A origem e a forma de obtenção variam entre sistemas e cadeias energéticas.',
                         'Registrar, para cada informação, fonte, período, unidade, abrangência e forma de obtenção.',
                         'Alta',
                         'E01; E05; E08'],
                        ['Qualidade',
                         'Checagem de consistência',
                         'SIM — série histórica, consumo específico, eficiência de processos, ordem de grandeza e balanços de '
                         'massa/energia.',
                         'SIM — compara com anos anteriores e com dados do ES no BEN.',
                         'PARCIAL — há tratamento, séries históricas e ajustes; não foi localizado protocolo de checagem tão detalhado '
                         'quanto BEN/ES.',
                         'BEN e BEES explicitam verificações históricas e de consistência úteis à triagem das informações.',
                         'Aplicar verificação de origem, cobertura, unidade, período, agregação e coerência antes de estimar.',
                         'Alta',
                         'E01; E05; E08'],
                        ['Qualidade',
                         'Retorno ao fornecedor quando há inconsistência',
                         'SIM — prevê retorno ao agente para retificação/complementação.',
                         'SIM — solicita correção ou justificativa ao fornecedor quando há grande discrepância.',
                         'NÃO IDENTIFICADO nesta versão da revisão.',
                         'O retorno ao fornecedor é uma prática institucional relevante quando há discrepâncias não explicadas.',
                         'Preservar trilha de auditoria para divergências, justificativas, correções e revisões.',
                         'Média',
                         'E01; E05'],
                        ['Estimativa',
                         'Uso explícito de estimativas',
                         'SIM — diversas cadeias usam estimações e extrapolações.',
                         'SIM — alguns fluxos são calculados indiretamente/residualmente.',
                         'SIM/PARCIAL — há regras e coeficientes técnicos específicos; não foi identificado protocolo geral de estimação.',
                         'A estimação é prática aceita, mas sua forma depende da cadeia e da informação disponível.',
                         'Aplicar estimação somente depois de esgotadas fonte alternativa e determinação pelas relações do balanço.',
                         'Alta',
                         'E03; E06; E08'],
                        ['Estimativa',
                         'Interpolação / extrapolação',
                         'SIM — lenha/carvão: interpolações e extrapolações; alguns setores industriais extrapolados pela produção física.',
                         'NÃO IDENTIFICADO explicitamente nas seções revisadas.',
                         'NÃO IDENTIFICADO explicitamente nas seções revisadas.',
                         'A interpolação/extrapolação fornece referência simples para lacunas temporais, mas seu desempenho deve ser '
                         'medido.',
                         'Avaliar persistência, interpolação linear e regressão linear local por backtesting.',
                         'Alta',
                         'E03'],
                        ['Estimativa',
                         'Proxies / correlações',
                         'SIM — consumo residencial de lenha correlacionado com GLP/GN; agropecuário/comercial usam energéticos comerciais '
                         'e valor agregado.',
                         'NÃO IDENTIFICADO como protocolo geral.',
                         'NÃO IDENTIFICADO como protocolo geral.',
                         'O uso de proxies existe em aplicações específicas, mas não integra o núcleo do backtesting temporal desta '
                         'dissertação.',
                         'Utilizar informação auxiliar somente quando houver relação identificável e compatibilidade com a variável '
                         'estimada.',
                         'Alta',
                         'E03'],
                        ['Estimativa',
                         'Coeficientes técnicos / rendimentos',
                         'SIM — índices médios de conversão, consumos específicos e rendimentos de geração.',
                         'SIM — regras físicas, fatores de conversão e hipóteses específicas por cadeia.',
                         'SIM — coeficientes de cana, hipótese hidráulica=geração elétrica e outras regras.',
                         'Coeficientes técnicos podem suprir relações físicas ou produtivas, mas sua transferência entre contextos exige '
                         'cautela.',
                         'Registrar fonte e aplicabilidade regional; distinguir coeficiente físico de geração de fator de equivalência '
                         'energética.',
                         'Alta',
                         'E03; E06; E08'],
                        ['Estimativa',
                         'Micro e minigeração distribuída',
                         'SIM — modelo explícito por fonte, município e setor; usa potência, fator de capacidade, dias de operação e '
                         'degradação.',
                         'PARCIAL — usa SIGA/ANEEL e painel de GD como fonte para solar; método de geração não detalhado como no BEN.',
                         'NÃO IDENTIFICADO no BEESP revisado como modelo explícito equivalente ao BEN.',
                         'O BEN oferece referência para estimação técnica da MMGD; qualquer transferência para Pernambuco requer teste de '
                         'consistência.',
                         'Usar o caso como aplicação crítica: estimar apenas quando os parâmetros forem compatíveis e descartar resultados '
                         'fisicamente incoerentes.',
                         'Alta',
                         'E04; E06'],
                        ['Estimativa',
                         'Cálculo residual de fluxos',
                         'SIM — em diversas cadeias, certos fluxos derivam de balanços e relações entre produção/consumo.',
                         'SIM — importação de derivados calculada a partir do consumo; exportação por diferença produção-consumo; '
                         'importação elétrica por balanço líquido.',
                         'PARCIAL — ajustes e identidades permitem residual; exemplos específicos não foram mapeados integralmente nesta '
                         'versão.',
                         'O cálculo residual decorre das relações internas do balanço e deve ser distinguido da estimação estatística.',
                         'Classificar como determinação quando o valor puder ser obtido de forma única pelas relações do balanço.',
                         'Alta',
                         'E03; E06; E09'],
                        ['Fechamento',
                         'Ajustes estatísticos',
                         'SIM — linha usada para compatibilizar oferta e consumo de fontes estatísticas distintas.',
                         "SIM — linha 'Ajustes' compatibiliza oferta e consumo e possui fórmula explícita.",
                         'SIM — define ajustes estatísticos e fórmula para zerar o balanço.',
                         'Os três utilizam ajustes para compatibilização e fechamento contábil.',
                         'Distinguir a linha de ajustes publicada do procedimento de reconciliação por mínimos quadrados ponderados.',
                         'Muito alta',
                         'E02; E06; E09'],
                        ['Fechamento',
                         'Equação de fechamento explícita',
                         'SIM — estrutura e operações básicas da matriz estão formalizadas.',
                         'SIM — Ajuste = Consumo Final + Transformação + Perdas – OIB.',
                         'SIM — fórmula de ajustes explicitada.',
                         'As relações de fechamento podem ser expressas como restrições lineares e analisadas quanto à independência.',
                         'Verificar posto e graus de liberdade das variáveis ausentes antes de qualquer estimação.',
                         'Muito alta',
                         'E02; E06; E09'],
                        ['Fechamento',
                         'Reconciliação por otimização restrita',
                         'NÃO IDENTIFICADO no Manual revisado.',
                         'NÃO IDENTIFICADO nos documentos revisados.',
                         'NÃO IDENTIFICADO nos documentos revisados.',
                         'A reconciliação por otimização não foi identificada como procedimento geral nos referenciais revisados.',
                         'Avaliar mínimos quadrados ponderados sob restrições; RAS e entropia cruzada permanecem alternativas conforme o '
                         'problema.',
                         'Muito alta',
                         'E12'],
                        ['Incerteza',
                         'Quantificação formal de incerteza',
                         'NÃO IDENTIFICADO no Manual revisado.',
                         'NÃO IDENTIFICADO no BEES revisado.',
                         'NÃO IDENTIFICADO no BEESP revisado.',
                         'As fontes revisadas não fornecem, de forma geral, incerteza específica para as estimativas utilizadas.',
                         'Adotar o RMSE do backtesting como medida empírica de incerteza das estimativas e base dos pesos da '
                         'reconciliação.',
                         'Muito alta',
                         'E12'],
                        ['Validação',
                         'Métricas de erro de estimação',
                         'NÃO IDENTIFICADO como protocolo geral de backtesting.',
                         'NÃO IDENTIFICADO.',
                         'NÃO IDENTIFICADO.',
                         'Os balanços verificam consistência, mas não apresentam protocolo geral de desempenho fora da amostra para '
                         'métodos de estimação.',
                         'Aplicar backtesting com MAE, RMSE, EM e WAPE; usar o RMSE como medida empírica de incerteza.',
                         'Muito alta',
                         'E12'],
                        ['Rastreabilidade',
                         'Mapeamento das fontes de dados',
                         'ALTO — fontes detalhadas por cadeia energética.',
                         'ALTO — relatório lista fontes por cadeia; norma descreve coleta institucional.',
                         'ALTO — lista extensa de fontes diretas e indiretas por cadeia.',
                         'A documentação das fontes permite distinguir origem, cobertura e tratamento das informações.',
                         'Registrar fonte, período, unidade, abrangência, método, parâmetros e transformações aplicadas.',
                         'Alta',
                         'E03; E05; E06; E08'],
                        ['Reprodutibilidade',
                         'Documentação de fórmulas e hipóteses',
                         'ALTA em vários casos — inclui equações e parâmetros, especialmente MMGD.',
                         'MÉDIA — equações do balanço e regras específicas; nem todo tratamento possui algoritmo formal.',
                         'MÉDIA — fórmulas de balanço e coeficientes técnicos; tratamento geral menos algorítmico.',
                         'A reprodutibilidade é desigual entre cadeias e fontes.',
                         'Transformar regras documentais em procedimentos computacionais versionados e rastreáveis.',
                         'Alta',
                         'E04; E06; E08; E09'],
                        ['Revisão',
                         'Revisão estatística / revisão de séries',
                         'SIM — etapa formal de estudos setoriais e revisão estatística.',
                         'PARCIAL — comparação histórica e correção de inconsistências; não foi localizada política ampla de revisão de '
                         'séries.',
                         'PARCIAL — há revisão editorial e atualização das séries, com detalhamento distinto do BEN.',
                         'O BEN apresenta a política de revisão mais explicitamente documentada entre os referenciais analisados.',
                         'Registrar revisões e preservar a versão das séries utilizada nos experimentos.',
                         'Média',
                         'E01; E05; E08'],
                        ['Dados',
                         'Séries/matrizes em formato estruturado',
                         'SIM — EPE disponibiliza séries históricas e matrizes em Excel desde 1970.',
                         'SIM — ARSP disponibiliza balanços consolidados 2008–2025 e matriz anual em XLSX.',
                         'PARCIAL — a publicação principal é disponibilizada em PDF; as séries consolidadas utilizadas na validação exigem '
                         'organização própria.',
                         'BEN e BEES oferecem bases estruturadas; BEESP fornece uma segunda base estadual consolidada para validação.',
                         'Usar BEES no desenvolvimento/avaliação preliminar e BEESP na validação, mantendo o BEN como referência '
                         'metodológica.',
                         'Alta',
                         'E10; E11'],
                        ['Território',
                         'Desagregação municipal',
                         'PARCIAL — o BEN inclui dados estaduais e aplicações específicas por município, mas não um balanço municipal '
                         'completo.',
                         'PARCIAL — o BEES apresenta informações municipais específicas, sem constituir balanço municipal completo.',
                         'SIM em publicação complementar — há anuário energético por município.',
                         'A disponibilidade municipal é complementar; a desagregação municipal não integra o escopo principal desta '
                         'dissertação.',
                         'Manter a informação municipal apenas como referência complementar nesta versão do trabalho.',
                         'Média',
                         'E04; E13; E14'],
                        ['Validação',
                         'Potencial como base de backtesting',
                         'ALTO como referência metodológica e base nacional; não foi adotado como base estadual de validação.',
                         'MUITO ALTO — séries estaduais consolidadas utilizadas no desenvolvimento e na avaliação preliminar.',
                         'ALTO — segunda base estadual consolidada utilizada na validação dos métodos de estimação.',
                         'BEES e BEESP permitem avaliar os mesmos métodos em duas bases estaduais consolidadas e distintas.',
                         'Realizar supressões controladas de valores conhecidos e comparar persistência, interpolação linear e regressão '
                         'linear local.',
                         'Muito alta',
                         'E10; E11; E07']],
 'LACUNAS_METODOS': [['MATRIZ DE TRANSIÇÃO — SITUAÇÕES DE DADOS × TRATAMENTO CONSOLIDADO NA DISSERTAÇÃO',
                      None,
                      None,
                      None,
                      None,
                      None,
                      None,
                      None],
                     [None, None, None, None, None, None, None, None],
                     ['Situação',
                      'Exemplo / evidência oficial',
                      'Tratamento inicial',
                      'Método quando necessário',
                      'Relação / restrição',
                      'Métricas / verificação',
                      'Aplicação em PE',
                      'Evidência'],
                     ['Lacuna temporal',
                      'Série anual com observação interna ausente.',
                      'Verificar fonte alternativa e possibilidade de determinação.',
                      'Persistência, interpolação linear ou regressão linear local.',
                      'Preservar coerência com a série e com as relações do balanço.',
                      'MAE, RMSE, EM e WAPE por backtesting.',
                      'Séries históricas estaduais e aplicação ao balanço de eletricidade.',
                      'E03'],
                     ['Agregação setorial incompatível',
                      'Informação disponível em nível setorial distinto do requerido.',
                      'Compatibilizar classificação e agregação; evitar rateio automático.',
                      'Coeficiente técnico ou informação auxiliar apenas se houver relação identificável.',
                      'Soma dos componentes deve permanecer compatível com o total conhecido.',
                      'Verificação de cobertura, conceito e fechamento.',
                      'Casos setoriais quando surgirem na elaboração do BEPE.',
                      'E03'],
                     ['Agregação territorial incompatível',
                      'Informação disponível em nível territorial distinto do requerido.',
                      'Manter no nível disponível ou buscar fonte compatível.',
                      'Desagregação não integra o núcleo metodológico desta dissertação.',
                      'Totais agregados conhecidos devem ser preservados.',
                      'Verificação de compatibilidade territorial.',
                      'Referência complementar; sem experimento municipal nesta versão.',
                      'E04; E14'],
                     ['Dado ausente com relação física/produtiva',
                      'Variável não observada, mas relacionada a outra grandeza disponível.',
                      'Verificar se a relação permite determinação direta.',
                      'Coeficiente técnico com fonte identificável, quando necessário.',
                      'Aplicar relação física/produtiva documentada.',
                      'Teste de consistência e análise da representatividade do coeficiente.',
                      'Bagaço de cana; teste de MMGD.',
                      'E03; E04'],
                     ['Dado pouco observado / fonte alternativa',
                      'Informação não diretamente disponível na fonte principal.',
                      'Buscar fonte alternativa compatível antes de estimar.',
                      'Estimar somente se persistir a ausência após as verificações.',
                      'Compatibilidade conceitual, temporal, territorial e energética.',
                      'Rastreabilidade da fonte e da transformação.',
                      'Eletricidade, diesel e etanol em Pernambuco.',
                      'E03'],
                     ['Variável determinável',
                      'Fluxo ausente calculável pelas relações internas do balanço.',
                      'Determinar diretamente; não estimar.',
                      'Nenhum método estatístico quando a solução for única.',
                      'Verificar posto da matriz associada às variáveis ausentes.',
                      'Posto, consistência e graus de liberdade.',
                      'Relações internas dos balanços e aplicação ao caso elétrico.',
                      'E06; E09'],
                     ['Fontes divergentes',
                      'Valores distintos para a mesma variável/período.',
                      'Verificar origem, cobertura, conceito, unidade e período.',
                      'Reconciliação somente quando houver inconsistência residual e dados adequados.',
                      'Restrições físicas e contábeis do balanço.',
                      'Resíduo e deslocamentos ponderados; incerteza das informações.',
                      'Integração de bases EPE, ANP, Neoenergia e outras.',
                      'E02; E06; E09'],
                     ['MMGD',
                      'Estimativa técnica baseada em potência e fator de capacidade.',
                      'Testar compatibilidade dos parâmetros com os dados observados.',
                      'Usar estimativa apenas se fisicamente consistente.',
                      'Geração estimada não pode ser inferior à energia injetada somada ao autoconsumo.',
                      'Teste físico de consistência; FC mínimo compatível.',
                      'Balanço de eletricidade de Pernambuco; estimativa por FC médio nacional foi descartada.',
                      'E04'],
                     ['Coeficiente técnico',
                      'Relação física usada para estimar quantidade não observada.',
                      'Selecionar coeficiente com fonte e contexto identificáveis.',
                      'Aplicar com explicitação das hipóteses e limitações.',
                      'Distinguir coeficiente físico de fator de equivalência energética.',
                      'Sensibilidade e coerência física.',
                      'Bagaço de cana em Pernambuco.',
                      'E03; E08'],
                     ['Série atípica',
                      'Valor publicado com comportamento muito distinto dos anos vizinhos.',
                      'Preservar o valor da fonte, salvo evidência documental de erro.',
                      'Não substituir automaticamente por valor suavizado.',
                      'Manter rastreabilidade da observação original.',
                      'Impacto sobre MAE/RMSE/EM/WAPE e incerteza empírica.',
                      'Séries do BEES com valores atípicos mantidos no backtesting.',
                      'E01; E05'],
                     ['Inconsistência contábil',
                      'Valores disponíveis não satisfazem as relações do balanço.',
                      'Verificar erro de origem e possibilidade de correção na fonte.',
                      'Aplicar mínimos quadrados ponderados quando a reconciliação for necessária e aplicável.',
                      'Restrições físicas e contábeis do sistema.',
                      'RMSE/MAE em avaliação por simulação e fechamento das restrições.',
                      'Avaliação preliminar com dados do BEES.',
                      'E02; E06; E09'],
                     ['Fechamento global',
                      'Conjunto de informações após obtenção, determinação e estimação.',
                      'Verificar as restrições do balanço.',
                      'Reconciliação por mínimos quadrados ponderados quando houver redundância/inconsistência residual.',
                      'Matriz de restrições; pesos inversamente proporcionais às variâncias.',
                      'RMSE e MAE; pesos empíricos derivados do backtesting.',
                      'Núcleo metodológico; não aplicável quando persistem graus de liberdade não determinados.',
                      'E12']],
 'EVIDENCIAS': [['CATÁLOGO DE EVIDÊNCIAS — FONTE, PÁGINA/SEÇÃO E URL', None, None, None, None, None, None],
                [None, None, None, None, None, None, None],
                ['ID', 'Sistema', 'Tema', 'Evidência resumida', 'Página / seção', 'Documento', 'URL'],
                ['E01',
                 'BEN/EPE',
                 'Produção do BEN e controle de qualidade',
                 'O BEN organiza a produção em coleta, contabilização, publicação e estudos setoriais/revisão estatística; na '
                 'contabilização verifica série histórica, consumo específico, eficiência de processos, ordem de grandeza e balanços de '
                 'massa/energia.',
                 'Manual, cap. 1, p. 6–7',
                 'Balanço Energético Nacional — Manual Metodológico, 2ª ed. (2022)',
                 'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf'],
                ['E02',
                 'BEN/EPE',
                 'Ajustes estatísticos e fechamento',
                 'Ajustes estatísticos são usados para compatibilizar dados de oferta e consumo oriundos de fontes estatísticas '
                 'diferentes; podem ser positivos ou negativos.',
                 'Manual, seção 2.7, p. 13–15',
                 'Balanço Energético Nacional — Manual Metodológico, 2ª ed. (2022)',
                 'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf'],
                ['E03',
                 'BEN/EPE',
                 'Estimativas: lenha, carvão, extrapolação e rendimentos',
                 'Para lenha/carvão o BEN usa fontes secundárias, correlação com GLP/GN, interpolação/extrapolação, valor agregado, '
                 'produção física, consumos específicos médios e índices médios de conversão; outras fontes também usam extrapolação e '
                 'rendimentos fixados.',
                 'Manual, seções 3.7 e 3.8, p. 44–47',
                 'Balanço Energético Nacional — Manual Metodológico, 2ª ed. (2022)',
                 'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf'],
                ['E04',
                 'BEN/EPE',
                 'MMGD',
                 'A estimativa de micro e minigeração distribuída é formulada por fonte, município e setor, usando potência instalada, '
                 'fator de capacidade, dias em operação e degradação tecnológica.',
                 'Manual, nota metodológica, p. 66 et seq.',
                 'Balanço Energético Nacional — Manual Metodológico, 2ª ed. (2022)',
                 'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf'],
                ['E05',
                 'Espírito Santo',
                 'Procedimento institucional',
                 'A Norma ARSP 001/2018 descreve solicitação de dados, transferência para planilha histórica, comparação com anos '
                 'anteriores e BEN, retorno ao fornecedor para correção/justificativa e posterior consolidação.',
                 'Norma, itens 6.2–6.6, p. 3',
                 'Norma de Procedimento ARSP nº 001/2018',
                 'https://arsp.es.gov.br/Media/arsi/Acesso%20%C3%A0%20Informa%C3%A7%C3%A3o/Normas%20e%20Procedimentos/NP_001_2018.pdf'],
                ['E06',
                 'Espírito Santo',
                 'Metodologia, ajustes e tratamento',
                 'O BEES segue o BEN; explicita equações de oferta e fechamento. Ajuste = Consumo Final + Total Transformação + Perdas – '
                 'OIB. Usa fontes por cadeia e cálculos residuais para alguns fluxos, como importação/exportação de derivados e importação '
                 'elétrica.',
                 'BEES 2026, p. 76 e 80–90',
                 'Balanço Energético do Estado do Espírito Santo 2026 — ano base 2025',
                 'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf'],
                ['E07',
                 'São Paulo',
                 'Referencial e estrutura',
                 'O BEESP declara aderência às estruturas, premissas e critérios de cálculo do BEN e à metodologia OLADE; explicita quatro '
                 'partes: energia primária, transformação, energia secundária e consumo final total.',
                 'BEESP 2025, p. 24–25',
                 'Balanço Energético do Estado de São Paulo 2025 — ano base 2024',
                 'https://smastr16.blob.core.windows.net/home/2026/01/BEESP-2025AB2024-2a-Edicao.pdf'],
                ['E08',
                 'São Paulo',
                 'Fontes e peculiaridades de tratamento',
                 'O BEESP lista fontes diretas e indiretas por cadeia e documenta peculiaridades, como equivalência hidráulica à geração '
                 'elétrica e coeficientes técnicos dos produtos da cana.',
                 'BEESP 2025, p. 100–102',
                 'Balanço Energético do Estado de São Paulo 2025 — ano base 2024',
                 'https://smastr16.blob.core.windows.net/home/2026/01/BEESP-2025AB2024-2a-Edicao.pdf'],
                ['E09',
                 'São Paulo',
                 'Ajustes estatísticos',
                 'Define ajustes estatísticos como critério para compatibilizar produção, transformação e consumo e apresenta fórmula para '
                 'zerar o balanço energético.',
                 'BEESP 2025, p. 95',
                 'Balanço Energético do Estado de São Paulo 2025 — ano base 2024',
                 'https://smastr16.blob.core.windows.net/home/2026/01/BEESP-2025AB2024-2a-Edicao.pdf'],
                ['E10',
                 'BEN/EPE',
                 'Dados estruturados',
                 'A EPE disponibiliza séries históricas e matrizes em arquivos Excel, incluindo balanços consolidados e dados estaduais '
                 'utilizados como referência e apoio à análise.',
                 'Página de séries históricas e matrizes',
                 'BEN — Séries Históricas e Matrizes',
                 'https://www.epe.gov.br/pt/publicacoes-dados-abertos/publicacoes/BEN-Series-Historicas-Completas'],
                ['E11',
                 'Espírito Santo',
                 'Dados estruturados',
                 'A ARSP disponibiliza balanços consolidados do Espírito Santo em XLSX para 2008–2025, fornecendo séries estaduais '
                 'consolidadas utilizadas no desenvolvimento e na avaliação preliminar.',
                 'Página oficial do BEES',
                 'Balanço Energético do Estado do Espírito Santo — balanços consolidados',
                 'https://arsp.es.gov.br/balancoenergetico'],
                ['E12',
                 'Comparativo',
                 'Incerteza e reconciliação',
                 'Nas versões oficiais revisadas, não foram localizados protocolos gerais de quantificação de incerteza das estimativas '
                 'nem de reconciliação por otimização restrita. Essa lacuna documental fundamentou a avaliação empírica da incerteza e da '
                 'reconciliação desenvolvida na dissertação.',
                 'Revisão comparativa BEN/BEES/BEESP',
                 'Síntese analítica desta pesquisa',
                 None],
                ['E13',
                 'Espírito Santo',
                 'Desagregação municipal',
                 'O BEES publica evolução do consumo de energia elétrica para os principais municípios, mas não um balanço energético '
                 'municipal completo.',
                 'BEES 2026, cap. 8, p. 52',
                 'Balanço Energético do Estado do Espírito Santo 2026 — ano base 2025',
                 'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf'],
                ['E14',
                 'São Paulo',
                 'Desagregação municipal',
                 'A SEMIL publica anuário energético municipal com dados dos principais energéticos para os 645 municípios e painel com '
                 'séries de eletricidade, gás natural e derivados de petróleo.',
                 'Página oficial do Anuário',
                 'Anuário Energético por Município no Estado de São Paulo',
                 'https://semil.sp.gov.br/anuario-de-energeticos-por-municipios-do-estado-de-sao-paulo/'],
                ['E15',
                 'Literatura 2026',
                 'Estado da arte nacional',
                 'Dissertação da USP mapeou disponibilidade e qualidade metodológica dos balanços energéticos estaduais no Brasil, '
                 'contribuindo para contextualizar a disponibilidade desses instrumentos e delimitar o foco estatístico-computacional '
                 'deste trabalho.',
                 'Resumo / registro da dissertação',
                 'SILVA, William Carlos da. Balanços Energéticos Estaduais no Brasil: disponibilidade, qualidade metodológica e uso como '
                 'instrumento de governança para a transição energética. 2026.',
                 'https://teses.usp.br/teses/disponiveis/106/106134/tde-29092026-172144/pt-br.html']],
 'REFERENCIAS_ABNT': [['REFERÊNCIAS — FORMATO ABNT (UTILIZADAS NO PRODUTO 01 E NA DISSERTAÇÃO)', None, None, None, None],
                      [None, None, None, None, None],
                      ['Chave', 'Citação no texto', 'Referência ABNT', 'Uso principal', 'URL'],
                      ['EPE2022',
                       '(EPE, 2022)',
                       'EPE. EMPRESA DE PESQUISA ENERGÉTICA. Balanço Energético Nacional: manual metodológico. 2. ed. Rio de Janeiro: EPE, '
                       'jun. 2022. (NT-EPE-DEA-SEE 005/2021). Disponível em: '
                       '<https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf>. '
                       'Acesso em: 19 nov. 2026.',
                       'Referência metodológica e contábil central; estrutura, coleta, tratamento, ajustes e exemplos de estimação.',
                       'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-578/BEN%20_%20Manual%202022.pdf'],
                      ['EPE_SERIES',
                       '(EPE, 2026a)',
                       'EPE. EMPRESA DE PESQUISA ENERGÉTICA. BEN – Séries Históricas e Matrizes: Anexo IX – Balanços Consolidados (em tep) '
                       '1970 a 2025. Rio de Janeiro: EPE, 2026. Disponível em: '
                       '<https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-145/topico-515/Anexo%20IX%20-%20Balan%C3%A7os%20Consolidados%20%28tep%29%20-%201970%20a%202025.xlsx>. '
                       'Acesso em: 21 nov. 2026.',
                       'Base numérica nacional e referência para séries históricas consolidadas.',
                       'https://www.epe.gov.br/sites-pt/publicacoes-dados-abertos/publicacoes/PublicacoesArquivos/publicacao-145/topico-515/Anexo%20IX%20-%20Balan%C3%A7os%20Consolidados%20%28tep%29%20-%201970%20a%202025.xlsx'],
                      ['ARSP2026',
                       '(ARSP, 2026a)',
                       'ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo '
                       '2026: ano base 2025. Vitória: ARSP, out. 2026. Disponível em: '
                       '<https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf>. '
                       'Acesso em: 19 nov. 2026.',
                       'Referencial estadual usado no desenvolvimento e na avaliação preliminar; metodologia, fontes e ajustes.',
                       'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf'],
                      ['ARSP2018',
                       '(ARSP, 2018)',
                       'ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Norma de Procedimento ARSP nº 001: elaborar o '
                       'Balanço Energético do Estado do Espírito Santo. Vitória: ARSP, 2018. Disponível em: '
                       '<https://arsp.es.gov.br/Media/arsi/Acesso%20%C3%A0%20Informa%C3%A7%C3%A3o/Normas%20e%20Procedimentos/NP_001_2018.pdf>. '
                       'Acesso em: 19 nov. 2026.',
                       'Governança, coleta, comparação histórica e tratamento institucional de inconsistências no BEES.',
                       'https://arsp.es.gov.br/Media/arsi/Acesso%20%C3%A0%20Informa%C3%A7%C3%A3o/Normas%20e%20Procedimentos/NP_001_2018.pdf'],
                      ['ARSP_BASES',
                       '(ARSP, 2026b)',
                       'ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo: '
                       'balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026. Disponível em: '
                       '<https://arsp.es.gov.br/balancoenergetico>. Acesso em: 19 nov. 2026.',
                       'Séries estaduais consolidadas utilizadas nos experimentos de desenvolvimento e avaliação preliminar.',
                       'https://arsp.es.gov.br/balancoenergetico'],
                      ['SP2025',
                       '(SÃO PAULO, 2025b)',
                       'SÃO PAULO (Estado). Secretaria de Meio Ambiente, Infraestrutura e Logística. Balanço Energético do Estado de São '
                       'Paulo 2025: ano base 2024. 2. ed. São Paulo: SEMIL, 2025. 160 p. Disponível em: '
                       '<https://smastr16.blob.core.windows.net/home/2026/01/BEESP-2025AB2024-2a-Edicao.pdf>. Acesso em: 19 nov. 2026.',
                       'Segunda base estadual usada na validação dos métodos de estimação.',
                       'https://smastr16.blob.core.windows.net/home/2026/01/BEESP-2025AB2024-2a-Edicao.pdf'],
                      ['SP_MUN2025',
                       '(SÃO PAULO, 2025a)',
                       'SÃO PAULO (Estado). Secretaria de Meio Ambiente, Infraestrutura e Logística. Anuário Energético por Município no '
                       'Estado de São Paulo 2025: ano base 2024. São Paulo: SEMIL, 2025. Disponível em: '
                       '<https://semil.sp.gov.br/anuario-de-energeticos-por-municipios-do-estado-de-sao-paulo/>. Acesso em: 20 nov. 2026.',
                       'Referência complementar sobre disponibilidade de informações municipais; fora do núcleo de validação.',
                       'https://semil.sp.gov.br/anuario-de-energeticos-por-municipios-do-estado-de-sao-paulo/'],
                      ['SILVA2026',
                       '(SILVA, 2026)',
                       'SILVA, William Carlos da. Balanços Energéticos Estaduais no Brasil: disponibilidade, qualidade metodológica e uso '
                       'como instrumento de governança para a transição energética. 2026. Dissertação (Mestrado em Ciências) – Programa de '
                       'Pós-Graduação em Energia, Instituto de Energia e Ambiente, Universidade de São Paulo, São Paulo, 2026. Versão '
                       'corrigida. Disponível em: <https://teses.usp.br/teses/disponiveis/106/106134/tde-29092026-172144/pt-br.html>. '
                       'Acesso em: 19 nov. 2026.',
                       'Contextualização da disponibilidade e qualidade metodológica dos balanços energéticos estaduais no Brasil.',
                       'https://teses.usp.br/teses/disponiveis/106/106134/tde-29092026-172144/pt-br.html']]}


def _set_widths(sheet, widths: dict[str, float], last_row: int) -> None:
    """Define larguras de colunas."""
    for col, width in widths.items():
        sheet.get_range(f"{col}1:{col}{last_row}").format.column_width = width


def _base_body(sheet, cell_range: str, font_size: float = 9.5) -> None:
    """Aplica tipografia e quebra de texto ao corpo da planilha."""
    sheet.get_range(cell_range).format = {
        "font": {"name": "Arial", "size": font_size, "color": TEXT},
        "wrap_text": True,
        "vertical_alignment": "top",
    }


def _style_title(sheet, cell_range: str, font_size: float = 10) -> None:
    """Formata o título principal de cada aba."""
    sheet.get_range(cell_range).format = {
        "fill": DARK,
        "font": {"name": "Arial", "size": font_size, "bold": True, "color": WHITE},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }


def _style_header(sheet, cell_range: str, font_size: float = 9.5) -> None:
    """Formata cabeçalhos tabulares."""
    sheet.get_range(cell_range).format = {
        "fill": MID,
        "font": {"name": "Arial", "size": font_size, "bold": True, "color": WHITE},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }


def criar_produto_01() -> Workbook:
    """Cria integralmente o Produto 01 em memória."""
    wb = Workbook.create()

    # -----------------------------------------------------------------------
    # Aba LEIA-ME
    # -----------------------------------------------------------------------
    sh = wb.worksheets.add("LEIA-ME")
    sh.get_range("A1:B22").values = DATA["LEIA-ME"]
    sh.merge_cells("A1:B1")
    sh.merge_cells("A9:B9")
    sh.merge_cells("A18:B18")

    _base_body(sh, "A1:B22", 10)
    _style_title(sh, "A1:B1", 10)

    sh.get_range("A9:B9").format = {
        "fill": MID,
        "font": {"name": "Arial", "size": 10, "bold": True, "color": WHITE},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }
    sh.get_range("A18:B18").format = {
        "fill": GOLD,
        "font": {"name": "Arial", "size": 10, "bold": True, "color": TEXT},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }

    for rg in ("A3:A7", "A20:A22"):
        sh.get_range(rg).format = {
            "fill": LIGHT,
            "font": {"name": "Arial", "size": 10, "bold": True, "color": DARK},
            "vertical_alignment": "center",
            "wrap_text": True,
        }

    sh.get_range("A11:A16").format = {
        "fill": LIGHT,
        "font": {"name": "Arial", "size": 10, "bold": True, "color": DARK},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
    }

    _set_widths(sh, {"A": 22, "B": 105}, 22)
    sh.get_range("A1:B22").format.autofit_rows()
    sh.freeze_panes.freeze_rows(1)

    # -----------------------------------------------------------------------
    # Aba MATRIZ_COMPARATIVA
    # -----------------------------------------------------------------------
    sh = wb.worksheets.add("MATRIZ_COMPARATIVA")
    sh.get_range("A1:I29").values = DATA["MATRIZ_COMPARATIVA"]
    sh.merge_cells("A1:I1")

    _base_body(sh, "A1:I29", 9.5)
    _style_title(sh, "A1:I1", 10)
    _style_header(sh, "A3:I3", 9.5)

    _set_widths(
        sh,
        {
            "A": 16, "B": 30, "C": 40, "D": 40, "E": 40,
            "F": 44, "G": 48, "H": 13, "I": 16,
        },
        29,
    )

    for row in range(4, 30):
        prioridade = DATA["MATRIZ_COMPARATIVA"][row - 1][7]
        cell = sh.get_range(f"H{row}")
        if prioridade == "Média":
            cell.format.fill = PRIO_MED
        elif prioridade == "Alta":
            cell.format.fill = PRIO_HIGH
        elif prioridade == "Muito alta":
            cell.format.fill = PRIO_VHIGH
            cell.format.font = {
                "name": "Arial", "size": 9.5, "color": PRIO_VHIGH_FONT, "bold": True
            }

    sh.get_range("A3:I29").format.autofit_rows()
    sh.freeze_panes.freeze_rows(3)
    sh.freeze_panes.freeze_columns(2)

    # -----------------------------------------------------------------------
    # Aba LACUNAS_METODOS
    # -----------------------------------------------------------------------
    # Aba de transição mantida porque fazia parte do Produto 01 original.
    # Nesta versão, ela registra apenas tratamentos compatíveis com a metodologia
    # consolidada na dissertação e remete o detalhamento ao Produto 02.
    sh = wb.worksheets.add("LACUNAS_METODOS")
    sh.get_range("A1:H15").values = DATA["LACUNAS_METODOS"]
    sh.merge_cells("A1:H1")

    _base_body(sh, "A1:H15", 9.5)
    _style_title(sh, "A1:H1", 10)
    _style_header(sh, "A3:H3", 9.5)

    _set_widths(
        sh,
        {
            "A": 26, "B": 44, "C": 42, "D": 44,
            "E": 40, "F": 36, "G": 48, "H": 16,
        },
        15,
    )
    sh.get_range("A3:H15").format.autofit_rows()
    sh.freeze_panes.freeze_rows(3)

    # -----------------------------------------------------------------------
    # Aba EVIDENCIAS
    # -----------------------------------------------------------------------
    sh = wb.worksheets.add("EVIDENCIAS")
    sh.get_range("A1:G18").values = DATA["EVIDENCIAS"]
    sh.merge_cells("A1:G1")

    _base_body(sh, "A1:G18", 9.5)
    _style_title(sh, "A1:G1", 10)
    _style_header(sh, "A3:G3", 9.5)

    _set_widths(
        sh,
        {"A": 8, "B": 18, "C": 30, "D": 76, "E": 25, "F": 50, "G": 66},
        18,
    )
    sh.get_range("A3:G18").format.autofit_rows()
    sh.freeze_panes.freeze_rows(3)

    # -----------------------------------------------------------------------
    # Aba REFERENCIAS_ABNT
    # -----------------------------------------------------------------------
    sh = wb.worksheets.add("REFERENCIAS_ABNT")
    sh.get_range("A1:E11").values = DATA["REFERENCIAS_ABNT"]
    sh.merge_cells("A1:E1")

    _base_body(sh, "A1:E11", 9.5)
    _style_title(sh, "A1:E1", 10)
    _style_header(sh, "A3:E3", 9.5)

    _set_widths(
        sh,
        {"A": 16, "B": 20, "C": 100, "D": 52, "E": 68},
        11,
    )
    sh.get_range("A3:E11").format.autofit_rows()
    sh.freeze_panes.freeze_rows(3)

    return wb


def validar_arquivo(path: Path) -> None:
    """Reabre o XLSX e verifica estrutura, termos obsoletos e erros de planilha."""
    expected = {
        "LEIA-ME": (22, 2, "A1:B22"),
        "MATRIZ_COMPARATIVA": (29, 9, "A1:I29"),
        "LACUNAS_METODOS": (15, 8, "A1:H15"),
        "EVIDENCIAS": (18, 7, "A1:G18"),
        "REFERENCIAS_ABNT": (11, 5, "A1:E11"),
    }

    wb = SpreadsheetFile.import_xlsx(Blob.load(str(path)))

    sheet_records = [
        json.loads(line)
        for line in wb.inspect({"kind": "sheet", "include": "id,name"}).ndjson.splitlines()
        if line.strip()
    ]
    names = [rec["name"] for rec in sheet_records]
    if names != list(expected):
        raise RuntimeError(f"Abas inesperadas: {names}")

    for name, (rows, cols, cell_range) in expected.items():
        rec = json.loads(
            wb.inspect(
                {
                    "kind": "table",
                    "range": f"{name}!{cell_range}",
                    "include": "values,formulas",
                    "table_max_rows": rows + 2,
                    "table_max_cols": cols + 2,
                }
            ).ndjson
        )
        if rec.get("rows") != rows or rec.get("cols") != cols:
            raise RuntimeError(
                f"Dimensão inesperada em {name}: "
                f"{rec.get('rows')}x{rec.get('cols')}; esperado {rows}x{cols}"
            )

    for termo in ("imputação", "imputar", "A·x=b", "Ax=b", "observabilidade", "v0.1"):
        hit = wb.inspect(
            {
                "kind": "match",
                "search_term": termo,
                "options": {"use_regex": False, "max_results": 20, "case_sensitive": False},
                "summary": f"busca por {termo}",
            }
        ).ndjson
        if "matched 0 entries" not in hit and "No records matched" not in hit:
            raise RuntimeError(f"Termo obsoleto encontrado: {termo}")

    # MAPE é procurado como palavra isolada para não confundir com "mapeamento".
    hit_mape = wb.inspect(
        {
            "kind": "match",
            "search_term": r"\\bMAPE\\b",
            "options": {"use_regex": True, "max_results": 20, "case_sensitive": False},
            "summary": "busca por MAPE",
        }
    ).ndjson
    if "matched 0 entries" not in hit_mape and "No records matched" not in hit_mape:
        raise RuntimeError("Métrica MAPE obsoleta encontrada.")

    errors = wb.inspect(
        {
            "kind": "match",
            "search_term": "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
            "options": {"use_regex": True, "max_results": 100},
            "summary": "varredura de erros de planilha",
        }
    ).ndjson
    if "matched 0 entries" not in errors and "No records matched" not in errors:
        raise RuntimeError(f"Possível erro de planilha detectado: {errors}")

    print("Validação concluída: estrutura correta, terminologia atualizada e nenhuma ocorrência de erro de planilha.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera o Produto 01 alinhado à Dissertacao_v16.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_01_Matriz_Comparativa_BEN_ES_SP.xlsx",
        help="Caminho do arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)

    wb = criar_produto_01()
    SpreadsheetFile.export_xlsx(wb).save(str(output))
    validar_arquivo(output)
    print(f"Arquivo gerado: {output.resolve()}")


if __name__ == "__main__":
    main()
