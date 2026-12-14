# -*- coding: utf-8 -*-
"""
Produto_06.py
==============

Gerador do arquivo:
    Produto_06_Pesos_Empiricos_Backtesting_BEES.xlsx

Produto computacional associado à dissertação:
    "Metodologia estatístico-computacional para estimação e reconciliação
    de dados em balanços energéticos estaduais: validação em balanços
    consolidados e aplicação a Pernambuco"

Finalidade
----------
1. Reproduzir o backtesting histórico realizado com séries do Balanço Energético
   do Estado do Espírito Santo (BEES).
2. Selecionar, para cada série e tipo de lacuna, o método com menor RMSE.
3. Adotar o RMSE do método vencedor como medida empírica de incerteza da
   estimativa (não como incerteza de medição da fonte original).
4. Converter essa incerteza em peso para reconciliação: w_i = 1 / sigma_i^2.
5. Produzir fallback por família quando não houver histórico da célula exata.

Notas metodológicas
-------------------
- Lacuna interna: persistência, interpolação linear e regressão linear local.
- Ponta da série: persistência, tendência linear com quatro anos anteriores
  e média móvel de três anos. Este cenário complementa a análise de lacunas
  terminais e não substitui a validação de lacunas internas apresentada na dissertação.
- Métricas principais: MAE, RMSE, EM e WAPE.
- MAE, RMSE, EM e WAPE são as métricas alinhadas à dissertação.
- sMAPE e sigma robusto = 1,4826 x MAD são mantidos apenas como diagnósticos
  exploratórios e não integram o critério principal adotado na dissertação.
- O RMSE do método selecionado é adotado como medida empírica de incerteza.
- Na ausência de histórico específico da variável-alvo, o Produto 06 fornece
  aproximações por séries/famílias relacionadas, utilizadas com limitação explícita.
- Os erros históricos produzidos pelo backtesting também subsidiam o experimento
  de Monte Carlo do Produto 07 / Apêndice B.
- Os dados históricos estão incorporados neste script para assegurar
  reprodutibilidade e rastreabilidade.

Uso
---
    python Produto_06.py
ou
    python Produto_06.py --output caminho/arquivo.xlsx
"""

from __future__ import annotations

import argparse
import math
import statistics
from collections import defaultdict
from pathlib import Path

from artifact_tool import Workbook, SpreadsheetFile

BASE_DIR = Path(__file__).resolve().parent


# ---------------------------------------------------------------------------
# Dados de entrada transcritos das fontes oficiais e registrados no Produto 06
# ---------------------------------------------------------------------------

SERIES_HISTORICAS = [['Consumo final', 'Eletricidade', 2011, 1156.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2012, 1179.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2013, 1205.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2014, 1267.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2015, 1291.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2016, 1184.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2017, 1189.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2018, 1216.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2019, 1196.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2020, 1166.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2021, 1249.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2022, 1270.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2023, 1356.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2024, 1391.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Eletricidade', 2025, 1468.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2011, 936.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2012, 982.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2013, 987.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2014, 1046.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2015, 928.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2016, 836.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2017, 839.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2018, 958.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2019, 957.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2020, 951.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2021, 1068.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2022, 1115.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2023, 1136.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2024, 1156.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Óleo diesel', 2025, 1155.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2011, 1418.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2012, 1390.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2013, 1221.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2014, 1429.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2015, 1370.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2016, 1197.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2017, 1240.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2018, 1248, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2019, 1115.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2020, 1018.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2021, 1141.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2022, 956, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2023, 1049, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2024, 1002.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gás natural', 2025, 1151.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2011, 445.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2012, 511.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2013, 540.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2014, 581.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2015, 555.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2016, 573.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2017, 568, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2018, 551, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2019, 564.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2020, 547.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2021, 301.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2022, 608.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2023, 607.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2024, 599.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Gasolina', 2025, 627.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2011, 124, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2012, 133.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2013, 137.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2014, 146.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2015, 164.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2016, 157.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2017, 153.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2018, 158.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2019, 166, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2020, 151.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2021, 83.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2022, 167.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2023, 178.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2024, 225.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Álcool etílico total', 2025, 232.9, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2011, 151.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2012, 152.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2013, 155.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2014, 158.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2015, 157.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2016, 156.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2017, 178.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2018, 165.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2019, 160.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2020, 168, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2021, 167.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2022, 168.6, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2023, 163.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2024, 170.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'GLP', 2025, 176.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2011, 7154.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2012, 7009.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2013, 7102.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2014, 7417.4, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2015, 7594.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2016, 7062.7, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2017, 7356.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2018, 7483.5, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2019, 7141.1, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2020, 6471.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2021, 7047.8, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2022, 6949.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2023, 7569.3, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2024, 7952, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Consumo final', 'Total', 2025, 8291.2, 'BEES 2026, Tabela 6.1.1, p. 20', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2016, 9732, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2017, 9998, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2018, 10042, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2019, 9183, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2020, 8397, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2021, 9483, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2022, 9280, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2023, 9837, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2024, 10010, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Oferta interna bruta', 'Total', 2025, 10275, 'BEES 2026, Gráfico 4.1.1, p. 14', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2012, -3012, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2013, -3602, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2014, -3687, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2015, -3513, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2016, -3270, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2017, -3449, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2018, -2816, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2019, -1984, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2020, -1622, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2021, -1302, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2022, -781, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2023, -1016, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2024, -829, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural úmido', 2025, -1289, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2012, 2599, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2013, 3064, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2014, 3109, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2015, 2790, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2016, 2551, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2017, 2647, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2018, 2166, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2019, 1584, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2020, 1320, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2021, 980, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2022, 647, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2023, 795, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2024, 686, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - gás natural seco', 2025, 1025, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2012, 120, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2013, 338, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2014, 428, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2015, 387, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2016, 431, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2017, 440, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2018, 398, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2019, 357, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2020, 255, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2021, 188, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2022, 102, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2023, 151, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2024, 119, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'UPGN - GLP', 2025, 204, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2012, -192, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2013, -51, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2014, 71, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2015, -159, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2016, -116, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2017, -179, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2018, -98, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2019, 71, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2020, 43, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2021, -58, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2022, 14, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2023, -15, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2024, 24, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'UPGN - perdas', 2025, 13, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2012, -267, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2013, -593, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2014, -682, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2015, -671, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2016, -516, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2017, -557, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2018, -436, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2019, -304, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2020, -453, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2021, -591, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2022, -438, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2023, -228, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2024, -100, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - consumo combustíveis', 2025, -179, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2012, -83, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2013, -328, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2014, -317, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2015, -331, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2016, -312, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2017, -318, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2018, -307, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2019, -262, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2020, -369, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2021, -330, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2022, -177, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2023, -162, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2024, -36, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - gás natural', 2025, -78, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2012, 253, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2013, 331, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2014, 392, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2015, 298, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2016, 241, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2017, 275, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2018, 305, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2019, 234, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2020, 363, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2021, 426, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2022, 296, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2023, 279, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2024, 238, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - geração eletricidade', 2025, 251, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2012, 178, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2013, 175, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2014, 146, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2015, 73, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2016, 78, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2017, 89, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2018, 162, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2019, 111, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2020, 190, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2021, 180, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2022, 208, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2023, 181, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2024, 178, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - hidráulica', 2025, 157, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2012, 75, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2013, 156, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2014, 246, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2015, 225, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2016, 163, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2017, 186, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2018, 143, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2019, 123, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2020, 172, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2021, 246, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2022, 88, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2023, 98, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2024, 61, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Centrais SP - térmica', 2025, 94, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2012, -1504, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2013, -1450, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2014, -1521, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2015, -1568, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2016, -1549, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2017, -1560, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2018, -1523, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2019, -1200, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2020, -1136, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2021, -1332, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2022, -1331, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2023, -1407, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2024, -1399, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - consumo combustíveis', 2025, -1400, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2012, -1169, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2013, -1182, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2014, -1174, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2015, -1182, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2016, -1148, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2017, -1149, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2018, -1117, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2019, -818, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2020, -828, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2021, -960, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2022, -952, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2023, -1049, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2024, -1025, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'APE - renováveis', 2025, -1012, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2012, -89, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2013, -102, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2014, -85, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2015, -86, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2016, -27, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2017, -41, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2018, -65, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2019, -57, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2020, -47, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2021, -52, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2022, -56, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2023, -48, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2024, -36, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - produtos cana', 2025, -46, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2012, 56, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2013, 56, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2014, 59, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2015, 44, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2016, 26, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2017, 41, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2018, 60, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2019, 56, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2020, 38, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2021, 43, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2022, 47, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2023, 57, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2024, 33, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool anidro', 2025, 40, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2012, 35, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2013, 39, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2014, 26, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2015, 35, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2016, 6, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2017, 7, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2018, 13, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2019, 7, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2020, 21, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2021, 16, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2022, 12, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2023, 4, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2024, 19, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Destilarias - álcool hidratado', 2025, 14, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2012, 1, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2013, -6, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2014, 0, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2015, -7, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2016, 5, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2017, 7, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2018, 8, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2019, 6, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2020, 11, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2021, 6, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2022, 2, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2023, 14, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2024, 17, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Destilarias - perdas', 2025, 7, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2012, -23, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2013, -42, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2014, -52, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2015, -37, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2016, -34, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2017, -29, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2018, -32, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2019, -18, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2020, -18, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2021, -20, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2022, -16, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2023, -15, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2024, -14, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - lenha', 2025, -14, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2012, 21, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2013, 29, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2014, 26, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2015, 19, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2016, 21, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2017, 20, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2018, 15, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2019, 16, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2020, 0, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2021, 0, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2022, 14, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2023, 11, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2024, 10, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Transformação', 'Carvoarias - carvão vegetal', 2025, 10, 'BEES 2026, Tabelas 5.2–5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2012, -2, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2013, -13, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2014, -26, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2015, -17, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2016, -13, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2017, -9, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2018, -17, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2019, -1, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2020, -17, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2021, -20, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2022, -2, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2023, -4, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2024, -3, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026'],
 ['Perdas', 'Carvoarias - perdas', 2025, -3, 'BEES 2026, Tabelas 5.2, 5.6 e 5.7, p. 17–19', 'Publicado no BEES 2026']]

FONTES_EVIDENCIAS = [['F01',
  'Consumo final por fonte',
  '2011–2025',
  'Tabela 6.1.1, p. 20',
  'Backtesting de consumo final por energético',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Dados das empresas para o BEES, adaptação ARSP.'],
 ['F02',
  'Oferta Interna Bruta total',
  '2016–2025',
  'Gráfico 4.1.1, p. 14',
  'Peso empírico para OIB total',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Valores anuais publicados no gráfico.'],
 ['F03',
  'UPGN: entradas, saídas e perdas',
  '2012–2025',
  'Tabela 5.2, p. 17',
  'Transformação e perdas',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Fonte indicada no relatório: ANP.'],
 ['F04',
  'Centrais elétricas SP+PIE',
  '2012–2025',
  'Tabela 5.3, p. 18',
  'Transformação e geração elétrica',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Dados das empresas para o BEES, adaptação ARSP.'],
 ['F05',
  'Centrais elétricas autoprodutoras',
  '2012–2025',
  'Tabela 5.4, p. 18',
  'Transformação/autoprodução',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Dados das empresas para o BEES.'],
 ['F06',
  'Destilarias',
  '2012–2025',
  'Tabela 5.6, p. 19',
  'Transformação e perdas',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'Dados das empresas para o BEES.'],
 ['F07',
  'Carvoarias',
  '2012–2025',
  'Tabela 5.7, p. 19',
  'Transformação e perdas',
  'https://arsp.es.gov.br/Media/arsi/Energia/Boletins/Balan%C3%A7o%20Energ%C3%A9tico/2026/BEES%202026%20-%20Base%202025.pdf',
  'IBGE/PEVS, adaptação ARSP; relatório informa uso de 2023 em 2024 por ausência de dados.'],
 ['F08',
  'Balanços Consolidados ES (mil tep)',
  '2008–2025',
  'Página oficial ARSP',
  'Fonte complementar para conferência das matrizes históricas e replicações futuras',
  'https://arsp.es.gov.br/balancoenergetico',
  'Arquivo XLSX oficial consolidado 2008–2025; as séries usadas neste Produto 06 ficam registradas na aba SERIES_HISTORICAS.']]

ARSP_PDF = (
    "https://arsp.es.gov.br/Media/arsi/Energia/Boletins/"
    "Balan%C3%A7o%20Energ%C3%A9tico/2026/"
    "BEES%202026%20-%20Base%202025.pdf"
)
ARSP_BALANCO = "https://arsp.es.gov.br/balancoenergetico"


# ---------------------------------------------------------------------------
# Funções estatísticas
# ---------------------------------------------------------------------------

def regressao_linear_predicao(anos, valores, ano_alvo):
    """Ajusta y = a + b*t por mínimos quadrados e retorna a previsão no ano-alvo."""
    n = len(anos)
    xbar = sum(anos) / n
    ybar = sum(valores) / n
    sxx = sum((x - xbar) ** 2 for x in anos)
    if sxx == 0:
        return ybar
    b = sum((x - xbar) * (y - ybar) for x, y in zip(anos, valores)) / sxx
    a = ybar - b * xbar
    return a + b * ano_alvo


def sape(real, estimado):
    """Erro percentual absoluto simétrico de uma observação (diagnóstico exploratório)."""
    den = abs(real) + abs(estimado)
    return 0.0 if den == 0 else 200.0 * abs(real - estimado) / den


def mad_robusto(residuos):
    """1,4826 x mediana(|e - mediana(e)|)."""
    med = statistics.median(residuos)
    return 1.4826 * statistics.median(abs(e - med) for e in residuos)


def agrupar_series():
    grupos = defaultdict(list)
    for familia, serie, ano, valor, fonte, status in SERIES_HISTORICAS:
        grupos[(familia, serie)].append((int(ano), float(valor), fonte, status))
    for chave in grupos:
        grupos[chave].sort(key=lambda x: x[0])
    return grupos


def backtest_lacuna_interna(grupos):
    """
    Oculta cada observação que possui dois anos conhecidos antes e dois depois.
    Métodos:
      - Persistência: y[t-1]
      - Interpolação linear: média entre y[t-1] e y[t+1], pois a série é anual
      - Regressão local: reta ajustada em t-2, t-1, t+1, t+2
    """
    linhas = []
    for (familia, serie), obs in grupos.items():
        anos = [x[0] for x in obs]
        valores = [x[1] for x in obs]
        for i in range(2, len(obs) - 2):
            ano = anos[i]
            real = valores[i]
            persistencia = valores[i - 1]
            interpolacao = (valores[i - 1] + valores[i + 1]) / 2.0
            xs = [anos[i - 2], anos[i - 1], anos[i + 1], anos[i + 2]]
            ys = [valores[i - 2], valores[i - 1], valores[i + 1], valores[i + 2]]
            regressao = regressao_linear_predicao(xs, ys, ano)
            estimativas = [persistencia, interpolacao, regressao]
            linhas.append([
                familia, serie, ano, real,
                persistencia, interpolacao, regressao,
                *[abs(real - est) for est in estimativas],
                *[sape(real, est) for est in estimativas],
            ])
    return linhas


def backtest_ponta(grupos):
    """
    Simula ausência no final disponível da série, usando apenas dados passados.
    Cada ano é avaliado quando existem pelo menos quatro observações anteriores.
    """
    linhas = []
    for (familia, serie), obs in grupos.items():
        anos = [x[0] for x in obs]
        valores = [x[1] for x in obs]
        for i in range(4, len(obs)):
            ano = anos[i]
            real = valores[i]
            persistencia = valores[i - 1]
            tendencia = regressao_linear_predicao(
                anos[i - 4:i], valores[i - 4:i], ano
            )
            media_movel = sum(valores[i - 3:i]) / 3.0
            estimativas = [persistencia, tendencia, media_movel]
            linhas.append([
                familia, serie, ano, real,
                persistencia, tendencia, media_movel,
                *[abs(real - est) for est in estimativas],
                *[sape(real, est) for est in estimativas],
            ])
    return linhas


def desempenho_por_metodo(linhas, tipo_lacuna):
    """Calcula MAE, RMSE, EM, sMAPE, NRMSE, MAD robusto e WAPE."""
    if tipo_lacuna == "Lacuna interna":
        metodos = ["Persistência", "Interpolação", "Regressão local"]
    else:
        metodos = ["Persistência", "Tendência 4 anos", "Média móvel 3 anos"]

    grupos = defaultdict(list)
    for linha in linhas:
        grupos[(linha[0], linha[1])].append(linha)

    saida = []
    for (familia, serie), registros in grupos.items():
        reais = [float(r[3]) for r in registros]
        media_abs_real = sum(abs(v) for v in reais) / len(reais)

        for j, metodo in enumerate(metodos):
            estimados = [float(r[4 + j]) for r in registros]
            erros = [y - yh for y, yh in zip(reais, estimados)]
            abs_erros = [abs(e) for e in erros]

            mae = sum(abs_erros) / len(erros)
            rmse = math.sqrt(sum(e * e for e in erros) / len(erros))
            em = sum(erros) / len(erros)
            smape = sum(sape(y, yh) for y, yh in zip(reais, estimados)) / len(erros)
            nrmse = 100.0 * rmse / media_abs_real if media_abs_real else None
            sigma_mad = mad_robusto(erros)
            soma_abs_real = sum(abs(y) for y in reais)
            wape = 100.0 * sum(abs_erros) / soma_abs_real if soma_abs_real else None

            saida.append([
                familia, serie, tipo_lacuna, metodo,
                mae, rmse, em, smape, nrmse, sigma_mad, len(erros), wape
            ])
    return saida


def selecionar_pesos_series(desempenho, grupos):
    """Seleciona o menor RMSE por série e cenário e converte sigma em peso."""
    por_chave = defaultdict(list)
    for r in desempenho:
        por_chave[(r[0], r[1], r[2])].append(r)

    linhas = []
    for chave, candidatos in por_chave.items():
        vencedor = min(candidatos, key=lambda r: r[5])
        familia, serie, tipo = chave
        sigma = vencedor[5]
        media_serie = sum(abs(x[1]) for x in grupos[(familia, serie)]) / len(grupos[(familia, serie)])
        peso = 1.0 / (sigma * sigma) if sigma else None
        linhas.append([
            familia, serie, tipo, vencedor[3],
            sigma, vencedor[9], vencedor[8], vencedor[7],
            media_serie, peso, None, vencedor[10]
        ])

    # Preserva a ordenação de SERIES_HISTORICAS e alterna lacuna interna/ponta.
    ordem_series = []
    for r in SERIES_HISTORICAS:
        chave = (r[0], r[1])
        if chave not in ordem_series:
            ordem_series.append(chave)
    ordem_tipo = {"Lacuna interna": 0, "Ponta da série": 1}
    pos = {ch: i for i, ch in enumerate(ordem_series)}
    linhas.sort(key=lambda r: (pos[(r[0], r[1])], ordem_tipo[r[2]]))

    max_peso = max(r[9] for r in linhas if r[9] is not None)
    for r in linhas:
        r[10] = r[9] / max_peso if r[9] is not None else None
    return linhas


def pesos_por_familia(desempenho, internos, pontas):
    """
    Agrupa os resíduos dos métodos vencedores de cada série por família e cenário.
    O pooling é feito sobre os erros observação a observação, preservando a
    heterogeneidade dentro da família.
    """
    # vencedor por série/cenário
    candidatos = defaultdict(list)
    for r in desempenho:
        candidatos[(r[0], r[1], r[2])].append(r)
    vencedor = {k: min(v, key=lambda r: r[5])[3] for k, v in candidatos.items()}

    metodo_idx_interno = {"Persistência": 4, "Interpolação": 5, "Regressão local": 6}
    metodo_idx_ponta = {"Persistência": 4, "Tendência 4 anos": 5, "Média móvel 3 anos": 6}

    pooled = defaultdict(list)
    for tipo, linhas, mapa in [
        ("Lacuna interna", internos, metodo_idx_interno),
        ("Ponta da série", pontas, metodo_idx_ponta),
    ]:
        for r in linhas:
            fam, ser, _, real = r[0], r[1], r[2], float(r[3])
            met = vencedor[(fam, ser, tipo)]
            est = float(r[mapa[met]])
            pooled[(fam, tipo)].append((real, real - est))

    # Mesma ordem de apresentação do Produto 06 original.
    ordem_fam = ["Consumo final", "Oferta interna bruta", "Perdas", "Transformação"]

    linhas_saida = []
    for fam in ordem_fam:
        for tipo in ["Lacuna interna", "Ponta da série"]:
            obs = pooled.get((fam, tipo), [])
            if not obs:
                continue
            reais = [x[0] for x in obs]
            erros = [x[1] for x in obs]
            sigma = math.sqrt(sum(e * e for e in erros) / len(erros))
            sigma_mad = mad_robusto(erros)
            mae = sum(abs(e) for e in erros) / len(erros)
            media_abs_real = sum(abs(y) for y in reais) / len(reais)
            nrmse = 100.0 * sigma / media_abs_real if media_abs_real else None
            peso = 1.0 / sigma**2 if sigma else None
            if fam == "Perdas":
                regra = "Usar σ absoluto; evitar CV relativo porque a série cruza zero e muda de sinal."
            else:
                regra = "Fallback: σ = max(σ_RMSE pooled; NRMSE×|x̂|/100), com análise de sensibilidade."
            linhas_saida.append([
                fam, tipo, sigma, sigma_mad, mae, media_abs_real,
                nrmse, peso, len(erros), regra
            ])
    return linhas_saida


# ---------------------------------------------------------------------------
# Aparência do arquivo
# ---------------------------------------------------------------------------

COR_ESCURO = "#50623A"
COR_MEDIO = "#84965F"
COR_CLARO = "#E9EFDD"
COR_DOURADO = "#C7A75B"
COR_CINZA = "#F2F2F2"
COR_BRANCO = "#FFFFFF"
COR_TEXTO = "#202020"


def aplicar_titulo(ws, texto, ultima_coluna):
    ws.merge_cells(f"A1:{ultima_coluna}1")
    ws.get_range("A1").values = [[texto]]
    ws.get_range(f"A1:{ultima_coluna}1").format = {
        "fill": COR_ESCURO,
        "font": {"bold": True, "color": COR_BRANCO, "size": 14, "name": "Arial"},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "row_height": 28,
    }


def cabecalho(rng):
    rng.format = {
        "fill": COR_MEDIO,
        "font": {"bold": True, "color": COR_BRANCO, "name": "Arial"},
        "horizontal_alignment": "center",
        "vertical_alignment": "center",
        "wrap_text": True,
    }


def corpo(rng):
    rng.format.font = {"name": "Arial", "color": COR_TEXTO, "size": 10}
    rng.format.vertical_alignment = "top"


def ajustar_colunas(ws, larguras):
    for col, largura in larguras.items():
        ws.get_range(f"{col}:{col}").format.column_width = largura


# ---------------------------------------------------------------------------
# Construção do workbook
# ---------------------------------------------------------------------------

def construir_workbook():
    grupos = agrupar_series()
    internos = backtest_lacuna_interna(grupos)
    pontas = backtest_ponta(grupos)
    desempenho = (
        desempenho_por_metodo(internos, "Lacuna interna")
        + desempenho_por_metodo(pontas, "Ponta da série")
    )
    # Ordenação compatível com o Produto 06 original:
    # cada série aparece com lacuna interna e, em seguida, ponta da série.
    ordem_series = []
    for r in SERIES_HISTORICAS:
        chave = (r[0], r[1])
        if chave not in ordem_series:
            ordem_series.append(chave)
    pos_serie = {ch: i for i, ch in enumerate(ordem_series)}
    ordem_tipo = {"Lacuna interna": 0, "Ponta da série": 1}
    ordem_metodo = {
        "Persistência": 0,
        "Interpolação": 1,
        "Regressão local": 2,
        "Tendência 4 anos": 1,
        "Média móvel 3 anos": 2,
    }
    desempenho.sort(key=lambda r: (
        pos_serie[(r[0], r[1])],
        ordem_tipo[r[2]],
        ordem_metodo[r[3]],
    ))
    pesos_serie = selecionar_pesos_series(desempenho, grupos)
    pesos_familia = pesos_por_familia(desempenho, internos, pontas)

    wb = Workbook.create()

    # 1. LEIA-ME
    ws = wb.worksheets.add("LEIA-ME")
    aplicar_titulo(ws, "PRODUTO 6 — PESOS EMPÍRICOS PARA RECONCILIAÇÃO A PARTIR DE BACKTESTING HISTÓRICO", "B")
    leia = [
        ["Objetivo", "Quantificar empiricamente a incerteza das estimativas por meio do backtesting das séries históricas do BEES e traduzir essa incerteza em pesos para a reconciliação."],
        ["Base efetivamente usada", "Séries históricas publicadas no BEES 2026: consumo final por fonte (2011–2025), OIB total (2016–2025) e centros de transformação/perdas (2012–2025)."],
        ["Rastreabilidade da base", "As séries utilizadas estão incorporadas na aba SERIES_HISTORICAS e neste script; a publicação e os balanços consolidados da ARSP são as fontes documentais de conferência."],
        ["Cenário A — lacuna interna", "Simula um ano faltante no meio da série. Compara persistência, interpolação linear e regressão linear local usando informação em ambos os lados da lacuna."],
        ["Cenário B — ponta da série", "Simula ausência no final da série usando somente dados anteriores: persistência, tendência linear com quatro anos e média móvel de três anos. Esse cenário complementa a análise apresentada na dissertação."],
        ["Seleção de método", "Para cada série e tipo de lacuna, seleciona-se o método de menor RMSE."],
        ["σ empírico principal", "O RMSE do método selecionado é adotado como medida empírica da incerteza da estimativa. Não representa a incerteza de medição da fonte original."],
        ["Peso da reconciliação", "Com matriz de covariância diagonal, o elemento diagonal do peso é pᵢ = 1/σᵢ². Menor incerteza implica maior influência na solução reconciliada."],
        ["Aproximação por família", "Quando não existe histórico específico da variável-alvo, emprega-se uma aproximação baseada no RMSE normalizado de séries ou famílias relacionadas, com a limitação explicitada."],
        ["Tabela 5 — eletricidade CF", "Lacuna interna: Interpolação; σ_RMSE = 36,58 mil tep."],
        ["Tabela 5 — óleo diesel CF", "Lacuna interna: Interpolação; σ_RMSE = 45,80 mil tep."],
        ["Tabela 5 — gás natural CF", "Lacuna interna: Regressão local; σ_RMSE = 104,21 mil tep."],
        ["Tabela 5 — gasolina CF", "Lacuna interna: Regressão local; σ_RMSE = 96,37 mil tep."],
        ["Tabela 5 — álcool etílico CF", "Lacuna interna: Regressão local; σ_RMSE = 27,03 mil tep."],
        ["Tabela 5 — GLP CF", "Lacuna interna: Interpolação; σ_RMSE = 7,21 mil tep."],
        ["Uso no Apêndice B", "Os RMSE e os erros históricos deste produto alimentam a estratégia S2 e a geração bootstrap das variáveis temporariamente retiradas no Produto 07 / Apêndice B."],
        ["Métricas principais", "MAE, RMSE, EM e WAPE. sMAPE e 1,4826×MAD são mantidos somente como diagnósticos exploratórios, não como critérios principais da dissertação."],
        ["Convenção do EM", "EM = observado − estimado: valores positivos indicam tendência de subestimação; valores negativos, superestimação."],
        ["Notação", "Na dissertação, P = C⁻¹. Os valores pᵢ = 1/σᵢ² correspondem aos elementos diagonais da matriz de pesos P."],
    ]
    ws.get_range(f"A3:B{2+len(leia)}").values = leia
    ws.get_range(f"A3:A{2+len(leia)}").format = {
        "fill": COR_CLARO, "font": {"bold": True, "color": COR_ESCURO, "name": "Arial"}
    }
    ws.get_range(f"A3:B{2+len(leia)}").format.wrap_text = True
    corpo(ws.get_range(f"A3:B{2+len(leia)}"))
    ws.get_range(f"A3:A{2+len(leia)}").format.font = {"bold": True, "color": COR_ESCURO, "name": "Arial"}
    ajustar_colunas(ws, {"A": 30, "B": 110})
    ws.freeze_panes.freeze_rows(2)

    # 2. FONTES_EVIDENCIAS
    ws = wb.worksheets.add("FONTES_EVIDENCIAS")
    aplicar_titulo(ws, "FONTES, SÉRIES UTILIZADAS E RASTREABILIDADE", "G")
    headers = ["ID","Conteúdo","Período","Local no BEES 2026","Uso","URL","Observação"]
    ws.get_range("A3:G3").values = [headers]
    cabecalho(ws.get_range("A3:G3"))
    ws.get_range(f"A4:G{3+len(FONTES_EVIDENCIAS)}").values = FONTES_EVIDENCIAS
    corpo(ws.get_range(f"A4:G{3+len(FONTES_EVIDENCIAS)}"))
    ws.get_range(f"A3:G{3+len(FONTES_EVIDENCIAS)}").format.wrap_text = True
    ajustar_colunas(ws, {"A":8,"B":28,"C":13,"D":26,"E":34,"F":48,"G":42})
    ws.freeze_panes.freeze_rows(3)

    # 3. SERIES_HISTORICAS
    ws = wb.worksheets.add("SERIES_HISTORICAS")
    aplicar_titulo(ws, "SÉRIES HISTÓRICAS UTILIZADAS", "F")
    h = ["Família","Série","Ano","Valor (mil tep)","Fonte","Status"]
    ws.get_range("A3:F3").values = [h]
    cabecalho(ws.get_range("A3:F3"))
    ws.get_range(f"A4:F{3+len(SERIES_HISTORICAS)}").values = SERIES_HISTORICAS
    corpo(ws.get_range(f"A4:F{3+len(SERIES_HISTORICAS)}"))
    ws.get_range(f"D4:D{3+len(SERIES_HISTORICAS)}").format.number_format = "0.0"
    ajustar_colunas(ws, {"A":20,"B":34,"C":10,"D":16,"E":43,"F":24})
    ws.freeze_panes.freeze_rows(3)

    # 4. BACKTEST_INTERNO
    ws = wb.worksheets.add("BACKTEST_INTERNO")
    aplicar_titulo(ws, "BACKTESTING — LACUNA HISTÓRICA INTERNA", "M")
    h = ["Família","Série","Ano ocultado","Real","Persistência","Interpolação","Regressão local",
         "|Erro| Persist.","|Erro| Interp.","|Erro| Regr.","sAPE Persist. (%)","sAPE Interp. (%)","sAPE Regr. (%)"]
    ws.get_range("A3:M3").values = [h]
    cabecalho(ws.get_range("A3:M3"))
    ws.get_range(f"A4:M{3+len(internos)}").values = internos
    corpo(ws.get_range(f"A4:M{3+len(internos)}"))
    ws.get_range(f"D4:M{3+len(internos)}").format.number_format = "0.000"
    ajustar_colunas(ws, {"A":19,"B":32,"C":12,"D":12,"E":13,"F":13,"G":16,"H":14,"I":14,"J":14,"K":15,"L":15,"M":15})
    ws.freeze_panes.freeze_rows(3)

    # 5. BACKTEST_PONTA
    ws = wb.worksheets.add("BACKTEST_PONTA")
    aplicar_titulo(ws, "BACKTESTING — PONTA DA SÉRIE / ANO CORRENTE AUSENTE", "M")
    h = ["Família","Série","Ano previsto","Real","Persistência","Tendência 4 anos","Média móvel 3 anos",
         "|Erro| Persist.","|Erro| Tend.","|Erro| MM3","sAPE Persist. (%)","sAPE Tend. (%)","sAPE MM3 (%)"]
    ws.get_range("A3:M3").values = [h]
    cabecalho(ws.get_range("A3:M3"))
    ws.get_range(f"A4:M{3+len(pontas)}").values = pontas
    corpo(ws.get_range(f"A4:M{3+len(pontas)}"))
    ws.get_range(f"D4:M{3+len(pontas)}").format.number_format = "0.000"
    ajustar_colunas(ws, {"A":19,"B":32,"C":12,"D":12,"E":13,"F":16,"G":17,"H":14,"I":14,"J":14,"K":15,"L":15,"M":15})
    ws.freeze_panes.freeze_rows(3)

    # 6. DESEMPENHO_METODOS
    ws = wb.worksheets.add("DESEMPENHO_METODOS")
    aplicar_titulo(ws, "DESEMPENHO DE TODOS OS MÉTODOS", "L")
    h = ["Família","Série","Tipo de lacuna","Método","MAE","RMSE = σ principal","EM (y − ŷ)",
         "sMAPE (%) — exploratório","NRMSE (%)","σ robusto MAD — exploratório","n","WAPE (%)"]
    ws.get_range("A3:L3").values = [h]
    cabecalho(ws.get_range("A3:L3"))
    ws.get_range(f"A4:L{3+len(desempenho)}").values = desempenho
    corpo(ws.get_range(f"A4:L{3+len(desempenho)}"))
    ws.get_range(f"E4:J{3+len(desempenho)}").format.number_format = "0.000"
    ws.get_range(f"L4:L{3+len(desempenho)}").format.number_format = "0.000"
    ajustar_colunas(ws, {"A":18,"B":30,"C":18,"D":20,"E":13,"F":18,"G":14,"H":21,"I":13,"J":16,"K":8,"L":13})
    ws.freeze_panes.freeze_rows(3)

    # 7. PESOS_SERIE
    ws = wb.worksheets.add("PESOS_SERIE")
    aplicar_titulo(ws, "PESOS EMPÍRICOS POR SÉRIE — MÉTODO VENCEDOR POR RMSE", "L")
    h = ["Família","Série","Tipo de lacuna","Método vencedor","σ_RMSE (mil tep)","σ_MAD robusto — exploratório",
         "NRMSE (%)","sMAPE (%) — exploratório","Média |série|","p = 1/σ²","Peso relativo* (diagnóstico)","n"]
    ws.get_range("A3:L3").values = [h]
    cabecalho(ws.get_range("A3:L3"))
    ws.get_range(f"A4:L{3+len(pesos_serie)}").values = pesos_serie
    corpo(ws.get_range(f"A4:L{3+len(pesos_serie)}"))
    ws.get_range(f"E4:K{3+len(pesos_serie)}").format.number_format = "0.000000"
    ajustar_colunas(ws, {"A":18,"B":30,"C":18,"D":22,"E":18,"F":17,"G":13,"H":20,"I":15,"J":16,"K":16,"L":8})
    ws.freeze_panes.freeze_rows(3)

    # 8. PESOS_FAMILIA
    ws = wb.worksheets.add("PESOS_FAMILIA")
    aplicar_titulo(ws, "PESOS DE FALLBACK POR FAMÍLIA — QUANDO NÃO HÁ HISTÓRICO DA CÉLULA EXATA", "J")
    h = ["Família","Tipo de lacuna","σ_RMSE pooled","σ_MAD pooled","MAE pooled","Média |real|",
         "NRMSE (%)","p=1/σ²","n","Regra recomendada"]
    ws.get_range("A3:J3").values = [h]
    cabecalho(ws.get_range("A3:J3"))
    ws.get_range(f"A4:J{3+len(pesos_familia)}").values = pesos_familia
    corpo(ws.get_range(f"A4:J{3+len(pesos_familia)}"))
    ws.get_range(f"C4:H{3+len(pesos_familia)}").format.number_format = "0.000000"
    ws.get_range(f"A3:J{3+len(pesos_familia)}").format.wrap_text = True
    ajustar_colunas(ws, {"A":20,"B":18,"C":17,"D":16,"E":15,"F":15,"G":13,"H":15,"I":8,"J":63})
    ws.freeze_panes.freeze_rows(3)

    # Dicionários para exemplos
    ps = {(r[0], r[1], r[2]): r for r in pesos_serie}
    pf = {(r[0], r[1]): r for r in pesos_familia}

    # 9. MATRIZ_W_EXEMPLO
    ws = wb.worksheets.add("MATRIZ_P_EXEMPLO")
    aplicar_titulo(ws, "EXEMPLO DE CONSTRUÇÃO DOS PESOS DA MATRIZ P A PARTIR DOS ERROS EMPÍRICOS", "J")
    h = ["Célula alvo","Tipo","Série de referência","Contexto","x̂ exemplo","σ empírico",
         "p=1/σ²","Origem do σ","Status","Observação"]
    ws.get_range("A3:J3").values = [h]
    cabecalho(ws.get_range("A3:J3"))
    exemplos = [
        ["CF Eletricidade 2025","Consumo final","Eletricidade","Lacuna interna",1468.4,
         ps[("Consumo final","Eletricidade","Lacuna interna")][4],
         ps[("Consumo final","Eletricidade","Lacuna interna")][9],
         "Backtesting direto da mesma série","Empírico","Aplicável a lacuna histórica interna de CF eletricidade."],
        ["CF Gás Natural 2025","Consumo final","Gás natural","Lacuna interna",1151.5,
         ps[("Consumo final","Gás natural","Lacuna interna")][4],
         ps[("Consumo final","Gás natural","Lacuna interna")][9],
         "Backtesting direto da mesma série","Empírico","Mesmo energético e mesma variável."],
        ["CF Gasolina 2025","Consumo final","Gasolina","Lacuna interna",627.2,
         ps[("Consumo final","Gasolina","Lacuna interna")][4],
         ps[("Consumo final","Gasolina","Lacuna interna")][9],
         "Backtesting direto da mesma série","Empírico","Ruptura em 2021 eleva o erro; manter análise de sensibilidade com σ_MAD."],
        ["OIB Total 2025","Oferta interna bruta","Total","Lacuna interna",10275.0,
         ps[("Oferta interna bruta","Total","Lacuna interna")][4],
         ps[("Oferta interna bruta","Total","Lacuna interna")][9],
         "Backtesting direto da OIB total","Empírico","Não equivale à OIB de um energético individual."],
        ["Transformação sem série exata","Transformação","Fallback de família","Lacuna interna",625.9,
         pf[("Transformação","Lacuna interna")][2],
         pf[("Transformação","Lacuna interna")][7],
         "Pooled de séries de transformação","Fallback","Usar somente quando não existir histórico da célula exata."],
        ["Perdas sem série exata","Perdas","Fallback de família","Lacuna interna",-136.1,
         pf[("Perdas","Lacuna interna")][2],
         pf[("Perdas","Lacuna interna")][7],
         "Pooled absoluto de perdas","Fallback","Não usar CV relativo devido a zeros e mudança de sinal."],
    ]
    ws.get_range("A4:J9").values = exemplos
    corpo(ws.get_range("A4:J9"))
    ws.get_range("E4:G9").format.number_format = "0.000000"
    ws.get_range("A3:J9").format.wrap_text = True
    ajustar_colunas(ws, {"A":27,"B":20,"C":24,"D":17,"E":13,"F":15,"G":15,"H":30,"I":12,"J":53})
    ws.freeze_panes.freeze_rows(3)

    # 10. RESULTADOS
    ws = wb.worksheets.add("RESULTADOS")
    aplicar_titulo(ws, "SÍNTESE CIENTÍFICA — PRODUTO 6", "B")
    resultados = [
        ["1. Incerteza empírica", "Para séries com histórico suficiente, σ é representado pelo RMSE do método selecionado no backtesting; trata-se de uma aproximação empírica da incerteza da estimativa."],
        ["2. Contexto importa", "A incerteza depende da série e da posição da lacuna, pois o conjunto de informações disponível muda entre lacunas internas e de ponta."],
        ["3. Eletricidade CF", "Melhor método interno: Interpolação; σ=36,58 mil tep."],
        ["4. Óleo diesel CF", "Melhor método interno: Interpolação; σ=45,80 mil tep."],
        ["5. Gás natural CF", "Melhor método interno: Regressão local; σ=104,21 mil tep."],
        ["6. Gasolina CF", "Melhor método interno: Regressão local; σ=96,37 mil tep. A queda atípica de 2021 eleva a incerteza empírica."],
        ["7. Álcool etílico total CF", "Melhor método interno: Regressão local; σ=27,03 mil tep."],
        ["8. GLP CF", "Melhor método interno: Interpolação; σ=7,21 mil tep."],
        ["9. OIB total", "Interpolação foi o melhor método interno; σ=528,82 mil tep. Para OIB de gás natural no Apêndice B, esse histórico é usado apenas como aproximação normalizada."],
        ["10. Transformações", "Na ausência de histórico específico da variável-alvo, utiliza-se aproximação por séries/famílias relacionadas; esse procedimento é explicitamente tratado como aproximação."],
        ["11. Perdas", "Séries que cruzam zero e mudam de sinal exigem cautela com métricas relativas; o erro absoluto é mais estável para caracterizar sua dispersão."],
        ["12. Peso na reconciliação", "Com matriz de covariância diagonal, pᵢ=1/σᵢ²: estimativas com menor incerteza recebem maior peso na função objetivo."],
        ["13. Uso no Produto 07", "Os erros históricos deste produto são reutilizados por bootstrap e os RMSE/NRMSE fornecem as incertezas empíricas da estratégia S2 no experimento de Monte Carlo."],
        ["14. Diagnósticos auxiliares", "sMAPE e 1,4826×MAD permanecem apenas como diagnósticos exploratórios e não substituem MAE, RMSE, EM e WAPE nem o RMSE adotado como σ."],
        ["15. Contribuição metodológica", "O Produto 06 conecta seleção do estimador, erro fora da amostra, quantificação empírica da incerteza e definição dos pesos usados na reconciliação."],
    ]
    ws.get_range(f"A3:B{2+len(resultados)}").values = resultados
    ws.get_range(f"A3:A{2+len(resultados)}").format = {
        "fill": COR_CLARO, "font": {"bold": True, "color": COR_ESCURO, "name": "Arial"}
    }
    corpo(ws.get_range(f"A3:B{2+len(resultados)}"))
    ws.get_range(f"A3:B{2+len(resultados)}").format.wrap_text = True
    ajustar_colunas(ws, {"A":33,"B":105})

    # 11. DASHBOARD
    ws = wb.worksheets.add("DASHBOARD")
    aplicar_titulo(ws, "PAINEL — INCERTEZA EMPÍRICA PARA CONSUMO FINAL (LACUNA INTERNA)", "E")
    h = ["Série","Método vencedor","σ_RMSE (mil tep)","NRMSE (%)","p=1/σ²"]
    ws.get_range("A3:E3").values = [h]
    cabecalho(ws.get_range("A3:E3"))
    cf_series = ["Eletricidade","Óleo diesel","Gás natural","Gasolina","Álcool etílico total","GLP"]
    dash = []
    for nome in cf_series:
        r = ps[("Consumo final", nome, "Lacuna interna")]
        dash.append([nome, r[3], r[4], r[6], r[9]])
    ws.get_range("A4:E9").values = dash
    corpo(ws.get_range("A4:E9"))
    ws.get_range("C4:E9").format.number_format = "0.000"
    ws.merge_cells("A10:E10")
    ws.get_range("A10").values = [[
        "Leitura: o RMSE do método selecionado é o σ empírico adotado; p=1/σ² define o peso na reconciliação. Menor σ implica maior peso."
    ]]
    ws.get_range("A10:E10").format = {
        "fill": COR_DOURADO, "font": {"bold": True, "name": "Arial", "color": "#000000"},
        "wrap_text": True, "row_height": 34
    }
    # Dados auxiliares do gráfico
    ws.get_range("G3:H3").values = [["Série","NRMSE (%)"]]
    cabecalho(ws.get_range("G3:H3"))
    ws.get_range("G4:H9").values = [[r[0], r[3]] for r in dash]
    ws.get_range("H4:H9").format.number_format = "0.000"
    ajustar_colunas(ws, {"A":23,"B":27,"C":18,"D":14,"E":16,"F":4,"G":23,"H":14})
    try:
        chart = ws.charts.add("bar", ws.get_range("G3:H9"))
        chart.title_text = "NRMSE do melhor estimador — Consumo Final"
        chart.has_legend = False
        chart.bar_options.direction = "column"
        chart.bar_options.grouping = "clustered"
        chart.set_position("A13", "G30")
    except Exception:
        pass

    # 12. REFERENCIAS_ABNT
    ws = wb.worksheets.add("REFERENCIAS_ABNT")
    aplicar_titulo(ws, "REFERÊNCIAS ABNT — PRODUTO 6", "E")
    h = ["Chave","Citação","Referência ABNT","Uso neste produto","URL/DOI"]
    ws.get_range("A3:E3").values = [h]
    cabecalho(ws.get_range("A3:E3"))
    refs = [
        ["ARSP2026a","(ARSP, 2026a)",
         "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo 2026: ano base 2025. Vitória: ARSP, out. 2026.",
         "Fonte das séries históricas de consumo final, OIB, transformação e perdas.", ARSP_PDF],
        ["ARSP2026b","(ARSP, 2026b)",
         "ARSP. Agência de Regulação de Serviços Públicos do Espírito Santo. Balanço Energético do Estado do Espírito Santo: balanços consolidados ES (mil tep) 2008 a 2025. Vitória: ARSP, 2026.",
         "Fonte oficial complementar para conferência das matrizes históricas.", ARSP_BALANCO],
        ["HYNDMAN2021","(HYNDMAN; ATHANASOPOULOS, 2021)",
         "HYNDMAN, Rob J.; ATHANASOPOULOS, George. Forecasting: principles and practice. 3. ed. Melbourne: OTexts, 2021.",
         "Avaliação fora da amostra, previsão ingênua e validação temporal.", "https://otexts.com/fpp3/"],
        ["LITTLE2019","(LITTLE; RUBIN, 2019)",
         "LITTLE, Roderick J. A.; RUBIN, Donald B. Statistical analysis with missing data. 3. ed. Hoboken: Wiley, 2019. DOI: 10.1002/9781119482260.",
         "Fundamentação estatística para dados ausentes.", "https://doi.org/10.1002/9781119482260"],
        ["NARASIMHAN2000","(NARASIMHAN; JORDACHE, 2000)",
         "NARASIMHAN, Shankar; JORDACHE, Cornelius. Data reconciliation and gross error detection: an intelligent use of process data. Houston: Gulf Publishing Company, 2000.",
         "Variâncias/incertezas e ponderação na reconciliação de dados.", ""],
        ["KOLASSA2007","(KOLASSA; SCHÜTZ, 2007)",
         "KOLASSA, Stephan; SCHÜTZ, Wolfgang. Advantages of the MAD/MEAN ratio over the MAPE. Foresight: The International Journal of Applied Forecasting, n. 6, p. 40–43, 2007.",
         "Fundamentação do WAPE empregado na avaliação.", ""],
    ]
    ws.get_range(f"A4:E{3+len(refs)}").values = refs
    corpo(ws.get_range(f"A4:E{3+len(refs)}"))
    ws.get_range(f"A3:E{3+len(refs)}").format.wrap_text = True
    ajustar_colunas(ws, {"A":18,"B":27,"C":105,"D":48,"E":55})
    ws.freeze_panes.freeze_rows(3)

    return wb


def main():
    parser = argparse.ArgumentParser(description="Gera o Produto 06 da dissertação.")
    parser.add_argument(
        "--output",
        default=BASE_DIR / "Produto_06_Pesos_Empiricos_Backtesting_BEES.xlsx",
        help="Caminho do arquivo XLSX de saída.",
    )
    args = parser.parse_args()

    wb = construir_workbook()
    destino = Path(args.output).resolve()
    destino.parent.mkdir(parents=True, exist_ok=True)
    SpreadsheetFile.export_xlsx(wb).save(str(destino))
    print(f"Arquivo gerado: {destino}")


if __name__ == "__main__":
    main()
