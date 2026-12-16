# Análise de turnover em Recursos Humanos

**Por que as pessoas saem da empresa, e onde o RH deve agir primeiro?**

Análise exploratória e associativa de uma base de 1.470 funcionários de uma empresa de tecnologia, feita em Excel com apoio de Python. O trabalho parte de perguntas simples ("quem são os funcionários?", "quantos saíram?") e chega a um plano de ação priorizado para reduzir o turnover.

> Primeiro desafio do curso de **Análise de Dados da Preditiva AI** (curso em andamento).

![Turnover geral](imagens/01_turnover_geral.png)

## Principais resultados

| | |
|---|---|
| **16,1%** | turnover da base (237 desligados em 1.470 funcionários) |
| **30,5% × 10,4%** | turnover de quem faz hora extra × de quem não faz (cerca de 3 vezes mais) |
| **0,25** | V de Cramér da hora extra, a maior associação entre as variáveis |
| **70%** | das saídas vêm de quem acumula 2 ou mais fatores de risco, um grupo que é só 35% do quadro |

## A história que os dados contam

A análise foi organizada em três partes, cada uma respondendo a uma pergunta, e termina com sugestões para o RH.

## Parte 1: Análise exploratória

*Quem são os funcionários e quantos deixaram a empresa?*

Para entender os dados e dar início ao projeto, construí tabelas dinâmicas, tabelas-resumo e gráficos, que trouxeram os primeiros insights. A base já veio bem estruturada e limpa, então não foi preciso preparar os dados antes da análise.

**16,1% dos funcionários deixaram a empresa: 237 de 1.470, ou 1 em cada 6.** Esse número é alto ou baixo? Como referência, a rotatividade do emprego formal no Brasil foi de 33,6% em 2025 (Novo Caged/MTE). A comparação não é direta: a taxa nacional é anual e reúne todos os setores, e a da base não tem período definido.

O quadro é formado principalmente por homens (60%), casados (45,8%), com ensino superior (38,9%), que viajam raramente (71%) e não fazem hora extra (71,7%). 61% avaliam o clima como alto ou muito alto.

![Perfil qualitativo](imagens/02_perfil_qualitativas.png)

A idade média é de 36,9 anos, e metade do quadro tem até 5 anos de casa. O salário médio (6.503) fica bem acima da mediana (4.919): poucos salários altos puxam a média para cima, e há 114 salários atípicos acima de 16.581. O mesmo tipo de assimetria aparece nas variáveis de tempo.

![Box-plots das variáveis quantitativas](imagens/03_boxplots_quantitativas.png)

Só 28% fazem hora extra. Será que esse grupo sai mais? E os mais novos de casa? Essas perguntas guiam a Parte 2.

## Parte 2: Análise de associação

*Quais características andam junto com a saída?*

Cruzei cada variável com o turnover usando duas medidas complementares: o **V de Cramér**, que mede a intensidade da associação, e o **Information Value (IV)**, que mede o poder da variável de separar quem sai de quem fica. As variáveis numéricas foram agrupadas em faixas.

| Variável | IV | Poder de separação | V de Cramér |
|---|---:|---|---:|
| Faz hora extra | 0,40 | forte | 0,25 |
| Ações da empresa | 0,32 | forte | 0,20 |
| Faixa salarial | 0,30 | forte | 0,21 |
| Tempo de empresa | 0,30 | forte | 0,21 |
| Faixa etária | 0,27 | médio | 0,20 |
| Estado civil | 0,22 | médio | 0,18 |
| Frequência de viagens | 0,12 | médio | 0,13 |
| Satisfação com o clima | 0,10 | fraco | 0,12 |
| Equilíbrio de vida | 0,07 | fraco | 0,11 |
| Distância do trabalho | 0,05 | fraco | 0,09 |
| Formação | 0,02 | sem poder | 0,05 (n.s.) |
| Gênero | 0,01 | sem poder | 0,03 (n.s.) |

*IV pela escala de Siddiqi; V de Cramér pela escala de Cohen; n.s. = não significativo no teste qui-quadrado (p ≥ 0,05). Tempo de empresa e faixa salarial ficam no limite entre médio e forte (IV ≈ 0,30).*

As duas medidas apontam para o mesmo lugar: **hora extra no topo**, seguida de um grupo ligado a remuneração e início de carreira. Gênero e formação não diferenciam quem sai de quem fica.

![Ranking de associação](imagens/04_ranking_v_cramer.png)

Na comparação direta entre os grupos, quem saiu é mais jovem, ganha menos e tem menos tempo de casa, de cargo e de carreira. Percentual de aumento salarial e número de empresas anteriores não diferem.

![Box-plots: saíram × ficaram](imagens/10_boxplots_saiu_vs_ficou.png)

## Parte 3: Probabilidades de turnover

*Dentro de cada grupo, qual a chance de alguém sair?*

Para as variáveis com poder médio ou forte, calculei a taxa de turnover de cada categoria, usando o total da própria categoria como denominador. Nos gráficos, a linha tracejada é a média geral (16,1%) e as barras laranja ficam acima dela.

**Hora extra.** Quem faz hora extra sai três vezes mais: 30,5% contra 10,4%. Esse grupo é 28% do quadro, mas responde por 54% das saídas (127 de 237). Entre quem faz hora extra e ganha até 3.000, a taxa chega a 56%.

![Turnover por hora extra](imagens/05_turnover_hora_extra.png)

**Início de carreira.** O risco se concentra nos dois primeiros anos de casa (29,8%) e na faixa de 18 a 25 anos (35,8%).

![Turnover por tempo de empresa e idade](imagens/06_turnover_inicio_carreira.png)

**Remuneração.** Salário até 3.000 (28,6%) e nenhum lote de ações (24,4%) acompanham mais saídas. Um detalhe que merece investigação: todos os 470 solteiros estão no grupo sem ações, então "solteiro" e "sem ações" são, em boa parte, o mesmo grupo.

![Turnover por salário e ações](imagens/07_turnover_remuneracao.png)

**Bem-estar e rotina.** Equilíbrio de vida ruim, clima baixo e viagens frequentes também elevam a taxa, com associação mais fraca.

![Turnover por bem-estar](imagens/08_turnover_bem_estar.png)

### O achado principal: os fatores se somam

Nenhuma variável sozinha passa de V = 0,30, ou seja, cada fator isolado tem associação fraca. Mas, ao contar quantos fatores de risco cada pessoa tem (faz hora extra, até 2 anos de casa, salário até 3.000, nenhum lote de ações), a probabilidade de saída sobe de 4,8% para 79,3%.

![Fatores combinados](imagens/09_fatores_combinados.png)

**70% das saídas (166 de 237) vêm das 509 pessoas com 2 ou mais fatores**, um grupo que é só 35% do quadro. Em vez de agir sobre todo o quadro, o RH pode concentrar as ações de retenção onde está a maior parte do problema.

## Sugestões para reduzir o turnover

1. **Controlar a hora extra:** painel mensal por equipe, teto de horas, folga compensatória e revisão do dimensionamento onde a hora extra é crônica.
2. **Cuidar dos dois primeiros anos:** onboarding estruturado com padrinho, conversas de permanência aos 3, 6 e 12 meses e trilha de carreira visível desde a admissão.
3. **Rever a remuneração de entrada:** comparar as faixas até 3.000 com o mercado, ampliar o acesso ao plano de ações para quem entra e checar por que nenhum solteiro tem ações.
4. **Clima, equilíbrio e viagens:** pesquisa de pulso trimestral, flexibilidade de horário e rodízio de viagens.
5. **Radar de risco:** acompanhar todo mês as pessoas com 2 ou mais fatores e priorizá-las nas conversas de permanência.

Para medir o resultado: acompanhar o turnover geral (hoje 16,1%) e, principalmente, o dos grupos de risco, como hora extra (30,5%), até 2 anos de casa (29,8%) e 2 ou mais fatores (32,6%).

## Cuidados na interpretação

- **Associação não é causa.** A hora extra pode refletir equipes subdimensionadas ou cargos mais pressionados, e não ser a causa da saída.
- **Os fatores se sobrepõem.** Idade, tempo de carreira, tempo de empresa e salário andam juntos, então seus efeitos não são independentes.
- **As faixas foram escolhidas pela análise.** Os cortes de idade, salário, tempo de casa e distância influenciam o resultado do qui-quadrado.
- **O radar de risco não é um modelo preditivo validado.** É uma regra simples de priorização e deve orientar conversas, nunca decisões sobre a pessoa.

## A base de dados

- 1.470 funcionários e 21 variáveis (idade, salário, tempo de empresa, hora extra, satisfação com o clima, equilíbrio de vida, entre outras).
- Variável-alvo: `Funcionário_deixou_a_empresa` (Sim = desligado recentemente).
- Nenhum valor ausente e nenhum ID repetido, então não foi preciso limpar nem excluir registros.
- Limitações: a base não tem datas, departamento nem cargo. Por isso o turnover é a proporção de desligados na base, e não uma taxa anual.

## Metodologia

O trabalho seguiu sete etapas.

**Etapa 1. Classificação das variáveis.** Cada variável foi classificada como qualitativa, qualitativa binária ou quantitativa, olhando para a natureza do dado e não só para o formato em que está gravado.

**Etapa 2. Variáveis qualitativas.** Tabelas de frequência absoluta e relativa e gráficos de barras para identificar as categorias predominantes.

**Etapa 3. Variáveis quantitativas.** Medidas de tendência central (média, mediana, moda), de dispersão (mínimo, máximo, amplitude, variância, desvio-padrão), quartis, amplitude interquartil e box-plots para enxergar assimetria e valores atípicos.

**Etapa 4. Turnover geral.**

```
Turnover (%) = desligados / total de funcionários da base × 100 = 237 / 1.470 = 16,1%
```

**Etapa 5. Turnover por categoria.** Para cada categoria: número de funcionários, número de desligados e taxa de desligamento, sempre usando o total da própria categoria como denominador. Variáveis numéricas (idade, salário, tempo de empresa, distância) foram agrupadas em faixas.

**Etapa 6. Análise bidimensional.** Para medir a associação entre cada variável e o turnover:

- **Teste qui-quadrado de independência:** verifica se a diferença entre as taxas das categorias pode ser obra do acaso (p < 0,05 = diferença significativa).
- **V de Cramér:** mede a intensidade da associação, de 0 (nenhuma) a 1 (total). Escala de Cohen: abaixo de 0,10 desprezível; 0,10 a 0,29 fraca; 0,30 a 0,49 moderada; 0,50 ou mais forte.
- **Comparação de médias e medianas** entre quem saiu e quem ficou, com teste de Mann-Whitney e correlação ponto-bisserial para as variáveis quantitativas.
- **Information Value (IV):** mede o poder de cada variável de separar quem sai de quem fica, a partir do Weight of Evidence (WOE) de cada categoria. Escala de Siddiqi: abaixo de 0,02 sem poder; 0,02 a 0,10 fraco; 0,10 a 0,30 médio; 0,30 a 0,50 forte.

```
%Saída    = desligados da categoria / total de desligados (237)
%Ficaram  = ativos da categoria / total de ativos (1.233)
WOE       = ln(%Saída / %Ficaram)
IV        = Σ (%Saída − %Ficaram) × WOE
```

**Etapa 7. Auditoria da Planilha1.** A aba original de resumo foi revisada fórmula por fórmula. O principal erro era o turnover calculado com o denominador errado: `=B4/B5` (237 / 1.233 = 19,2%, só os ativos) em vez de `=B4/B6` (237 / 1.470 = 16,1%). Também havia frequências relativas de viagens trocadas entre as linhas, um desvio-padrão digitado errado (3,17 em vez de 3,57) e um número gravado como texto.

## Conteúdo do repositório

```
├── dados/
│   └── Base_RH.xlsx                      # base original (abas Metadados, Base e Planilha1)
├── planilhas/
│   └── Base_RH_Analise_Etapas1a6.xlsx    # análise completa, com fórmulas e gráficos
├── scripts/
│   ├── analise_etapas1a6.py              # gera a planilha de análise a partir da base
│   └── gerar_graficos.py                 # gera as imagens deste README
├── imagens/                              # gráficos usados abaixo
└── requirements.txt
```

### Abas da planilha de análise

| Aba | O que tem |
|---|---|
| Resumo | Síntese dos achados, suposições adotadas e inconsistências encontradas na Planilha1 |
| Metadados | Dicionário das 21 variáveis com a coluna **Tipo de variável** (Etapa 1) |
| E2_Qualitativas | Frequências absolutas e relativas e gráficos de barras (Etapa 2) |
| E3_Quantitativas / Medidas_Quantitativas | Média, mediana, moda, mínimo, máximo, amplitude, variância, desvio-padrão, quartis, AIQ, box-plots e histogramas (Etapa 3) |
| E4_Turnover | Taxa geral de turnover (Etapa 4) |
| E5_Turnover_Categorias | Turnover por categoria de cada variável, com o total da categoria como denominador (Etapa 5) |
| E6_Bidimensional / E6_Classificacao | Tabelas de contingência, qui-quadrado, V de Cramér, comparação de médias e medianas, Mann-Whitney e r ponto-bisserial (Etapa 6) |
| Qualitativas_IV | %Freq, %Saída, %Ficaram, %turnover, odds, WOE e Information Value (IV) por categoria |
| Base | Cópia dos dados originais, usada pelas fórmulas |

Os cálculos estão em **fórmulas do Excel** ligadas à aba Base, para que qualquer pessoa possa conferir de onde vem cada número. Só o p-valor do teste de Mann-Whitney é calculado em Python e gravado como valor fixo, porque o Excel não tem essa função.

## Como reproduzir

```bash
pip install -r requirements.txt
python scripts/analise_etapas1a6.py   # recria planilhas/Base_RH_Analise_Etapas1a6.xlsx
python scripts/gerar_graficos.py      # recria as imagens em imagens/
```

## Ferramentas

Excel (fórmulas, tabelas dinâmicas e gráficos) · Python (pandas, SciPy, Matplotlib, openpyxl)
