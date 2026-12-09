---
title: "Power BI do Básico ao Avançado"
subtitle: "Apostila oficial do curso — do primeiro relatório ao DAX avançado e publicação"
lang: pt-BR
---

# Como usar esta apostila

O curso tem **12 módulos** e um **projeto final**. Do Módulo 2 em diante você constrói, passo a passo, um único relatório completo de uma empresa fictícia de eletrônicos ("TechMais"), com 6.000 vendas de 2024 e 2025.

| Nível | Módulos | Você sai sabendo |
|---|---|---|
| Básico | 1 a 4 | Instalar, importar dados, limpar no Power Query e montar os primeiros visuais |
| Intermediário | 5 a 8 | Modelagem estrela, relacionamentos, DAX essencial, tabela calendário e inteligência de tempo |
| Avançado | 9 a 12 | CALCULATE a fundo, contexto, DAX avançado, design de dashboards, publicação, segurança (RLS) e performance |

**Arquivos da pasta `dados/`** (todos fictícios, gerados por `scripts/gerar_materiais.py`):

| Arquivo | Tipo | Conteúdo |
|---|---|---|
| `fVendas.csv` (e `.xlsx`) | Fato | 6.000 vendas: ID_Venda, Data, ID_Cliente, ID_Produto, ID_Vendedor, Canal, Pagamento, Quantidade, Preco_Unitario, Desconto |
| `fMetas.csv` | Fato | Meta mensal por vendedor (2024–2025) |
| `dProdutos.csv` | Dimensão | 15 produtos com categoria, custo e preço |
| `dClientes.csv` | Dimensão | 300 clientes com cidade, UF, região, segmento |
| `dVendedores.csv` | Dimensão | 6 vendedores em 2 equipes |
| `base_suja_para_power_query.csv` | Treino | Base bagunçada para o Módulo 3 |
| `metas_formato_largo.xlsx` | Treino | Metas com meses em colunas — para "despivotar" |

> Os CSVs usam **ponto e vírgula** como separador e codificação **UTF-8**. Se os acentos aparecerem errados na importação, escolha "65001: Unicode (UTF-8)" em *Origem do Arquivo*.

> **Convenção de nomes:** tabelas fato começam com `f`, dimensões com `d`, medidas ficam numa tabela `_Medidas`. Os nomes das funções DAX são sempre em inglês, mesmo no Power BI em português.

---

# NÍVEL BÁSICO

## Módulo 1 — O que é Power BI e primeiros passos

### 1.1 O ecossistema

| Peça | Para quê |
|---|---|
| **Power BI Desktop** | Gratuito (Windows). Onde você importa, modela e cria os relatórios (`.pbix`). |
| **Serviço do Power BI** (app.powerbi.com) | Publicar, compartilhar, agendar atualização, criar painéis e apps. |
| **Power BI Mobile** | Ver relatórios no celular. |
| **Gateway** | Ponte entre o Serviço e dados locais (arquivos na rede, SQL Server da empresa). |
| **Licenças** | *Free* (uso pessoal), *Pro* (compartilhar com outros usuários Pro), *Premium por usuário* / *Fabric* (capacidades maiores). Verifique os preços atuais no site da Microsoft. |

**Fluxo de trabalho do BI** — memorize, é a espinha dorsal do curso:

> **Obter dados → Tratar (Power Query) → Modelar (relacionamentos) → Calcular (DAX) → Visualizar → Publicar e compartilhar**

### 1.2 Instalação

Instale o Power BI Desktop pela **Microsoft Store** (atualiza sozinho) ou pelo site da Microsoft. Em Arquivo → Opções → Configurações regionais, confira se a localidade é Português (Brasil).

### 1.3 A interface

- **Três modos de exibição** (barra esquerda): **Relatório** (visuais), **Tabela/Dados** (ver as linhas) e **Modelo** (relacionamentos). Nas versões recentes há também o **Modo de exibição DAX** (consultas).
- **Painéis à direita:** *Visualizações* (escolher e formatar visuais), *Dados* (tabelas e campos), *Filtros*.
- **Faixa de opções:** Página Inicial (Obter dados, Transformar dados, Atualizar, Publicar), Inserir, Modelagem, Exibir.

### 1.4 Seu primeiro relatório em 10 minutos

1. Página Inicial → **Obter dados** → *Texto/CSV* → `fVendas.csv` → **Carregar**.
2. No painel Dados, marque `Quantidade` → o Power BI cria uma coluna/visual automaticamente.
3. Clique em uma área vazia, escolha o visual **Cartão** e arraste `Quantidade` → total de itens vendidos.
4. Insira um **Gráfico de colunas** com `Canal` no Eixo X e `Quantidade` no Eixo Y.
5. Clique numa coluna do gráfico: o cartão filtra junto. Isso é **interação entre visuais** — a mágica do Power BI.
6. Salve como `TechMais.pbix`.

---

## Módulo 2 — Obtendo dados

### 2.1 Fontes mais comuns

Excel, CSV/Texto, **Pasta** (combina dezenas de arquivos iguais), SharePoint/OneDrive, Web, SQL Server, MySQL, PostgreSQL, Google Sheets (por link de exportação ou conector), APIs JSON, Dataverse, Salesforce, Google Analytics e centenas de outros conectores.

### 2.2 Importar × DirectQuery × Live Connection

| Modo | Como funciona | Quando usar |
|---|---|---|
| **Importar** | Copia os dados para dentro do `.pbix` (comprimidos) | Padrão. Rápido, permite tudo. |
| **DirectQuery** | Consulta a fonte a cada clique | Bases enormes ou necessidade de dado em tempo quase real |
| **Live Connection** | Conecta num modelo já publicado | Reaproveitar um modelo "oficial" da empresa |

### 2.3 Prática — carregar o modelo TechMais

1. Obter dados → Texto/CSV → carregue `fVendas.csv`, `dProdutos.csv`, `dClientes.csv`, `dVendedores.csv` e `fMetas.csv`. Em cada um clique em **Transformar Dados** (e não em Carregar) — vamos revisar antes.
2. Nas consultas, confira o tipo de cada coluna: `Data` = Data; `Quantidade` = Número inteiro; `Preco_Unitario` e `Desconto` = Número decimal; IDs = Texto.
3. **Fechar e Aplicar.**

> **Dica profissional:** guarde os arquivos numa pasta fixa e crie um **parâmetro** `CaminhoDados` (Gerenciar Parâmetros) usado nas fontes. Se a pasta mudar, você altera em um só lugar.

---

## Módulo 3 — Power Query: tratamento de dados

O Power Query grava **cada passo** que você faz (painel *Etapas Aplicadas*). Na próxima atualização, todos os passos são repetidos sozinhos nos dados novos. Por trás, ele escreve código na **linguagem M** (veja em Exibir → Editor Avançado).

### 3.1 Transformações essenciais

| Tarefa | Onde |
|---|---|
| Promover cabeçalhos | Página Inicial → Usar a primeira linha como cabeçalho |
| Alterar tipo | Ícone ao lado do nome da coluna (use *Usando localidade* para datas e números em outro formato) |
| Remover colunas / linhas em branco / erros / duplicadas | Página Inicial → Remover |
| Substituir valores | Transformar → Substituir valores |
| Formatar texto | Transformar → Formato → Aparar, Limpar, MAIÚSCULAS, Colocar Cada Palavra Em Maiúscula |
| Dividir coluna | Transformar → Dividir coluna → por delimitador |
| Preencher para baixo | Transformar → Preenchimento → Para baixo |
| Coluna condicional | Adicionar coluna → Coluna condicional |
| Coluna de exemplos | Adicionar coluna → Coluna de exemplos (o "Ctrl+E" do Power Query) |
| Coluna personalizada | Adicionar coluna → Coluna personalizada (fórmula M) |
| Agrupar | Transformar → Agrupar por |
| Despivotar | Transformar → Transformar colunas em linhas (*Unpivot*) |
| Mesclar consultas | Página Inicial → Mesclar consultas (o "PROCV") |
| Acrescentar consultas | Página Inicial → Acrescentar (empilhar tabelas iguais) |

### 3.2 Prática A — limpar `base_suja_para_power_query.csv`

Problemas propositais: datas em três formatos, nomes de produto em maiúsculas/minúsculas e com espaços, valores como texto `R$ 1.234,00`, quantidades vazias, vendedor e canal na mesma coluna, 15 linhas duplicadas.

1. Importe o arquivo → Transformar Dados.
2. **Remover duplicadas:** selecione todas as colunas (`Ctrl + A`) → Remover Linhas → Remover Duplicatas.
3. **Produto:** Transformar → Formato → *Aparar* → *Colocar Cada Palavra Em Maiúscula*.
4. **Valor:** Substituir `R$ ` por nada → Substituir `.` por nada → Alterar tipo → *Usando localidade* → Número decimal, Português (Brasil).
5. **qtd:** filtre linhas vazias ou substitua `null` por 1 (decida a regra de negócio e documente!).
6. **data venda:** Os três formatos não convertem num só passo. Adicione uma **Coluna personalizada**:

   ```m
   = try Date.FromText([data venda], [Format="dd/MM/yyyy"])
     otherwise try Date.FromText([data venda], [Format="yyyy-MM-dd"])
     otherwise Date.FromText([data venda], [Format="dd-MM-yyyy"])
   ```

   Defina o tipo como Data e remova a coluna original.
7. **vendedor/canal:** Dividir coluna → por delimitador ` - ` → renomeie para `Vendedor` e `Canal`.
8. Renomeie a consulta para `fVendasTratada`. Confira o *Perfil da coluna* (Exibir → Qualidade e Distribuição da coluna): 0% de erros e vazios.

### 3.3 Prática B — despivotar metas

`metas_formato_largo.xlsx` tem um vendedor por linha e 12 colunas de meses. Isso é ótimo para ler, péssimo para analisar.

1. Importe → selecione a coluna `Vendedor` → botão direito → **Transformar demais colunas em linhas**.
2. Renomeie `Atributo` → `Mês` e `Valor` → `Meta`. Pronto: 72 linhas (6 × 12) no formato certo.

### 3.4 Prática C — Mesclar

Em `fVendas`, mescle com `dProdutos` por `ID_Produto` e expanda só `Custo_Unitario`. (Em seguida, **desfaça**: no Módulo 5 você verá que o certo é relacionar as tabelas no modelo, não trazer tudo para a fato. Mesclar é útil quando a informação precisa existir antes do modelo.)

### 3.5 Boas práticas de Power Query

- Renomeie as etapas (botão direito → Renomear) — seu "eu" do futuro agradece.
- Remova colunas desnecessárias **cedo**: modelo mais leve, atualização mais rápida.
- Desabilite o carregamento de consultas intermediárias (botão direito → desmarcar *Habilitar carga*).
- Agrupe consultas em pastas: *Fatos*, *Dimensões*, *Parâmetros*, *Auxiliares*.

---

## Módulo 4 — Visualizações essenciais

### 4.1 Os visuais que você mais vai usar

| Visual | Use para |
|---|---|
| **Cartão** / Cartão (novo) / Cartão de várias linhas | KPIs: faturamento, margem, nº de clientes |
| **Colunas / Barras** (agrupadas, empilhadas, 100%) | Comparar categorias, rankings |
| **Linhas** / Área | Evolução no tempo |
| **Linha e colunas** (combinação) | Realizado × meta, valor × % |
| **Pizza / Rosca** | Participação, com até 5 fatias |
| **Tabela** / **Matriz** | Detalhes; a Matriz é a "tabela dinâmica" do Power BI |
| **Mapa / Mapa coroplético / Mapa de formas** | Dados geográficos |
| **Funil** | Etapas de processo |
| **Cascata** | O que levou de um valor a outro |
| **Dispersão** | Relação entre duas medidas |
| **Medidor** / **KPI** | Atingimento de meta |
| **Segmentação de dados** (Slicer) | Filtros clicáveis para o usuário |
| **Árvore hierárquica** / **Influenciadores principais** | Visuais de IA para explorar causas |

### 4.2 Formatação

Painel *Visualizações* → ícone do pincel: **Visual** (eixos, rótulos, cores, colunas) e **Geral** (título, efeitos, tamanho). Use **formatação condicional** em cores de colunas, fundo de células da matriz, ícones e barras de dados — clique no **fx** ao lado da cor.

### 4.3 Filtros e interações

- **Painel Filtros:** filtro no nível do *visual*, da *página* ou de *todas as páginas*. Filtro *N superior* (Top 5 produtos).
- **Editar interações** (Formatar → Editar interações): escolha se um visual filtra, realça ou não afeta os outros.
- **Sincronizar segmentações** (Exibir → Sincronizar segmentações): o mesmo filtro em várias páginas.
- **Drill down / Hierarquias:** coloque Ano > Trimestre > Mês no eixo e use as setas para descer e subir.
- **Drill through (Detalhamento):** página de detalhe de um produto acessada pelo botão direito.
- **Dica de ferramenta personalizada:** uma mini-página que aparece ao passar o mouse.

### 4.4 Prática — página "Visão Geral" (versão inicial)

Monte: 3 cartões (Quantidade, nº de vendas com `Contagem de ID_Venda`, nº de clientes com `Contagem distinta de ID_Cliente`), colunas por Canal, rosca por Pagamento, linhas de Quantidade por Data (hierarquia Ano/Mês), segmentação por Canal.

> Você vai perceber que ainda **não** existe "Faturamento" nem "Lucro" — eles dependem de preço × quantidade × desconto e do custo em outra tabela. Para isso precisamos de **modelagem** e **DAX** (Módulos 5 e 6).

---

# NÍVEL INTERMEDIÁRIO

## Módulo 5 — Modelagem de dados

### 5.1 Fato × Dimensão

- **Tabela fato:** eventos/medições, muitas linhas, colunas numéricas e chaves (fVendas, fMetas).
- **Tabela dimensão:** descreve o "quem, o quê, onde, quando" (dProdutos, dClientes, dVendedores, dCalendario). Poucas linhas, uma linha por item, chave única.

### 5.2 Esquema estrela (Star Schema)

Dimensões no centro de cada ponta, fatos no meio; relacionamentos **1 : \*** (um para muitos) **da dimensão para a fato**, com filtro em **direção única** (dimensão filtra a fato).

```
            dCalendario
                 │ 1
                 ▼ *
dClientes 1──► fVendas ◄──1 dProdutos
                 ▲ *
                 │ 1
            dVendedores ──1──► fMetas
```

Evite: tabelas "flat" gigantes com tudo junto; relacionamentos muitos-para-muitos sem necessidade; filtro bidirecional por padrão (gera ambiguidade e lentidão).

### 5.3 Prática — relacionamentos

No modo **Modelo**, arraste:

- `dProdutos[ID_Produto]` → `fVendas[ID_Produto]`
- `dClientes[ID_Cliente]` → `fVendas[ID_Cliente]`
- `dVendedores[ID_Vendedor]` → `fVendas[ID_Vendedor]`
- `dVendedores[ID_Vendedor]` → `fMetas[ID_Vendedor]`
- `dCalendario[Data]` → `fVendas[Data]` (após o Módulo 7)

Confira: cardinalidade **Um para muitos**, direção **Única**. Oculte nas fatos as chaves (`ID_*`) para o usuário usar sempre os campos das dimensões (botão direito → Ocultar na exibição de relatório).

### 5.4 Configurações de modelagem que fazem diferença

- **Categoria de dados** em Cidade/UF (mapas funcionam melhor).
- **Classificar por coluna:** nome do mês ordenado pelo número do mês.
- **Formato** e **resumo padrão** ("Não resumir" em anos e códigos).
- **Pastas de exibição** para organizar campos e medidas.

---

## Módulo 6 — DAX essencial: colunas calculadas e medidas

**DAX** (Data Analysis Expressions) é a linguagem de fórmulas do Power BI.

### 6.1 Coluna calculada × Medida

| | Coluna calculada | Medida |
|---|---|---|
| Calculada quando | na atualização, linha a linha | na hora, conforme os filtros do visual |
| Ocupa memória | sim | não |
| Usa | para **filtrar/agrupar/segmentar** (faixa etária, categoria) | para **números agregados** (soma, %, variação) |
| Regra prática | use o mínimo possível | use sempre que for um número exibido |

### 6.2 Crie a tabela de medidas

Página Inicial → **Inserir dados** → tabela vazia chamada `_Medidas` → Carregar. Toda medida nova: botão direito em `_Medidas` → Nova medida. (Depois de criar a primeira, exclua a coluna vazia.)

### 6.3 Medidas base do projeto TechMais

```dax
Faturamento =
SUMX (
    fVendas,
    fVendas[Quantidade] * fVendas[Preco_Unitario] * ( 1 - fVendas[Desconto] )
)

Custo =
SUMX (
    fVendas,
    fVendas[Quantidade] * RELATED ( dProdutos[Custo_Unitario] )
)

Lucro = [Faturamento] - [Custo]

Margem % = DIVIDE ( [Lucro], [Faturamento] )

Qtd Vendida = SUM ( fVendas[Quantidade] )

Nº Vendas = COUNTROWS ( fVendas )

Ticket Médio = DIVIDE ( [Faturamento], [Nº Vendas] )

Clientes Ativos = DISTINCTCOUNT ( fVendas[ID_Cliente] )

Desconto Médio % = AVERAGE ( fVendas[Desconto] )

Meta = SUM ( fMetas[Meta] )
```

Pontos-chave:

- **Funções X (iteradoras)** — `SUMX`, `AVERAGEX`, `MAXX`, `COUNTX` — percorrem a tabela linha a linha e somam o resultado de uma expressão. Usamos `SUMX` porque o faturamento depende de três colunas.
- **RELATED** traz um valor da dimensão (lado 1) para a linha da fato (lado \*), graças ao relacionamento.
- **DIVIDE** é a divisão segura (não dá erro quando divide por zero).
- **Reaproveite medidas** dentro de medidas: `[Lucro]` usa `[Faturamento]` e `[Custo]`.
- Formate cada medida (Ferramentas de medida → Formato): moeda R$ para valores, % com 1 casa para margem.

### 6.4 Colunas calculadas úteis

Em `dClientes`:

```dax
Idade = DATEDIFF ( dClientes[Data_Nascimento], TODAY (), YEAR )

Faixa Etária =
SWITCH (
    TRUE (),
    dClientes[Idade] < 25, "18-24",
    dClientes[Idade] < 35, "25-34",
    dClientes[Idade] < 45, "35-44",
    dClientes[Idade] < 55, "45-54",
    "55+"
)
```

Em `dProdutos`:

```dax
Faixa de Preço = IF ( dProdutos[Preco_Lista] >= 1000, "Premium", "Acessível" )
```

### 6.5 Funções DAX básicas por família

| Família | Funções |
|---|---|
| Agregação | SUM, AVERAGE, MIN, MAX, COUNT, COUNTROWS, DISTINCTCOUNT |
| Iteradoras | SUMX, AVERAGEX, MINX, MAXX, COUNTX, RANKX |
| Lógica | IF, SWITCH, AND (&&), OR (\|\|), NOT, COALESCE |
| Texto | CONCATENATE (&), LEFT, RIGHT, MID, UPPER, FORMAT, LEN |
| Data | DATE, YEAR, MONTH, DAY, TODAY, DATEDIFF, EOMONTH, WEEKDAY |
| Relação | RELATED, RELATEDTABLE, USERELATIONSHIP |
| Informação | ISBLANK, HASONEVALUE, SELECTEDVALUE, ISINSCOPE |

**Prática:** refaça a página "Visão Geral" com cartões de Faturamento, Lucro, Margem %, Ticket Médio e Clientes Ativos.

---

## Módulo 7 — Tabela Calendário

Toda análise de tempo séria precisa de uma tabela de datas **contínua** (sem buracos), marcada como tabela de datas.

### 7.1 Criando com DAX

Modelagem → Nova tabela:

```dax
dCalendario =
VAR DataInicial = DATE ( YEAR ( MIN ( fVendas[Data] ) ), 1, 1 )
VAR DataFinal   = DATE ( YEAR ( MAX ( fVendas[Data] ) ), 12, 31 )
RETURN
ADDCOLUMNS (
    CALENDAR ( DataInicial, DataFinal ),
    "Ano", YEAR ( [Date] ),
    "Nº Mês", MONTH ( [Date] ),
    "Mês", FORMAT ( [Date], "mmm" ),
    "Mês/Ano", FORMAT ( [Date], "mmm/yy" ),
    "AnoMês", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "Trimestre", "T" & QUARTER ( [Date] ),
    "Dia da Semana", FORMAT ( [Date], "ddd" ),
    "Nº Dia Semana", WEEKDAY ( [Date], 2 ),
    "Fim de Semana", IF ( WEEKDAY ( [Date], 2 ) > 5, "Sim", "Não" )
)
```

Depois:

1. Renomeie a coluna `Date` para `Data`.
2. Botão direito na tabela → **Marcar como tabela de data** → coluna `Data`.
3. Classifique `Mês` por `Nº Mês`, `Mês/Ano` por `AnoMês`, `Dia da Semana` por `Nº Dia Semana`.
4. Relacione `dCalendario[Data]` → `fVendas[Data]`.
5. Desative a *Data/hora automática* (Arquivo → Opções → Carregamento de Dados) para o modelo ficar mais leve.

### 7.2 E as metas, que são mensais?

`fMetas` tem Ano e Mês, não data. Crie em `fMetas` uma coluna `Data = DATE ( fMetas[Ano], fMetas[Mes], 1 )` e relacione com `dCalendario[Data]`. Assim **Ano** e **Mês** da calendário filtram vendas e metas ao mesmo tempo.

```dax
Atingimento Meta % = DIVIDE ( [Faturamento], [Meta] )
```

> Nível de detalhe diferente (vendas diárias × metas mensais) é um tema clássico de modelagem. Analise a meta apenas em mês/ano/vendedor — no nível de dia ela não faz sentido.

---

## Módulo 8 — Inteligência de tempo

Com a calendário marcada, o DAX entende períodos:

```dax
Faturamento LY =
CALCULATE ( [Faturamento], SAMEPERIODLASTYEAR ( dCalendario[Data] ) )

Var % YoY = DIVIDE ( [Faturamento] - [Faturamento LY], [Faturamento LY] )

Faturamento YTD = TOTALYTD ( [Faturamento], dCalendario[Data] )

Faturamento YTD LY =
CALCULATE ( [Faturamento YTD], SAMEPERIODLASTYEAR ( dCalendario[Data] ) )

Faturamento Mês Anterior =
CALCULATE ( [Faturamento], DATEADD ( dCalendario[Data], -1, MONTH ) )

Var % MoM =
DIVIDE ( [Faturamento] - [Faturamento Mês Anterior], [Faturamento Mês Anterior] )

Média Móvel 3M =
AVERAGEX (
    DATESINPERIOD ( dCalendario[Data], MAX ( dCalendario[Data] ), -3, MONTH ),
    [Faturamento]
)

Faturamento Acumulado =
CALCULATE (
    [Faturamento],
    FILTER ( ALL ( dCalendario[Data] ), dCalendario[Data] <= MAX ( dCalendario[Data] ) )
)
```

Outras: `DATESYTD`, `DATESMTD`, `DATESQTD`, `PARALLELPERIOD`, `PREVIOUSMONTH`, `ENDOFMONTH`, `DATESBETWEEN`.

**Prática:** página "Tendência" — gráfico de linhas Faturamento × Faturamento LY por mês; matriz Mês × (Faturamento, LY, Var % YoY com ícones ▲▼); linha com Média Móvel 3M.

---

# NÍVEL AVANÇADO

## Módulo 9 — CALCULATE e contexto de avaliação

### 9.1 Os dois contextos

- **Contexto de filtro:** os filtros que chegam à medida — linhas/colunas do visual, segmentações, filtros do painel, outros visuais.
- **Contexto de linha:** "a linha atual" — existe em colunas calculadas e dentro de iteradoras (SUMX…).
- **Transição de contexto:** quando uma medida é chamada dentro de um contexto de linha, o CALCULATE (implícito em toda medida) transforma a linha atual em filtro.

### 9.2 CALCULATE

`CALCULATE ( expressão, filtro1, filtro2, … )` — avalia a expressão **modificando** o contexto de filtro. É a função mais importante do DAX.

```dax
Faturamento E-commerce =
CALCULATE ( [Faturamento], fVendas[Canal] = "E-commerce" )

Faturamento Corporativo 2025 =
CALCULATE ( [Faturamento], dClientes[Segmento] = "Corporativo", dCalendario[Ano] = 2025 )
```

### 9.3 Modificadores de filtro

| Função | Efeito | Exemplo |
|---|---|---|
| `ALL ( tabela/coluna )` | remove filtros | total geral para % |
| `ALLSELECTED ( … )` | remove filtros do visual mas respeita segmentações | % do total visível |
| `ALLEXCEPT ( tabela, col )` | remove todos menos os da coluna | |
| `REMOVEFILTERS ( … )` | igual a ALL dentro do CALCULATE (mais legível) | |
| `KEEPFILTERS ( … )` | adiciona o filtro sem substituir o existente | |
| `FILTER ( tabela, condição )` | filtro com condição complexa (linha a linha) | |
| `VALUES / DISTINCT` | valores visíveis no contexto | |
| `USERELATIONSHIP` | ativa um relacionamento inativo | data de venda × data de entrega |
| `CROSSFILTER` | muda direção do filtro só nesta medida | |

```dax
% do Total =
DIVIDE ( [Faturamento], CALCULATE ( [Faturamento], REMOVEFILTERS ( dProdutos ) ) )

% do Total Visível =
DIVIDE ( [Faturamento], CALCULATE ( [Faturamento], ALLSELECTED ( dProdutos ) ) )

% da Categoria =
DIVIDE (
    [Faturamento],
    CALCULATE ( [Faturamento], REMOVEFILTERS ( dProdutos[Produto] ) )
)

Vendas Grandes (> R$ 3 mil) =
CALCULATE (
    [Nº Vendas],
    FILTER ( fVendas, fVendas[Quantidade] * fVendas[Preco_Unitario] > 3000 )
)
```

> **Regra de performance:** filtre **colunas**, não tabelas inteiras. `FILTER ( ALL ( fVendas[Canal] ), … )` é muito mais leve que `FILTER ( fVendas, … )`.

---

## Módulo 10 — DAX avançado

### 10.1 Variáveis (VAR / RETURN)

Deixam o código legível e mais rápido (cada variável é calculada uma vez):

```dax
Status Meta =
VAR Realizado = [Faturamento]
VAR Alvo = [Meta]
VAR Pct = DIVIDE ( Realizado, Alvo )
RETURN
    SWITCH (
        TRUE (),
        ISBLANK ( Alvo ), BLANK (),
        Pct >= 1, "✅ Batida",
        Pct >= 0.9, "⚠️ Quase",
        "❌ Abaixo"
    )
```

### 10.2 Rankings e Top N

```dax
Ranking Produto =
IF (
    ISINSCOPE ( dProdutos[Produto] ),
    RANKX ( ALLSELECTED ( dProdutos[Produto] ), [Faturamento], , DESC, DENSE )
)

Faturamento Top 5 Produtos =
CALCULATE (
    [Faturamento],
    TOPN ( 5, ALL ( dProdutos[Produto] ), [Faturamento], DESC )
)
```

### 10.3 Análise de clientes

```dax
Novos Clientes =
VAR ClientesPeriodo = VALUES ( fVendas[ID_Cliente] )
VAR InicioPeriodo = MIN ( dCalendario[Data] )
RETURN
    COUNTROWS (
        FILTER (
            ClientesPeriodo,
            CALCULATE ( MIN ( fVendas[Data] ), REMOVEFILTERS ( dCalendario ) ) >= InicioPeriodo
        )
    )

Clientes Recorrentes = [Clientes Ativos] - [Novos Clientes]

Faturamento por Cliente = DIVIDE ( [Faturamento], [Clientes Ativos] )
```

### 10.4 Curva ABC (Pareto)

```dax
% Acumulado Produto =
VAR FatProduto = [Faturamento]
VAR Total = CALCULATE ( [Faturamento], ALLSELECTED ( dProdutos[Produto] ) )
VAR Acumulado =
    SUMX (
        FILTER (
            ALLSELECTED ( dProdutos[Produto] ),
            [Faturamento] >= FatProduto
        ),
        [Faturamento]
    )
RETURN
    DIVIDE ( Acumulado, Total )

Classe ABC =
VAR P = [% Acumulado Produto]
RETURN
    IF ( ISBLANK ( [Faturamento] ), BLANK (), IF ( P <= 0.8, "A", IF ( P <= 0.95, "B", "C" ) ) )
```

Visual: gráfico de linha e colunas — colunas = Faturamento por produto (ordem decrescente), linha = % Acumulado.

### 10.5 Medidas dinâmicas com parâmetros

**Parâmetro de campos** (Modelagem → Novo parâmetro → Campos): um seletor que troca a medida ou a dimensão de um gráfico (Faturamento / Lucro / Qtd; por Produto / Vendedor / Região).

**Parâmetro numérico** ("E se?"): Modelagem → Novo parâmetro → Intervalo numérico, ex.: `Reajuste %` de 0 a 30%:

```dax
Faturamento Simulado = [Faturamento] * ( 1 + [Valor de Reajuste %] )
```

### 10.6 Tabelas virtuais e funções de tabela

`SUMMARIZE`, `SUMMARIZECOLUMNS`, `ADDCOLUMNS`, `SELECTCOLUMNS`, `GENERATESERIES`, `CROSSJOIN`, `UNION`, `EXCEPT`, `INTERSECT`, `TREATAS`. Teste tabelas no **Modo de exibição DAX** com `EVALUATE`:

```dax
EVALUATE
TOPN (
    10,
    SUMMARIZECOLUMNS ( dClientes[Nome], "Faturamento", [Faturamento] ),
    [Faturamento], DESC
)
```

### 10.7 Grupos de cálculo (Calculation Groups)

Para não criar "LY", "YTD", "MoM" para cada medida: Modelo → Grupo de cálculo `Período` com itens:

```dax
-- Item "Atual"
SELECTEDMEASURE ()
-- Item "Ano Anterior"
CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( dCalendario[Data] ) )
-- Item "YTD"
CALCULATE ( SELECTEDMEASURE (), DATESYTD ( dCalendario[Data] ) )
```

Uma segmentação com o grupo de cálculo aplica o período a **qualquer** medida.

---

## Módulo 11 — Design de dashboards e storytelling

### 11.1 Princípios

1. **Comece pela pergunta**, não pelo gráfico. Cada página responde a uma pergunta de negócio.
2. **Hierarquia visual (padrão Z/F):** KPIs no topo à esquerda, tendência no meio, detalhes embaixo/à direita.
3. **Menos é mais:** no máximo 6–8 visuais por página. Remova bordas, linhas de grade e títulos de eixo redundantes.
4. **Cor com significado:** uma cor principal, uma de destaque, verde/vermelho só para bom/ruim.
5. **Consistência:** mesmo tamanho de fonte, mesmos espaçamentos, alinhamento (Formatar → Alinhar/Distribuir).
6. **Contexto nos números:** sempre comparar com meta, ano anterior ou média.

### 11.2 Recursos de design

- **Tema** (Exibir → Temas → Personalizar ou importar um JSON) — use o `material-apoio/tema_curso.json`.
- **Fundo da página** com imagem criada no PowerPoint/Figma/Canva (layout com caixas e logo) — exporte em PNG 1280×720 e defina em Formatar página → Plano de fundo da tela, transparência 0%.
- **Botões, Indicadores (Bookmarks) e Seletor:** navegação entre páginas, alternar entre gráfico e tabela, "limpar filtros".
- **Navegador de páginas** (Inserir → Botões → Navegador).
- **Dicas de ferramenta (tooltips) de página**, **ícones** em formatação condicional, **rótulos de dados** em vez de eixos.
- **Layout mobile** (Exibir → Layout móvel).
- **Narrativa inteligente** e **Perguntas e Respostas (Q&A)** / **Copilot** (se disponível na licença).

### 11.3 Projeto — Relatório TechMais (4 páginas)

| Página | Pergunta | Visuais |
|---|---|---|
| **Visão Geral** | Como estamos? | 5 cartões (Faturamento, Lucro, Margem, Ticket, Var % YoY), linhas mensais × LY, barras por Categoria, rosca por Canal, segmentações Ano/Região |
| **Metas** | O time está batendo meta? | Linha e colunas Realizado × Meta por mês, matriz Vendedor × Mês com `Status Meta`, medidor de Atingimento |
| **Produtos** | O que vende e o que dá lucro? | Curva ABC, dispersão Faturamento × Margem por produto, Top 5 com ranking, página de detalhamento (drill through) por produto |
| **Clientes** | Quem compra? | Mapa por UF, barras por Segmento e Faixa Etária, Novos × Recorrentes, tabela Top 10 clientes |

---

## Módulo 12 — Publicação, compartilhamento, segurança e performance

### 12.1 Publicar

Página Inicial → **Publicar** → escolha o **workspace**. No Serviço:

- **Relatório** (o `.pbix` publicado) e **Modelo semântico** (os dados) aparecem separados.
- **Painel (Dashboard):** fixe visuais de vários relatórios numa tela (ícone de alfinete). Permite **alertas** de dados em cartões e medidores.
- **App:** empacota relatórios de um workspace para distribuir aos usuários finais — o jeito profissional de entregar.
- **Assinaturas:** receber o relatório por e-mail periodicamente.
- **Exportar** para PDF/PowerPoint; **Analisar no Excel**.
- **Publicar na Web:** link público e **sem segurança** — nunca use com dados da empresa.

### 12.2 Atualização agendada

Modelo semântico → Configurações → *Credenciais da fonte de dados* e *Atualização agendada* (até 8×/dia no Pro). Arquivo no OneDrive/SharePoint atualiza sem gateway; arquivo no seu PC ou banco local precisa do **Gateway de dados local**.

### 12.3 Segurança em nível de linha (RLS)

Cada vendedor vê só as próprias vendas:

1. Modelagem → **Gerenciar funções** → nova função `Vendedor`.
2. Na tabela `dVendedores` adicione a regra (os e-mails ficariam numa coluna `Email`):

   ```dax
   [Email] = USERPRINCIPALNAME ()
   ```

3. Teste em **Exibir como** → função `Vendedor`.
4. No Serviço: Modelo semântico → Segurança → adicione os usuários à função.

**RLS estática** (ex.: função "Sul" com `[Regiao] = "Sul"` em `dClientes`) é útil para gerentes regionais.

### 12.4 Performance

- **Analisador de desempenho** (Exibir): mostra o tempo de cada visual (consulta DAX × renderização).
- Modelo estrela, colunas com **baixa cardinalidade** (separe data e hora), remova colunas não usadas, prefira **medidas** a colunas calculadas, tipos numéricos inteiros para chaves.
- Evite `FILTER` em tabelas inteiras, `IFERROR` em medidas e bidirecional desnecessário.
- Ferramentas externas gratuitas: **DAX Studio** (consultas e métricas do VertiPaq), **Tabular Editor** (edição em massa, grupos de cálculo), **Bravo** (formatar DAX, criar calendário).
- **Atualização incremental** para fatos grandes (parâmetros `RangeStart`/`RangeEnd`).

### 12.5 Formatos modernos

- **PBIP / PBIR** (Projeto do Power BI): salva o relatório como pastas de texto — dá para versionar no Git.
- **Microsoft Fabric:** lakehouse, dataflows Gen2 e **Direct Lake** — o caminho do Power BI em empresas grandes.

---

# Projeto final e certificado

Entregue o relatório **TechMais** com as 4 páginas do Módulo 11, publicado num workspace (ou em PDF + `.pbix`), contendo:

- [ ] Power Query: base suja tratada e metas despivotadas
- [ ] Modelo estrela com dCalendario marcada e relacionamentos 1:\* de direção única
- [ ] Tabela `_Medidas` com pelo menos 15 medidas formatadas
- [ ] Inteligência de tempo (LY, YoY, YTD, média móvel)
- [ ] CALCULATE com ALL/ALLSELECTED (% do total)
- [ ] Ranking, Top N ou Curva ABC
- [ ] Meta × Realizado com status
- [ ] Tema aplicado, navegação por botões, indicadores e drill through
- [ ] RLS configurada e testada
- [ ] Analisador de desempenho sem visual acima de 1 segundo

A lista completa de medidas está em `material-apoio/Medidas_DAX_Projeto.md` para conferência.
