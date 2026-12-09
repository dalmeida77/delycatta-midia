---
title: "Medidas DAX do Projeto TechMais"
subtitle: "Todas as fórmulas do curso, prontas para copiar"
lang: pt-BR
---

Copie para a tabela `_Medidas` na ordem abaixo (as primeiras são usadas pelas seguintes). Colunas calculadas e tabelas estão indicadas no próprio código pelo nome da tabela.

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

```dax
Faixa de Preço = IF ( dProdutos[Preco_Lista] >= 1000, "Premium", "Acessível" )
```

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

```dax
Atingimento Meta % = DIVIDE ( [Faturamento], [Meta] )
```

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

```dax
Faturamento E-commerce =
CALCULATE ( [Faturamento], fVendas[Canal] = "E-commerce" )

Faturamento Corporativo 2025 =
CALCULATE ( [Faturamento], dClientes[Segmento] = "Corporativo", dCalendario[Ano] = 2025 )
```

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

```dax
Faturamento Simulado = [Faturamento] * ( 1 + [Valor de Reajuste %] )
```

```dax
-- Item "Atual"
SELECTEDMEASURE ()
-- Item "Ano Anterior"
CALCULATE ( SELECTEDMEASURE (), SAMEPERIODLASTYEAR ( dCalendario[Data] ) )
-- Item "YTD"
CALCULATE ( SELECTEDMEASURE (), DATESYTD ( dCalendario[Data] ) )
```

# Cola rápida de DAX

| Preciso de… | Use |
|---|---|
| Somar coluna | `SUM ( t[col] )` |
| Somar expressão linha a linha | `SUMX ( t, t[a] * t[b] )` |
| Contar linhas / distintos | `COUNTROWS ( t )` / `DISTINCTCOUNT ( t[col] )` |
| Dividir sem erro | `DIVIDE ( a, b )` |
| Mudar filtro | `CALCULATE ( [m], filtro )` |
| Ignorar filtro | `REMOVEFILTERS ( t )` / `ALL ( t )` |
| Respeitar só segmentações | `ALLSELECTED ( t[col] )` |
| Ano anterior | `SAMEPERIODLASTYEAR ( dCalendario[Data] )` |
| Acumulado no ano | `TOTALYTD ( [m], dCalendario[Data] )` |
| Deslocar período | `DATEADD ( dCalendario[Data], -1, MONTH )` |
| Valor do filtro atual | `SELECTEDVALUE ( t[col], "padrão" )` |
| Vários SE | `SWITCH ( TRUE (), cond1, r1, cond2, r2, senão )` |
| Ranking | `RANKX ( ALLSELECTED ( t[col] ), [m], , DESC, DENSE )` |
| Trazer da dimensão | `RELATED ( d[col] )` |
| Relacionamento inativo | `USERELATIONSHIP ( f[DataEntrega], dCalendario[Data] )` |
| Usuário logado (RLS) | `USERPRINCIPALNAME ()` |
