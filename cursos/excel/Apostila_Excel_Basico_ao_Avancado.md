---
title: "Excel do Básico ao Avançado"
subtitle: "Apostila oficial do curso — teoria, passo a passo e exercícios"
lang: pt-BR
---

# Como usar esta apostila

Este curso tem **14 módulos**, organizados em três níveis:

| Nível | Módulos | Você sai sabendo |
|---|---|---|
| Básico | 1 a 4 | Navegar, digitar, formatar, criar fórmulas e usar as funções essenciais |
| Intermediário | 5 a 9 | Funções lógicas, de texto, data e procura; Tabelas, Tabela Dinâmica e gráficos |
| Avançado | 10 a 14 | Matriz dinâmica, validação, dashboard, matemática financeira, Power Query, macros e automação |

Material que acompanha:

- `planilhas/Curso_Excel_Exercicios.xlsx` — caderno de exercícios (uma aba por módulo, células verdes para responder).
- `planilhas/Curso_Excel_Gabarito.xlsx` — mesmo arquivo com todas as fórmulas resolvidas.
- `material-apoio/` — guia de atalhos, dicionário de funções PT↔EN e checklist de erros comuns.

> **Versão do Excel.** Tudo funciona no Excel 2016 em diante, exceto onde está marcado **[365]** (Microsoft 365 / Excel 2021 ou mais novo). Os nomes das funções estão em português, com o nome em inglês entre parênteses — útil para quem usa o Excel em inglês ou pesquisa na internet.

> **Separador de argumentos.** No Excel em português o separador é **ponto e vírgula** (`;`). Em inglês é vírgula (`,`).

---

# NÍVEL BÁSICO

## Módulo 1 — Conhecendo o Excel

### 1.1 A tela

- **Faixa de opções (Ribbon):** guias Página Inicial, Inserir, Layout da Página, Fórmulas, Dados, Revisão, Exibir.
- **Caixa de nome:** mostra o endereço da célula ativa (ex.: `B3`). Também serve para ir direto a uma célula: digite `Z500` e Enter.
- **Barra de fórmulas:** mostra o conteúdo *real* da célula (a fórmula), não o resultado.
- **Pasta de trabalho** = o arquivo. **Planilha** = cada aba. **Célula** = encontro de coluna (letra) com linha (número).
- **Intervalo:** conjunto de células, escrito `A1:D10` (de A1 até D10).

### 1.2 Navegação rápida

| Ação | Atalho |
|---|---|
| Ir para o fim dos dados na direção | `Ctrl + Seta` |
| Selecionar até o fim dos dados | `Ctrl + Shift + Seta` |
| Ir para A1 | `Ctrl + Home` |
| Próxima / anterior aba | `Ctrl + PgDn` / `Ctrl + PgUp` |
| Selecionar o bloco de dados inteiro | `Ctrl + A` (cuidado: `Ctrl + T` cria uma Tabela — Módulo 8) |

### 1.3 Tipos de dados

1. **Texto** — alinha à esquerda por padrão.
2. **Número** — alinha à direita. Datas e horas *também são números* (a data 01/01/1900 é o número 1).
3. **Fórmula** — sempre começa com `=`.

> **Dica de ouro:** se um número ficou alinhado à esquerda, provavelmente o Excel o entendeu como texto e ele não entrará nas somas. Resolvemos isso no Módulo 6.

### 1.4 Salvar e formatos

- `.xlsx` — padrão. `.xlsm` — com macros. `.csv` — texto simples, perde formatação e fórmulas. `.pdf` — para enviar relatórios.
- Ative o **Salvamento Automático** se usar OneDrive/SharePoint.

**Exercício:** abra `Curso_Excel_Exercicios.xlsx`, aba *Capa*, clique nos links e navegue por todas as abas usando apenas o teclado.

---

## Módulo 2 — Digitação, formatação e primeiras fórmulas

### 2.1 Editar células

- `F2` edita a célula. `Esc` cancela. `Delete` apaga o conteúdo (não a formatação).
- `Alt + Enter` quebra linha dentro da célula.
- **Alça de preenchimento** (quadradinho no canto da seleção): arraste para copiar ou criar sequências (1, 2, 3…; jan, fev…; segunda, terça…). Duplo clique nela preenche até o fim dos dados vizinhos.
- **Preenchimento Relâmpago** (`Ctrl + E`): digite o padrão em uma ou duas linhas e o Excel completa o resto.

### 2.2 Formatação

- **Número:** Moeda, Contábil, Porcentagem, Data. `Ctrl + 1` abre a janela *Formatar Células* — o atalho mais útil do Excel.
- **Formato personalizado:** `"R$" #.##0,00` · `0,0%` · `dd/mm/aaaa` · `[Vermelho]-#.##0;#.##0`.
- **Alinhamento:** prefira *Centralizar seleção* a *Mesclar células* (mesclar atrapalha ordenar, filtrar e copiar).
- **Pincel de formatação:** copia só o formato. Duplo clique mantém o pincel ativo.
- **Estilos de célula** e **Temas** deixam tudo padronizado em segundos.

### 2.3 Operadores e ordem de cálculo

| Operador | Significado | Exemplo |
|---|---|---|
| `+ - * /` | soma, subtração, multiplicação, divisão | `=B2*C2` |
| `^` | potência | `=2^3` → 8 |
| `%` | porcentagem | `=100*10%` → 10 |
| `&` | junta textos | `=A2&" "&B2` |
| `= <> > < >= <=` | comparação (resultado VERDADEIRO/FALSO) | `=B2>=7` |

A ordem é: parênteses → potência → multiplicação/divisão → soma/subtração. `=2+3*4` dá 14; `=(2+3)*4` dá 20.

### 2.4 Impressão

Layout da Página → *Área de impressão*, *Orientação*, *Imprimir títulos* (repete o cabeçalho em todas as páginas) e *Ajustar para 1 página de largura*.

### 2.5 Congelar painéis

Exibir → Congelar Painéis → *Congelar painéis* congela tudo acima e à esquerda da célula selecionada.

**Exercício (aba M01_Basico):** lista de compras — calcule o total de cada item, o total geral e a sobra do orçamento. Formate tudo como moeda e congele o cabeçalho.

---

## Módulo 3 — Referências: relativa, absoluta e mista

Quando você copia `=B6*C6` para a linha de baixo, ela vira `=B7*C7`. Isso é **referência relativa**: ela "anda" junto.

Às vezes você precisa que uma célula **não ande** — por exemplo, uma taxa fixa em `B3`. Use o cifrão:

| Forma | Nome | Ao copiar… |
|---|---|---|
| `B3` | relativa | linha e coluna mudam |
| `$B$3` | absoluta | nada muda |
| `B$3` | mista | só a coluna muda (linha travada) |
| `$B3` | mista | só a linha muda (coluna travada) |

> **Atalho:** com o cursor na referência, aperte `F4` para alternar entre os 4 tipos.

### Referência a outras abas e arquivos

- Outra aba: `=Vendas!B2` ou `='Vendas 2025'!B2` (aspas simples se o nome tem espaço).
- Outro arquivo: `=[Orcamento.xlsx]Plan1!$B$2` — evite quando puder: se o arquivo mudar de pasta, o vínculo quebra.

### Nomes definidos

Selecione `B3` → na Caixa de nome digite `Taxa` → Enter. Agora a fórmula pode ser `=B6*Taxa`. Gerencie em Fórmulas → Gerenciador de Nomes (`Ctrl + F3`).

**Exercício (aba M03_Referencias):** calcule a comissão dos vendedores com `$B$3` e monte uma tabuada inteira com **uma única fórmula** de referência mista: `=$A16*B$15`.

---

## Módulo 4 — Funções essenciais

Uma função é uma fórmula pronta: `=NOME(argumento1; argumento2; …)`.

| Função (PT) | Inglês | O que faz | Exemplo |
|---|---|---|---|
| SOMA | SUM | soma | `=SOMA(D4:D11)` |
| MÉDIA | AVERAGE | média aritmética (ignora vazias) | `=MÉDIA(B4:E4)` |
| MÁXIMO / MÍNIMO | MAX / MIN | maior / menor | `=MÁXIMO(B4:E4)` |
| CONT.NÚM | COUNT | conta células com números | `=CONT.NÚM(B4:E23)` |
| CONT.VALORES | COUNTA | conta células não vazias | `=CONT.VALORES(A4:A23)` |
| CONTAR.VAZIO | COUNTBLANK | conta vazias | `=CONTAR.VAZIO(B4:E23)` |
| ARRED | ROUND | arredonda | `=ARRED(7,456;1)` → 7,5 |
| ARREDONDAR.PARA.CIMA / BAIXO | ROUNDUP / ROUNDDOWN | sempre para cima/baixo | |
| MAIOR / MENOR | LARGE / SMALL | k-ésimo maior/menor | `=MAIOR(F4:F23;3)` → 3º maior |
| HOJE / AGORA | TODAY / NOW | data / data e hora atuais | `=HOJE()` |

- **AutoSoma:** `Alt + =` insere `=SOMA()` com o intervalo sugerido.
- **Barra de status:** selecione números e veja soma, média e contagem lá embaixo sem fórmula nenhuma.
- **Célula vazia ≠ zero.** `MÉDIA` ignora vazias, mas conta zeros. Aluno que faltou na prova (vazio) e aluno que tirou zero têm médias diferentes!

**Exercício (aba M04_Funcoes):** boletim de 20 alunos — médias arredondadas, maior e menor nota, e um resumo da turma.

---

# NÍVEL INTERMEDIÁRIO

## Módulo 5 — Funções lógicas e condicionais

### 5.1 SE (IF)

`=SE(teste_lógico; valor_se_verdadeiro; valor_se_falso)`

```
=SE(B4>=7;"Aprovado";"Reprovado")
```

**SE aninhado** (um SE dentro do outro):

```
=SE(B4>=7;"Aprovado";SE(B4>=5;"Recuperação";"Reprovado"))
```

### 5.2 E, OU, NÃO

- `=E(B4>=7;C4>=75%)` → VERDADEIRO só se **todas** as condições forem verdadeiras.
- `=OU(UF="SP";UF="RJ")` → VERDADEIRO se **qualquer uma** for.
- Combinadas com SE: `=SE(E(B4>=7;C4>=75%);"Sim";"Não")`.

### 5.3 SES (IFS) — Excel 2019+

Substitui SEs aninhados, testando em ordem:

```
=SES(B4>=9;"A";B4>=7;"B";B4>=5;"C";VERDADEIRO;"D")
```

O último par `VERDADEIRO;"D"` funciona como "senão".

### 5.4 SEERRO (IFERROR)

`=SEERRO(fórmula; o_que_mostrar_se_der_erro)` → `=SEERRO(C4/B4;0)`.

Use com moderação: esconder erros também esconde problemas reais.

### 5.5 Funções condicionais de agregação

| Função | Uso |
|---|---|
| CONT.SE (COUNTIF) | `=CONT.SE(D4:D18;"Aprovado")` |
| CONT.SES (COUNTIFS) | `=CONT.SES(B4:B18;">=7";C4:C18;">=0,75")` |
| SOMASE (SUMIF) | `=SOMASE(Categoria;"Áudio";Faturamento)` |
| SOMASES (SUMIFS) | `=SOMASES(Faturamento;Categoria;"Áudio";Ano;2025)` |
| MÉDIASE / MÉDIASES | média com critério |
| MÁXIMOSES / MÍNIMOSES | maior/menor com critério (2019+) |

**Critérios úteis:** `">=7"`, `"<>Cancelado"`, `"*notebook*"` (contém), `">"&H2` (comparar com outra célula), `""` (vazias).

> **Atenção à ordem:** em SOMASE o intervalo da soma vem **por último**; em SOMASES vem **primeiro**. Prefira sempre SOMASES — serve para 1 ou para vários critérios.

**Exercício (aba M05_Logicas).**

---

## Módulo 6 — Funções de texto e de data

### 6.1 Texto

| Função | Inglês | Exemplo | Resultado |
|---|---|---|---|
| ARRUMAR | TRIM | `=ARRUMAR("  ana   silva ")` | `ana silva` |
| MAIÚSCULA / MINÚSCULA | UPPER / LOWER | `=MAIÚSCULA("sp")` | `SP` |
| PRI.MAIÚSCULA | PROPER | `=PRI.MAIÚSCULA("ana silva")` | `Ana Silva` |
| ESQUERDA / DIREITA | LEFT / RIGHT | `=ESQUERDA("P001";1)` | `P` |
| EXT.TEXTO | MID | `=EXT.TEXTO("12345678900";4;3)` | `456` |
| NÚM.CARACT | LEN | `=NÚM.CARACT("Excel")` | 5 |
| LOCALIZAR / PROCURAR | SEARCH / FIND | posição de um texto (PROCURAR diferencia maiúsculas) | |
| SUBSTITUIR | SUBSTITUTE | `=SUBSTITUIR("a b";" ";".")` | `a.b` |
| CONCAT / & | CONCAT | `=A2&" - "&B2` | |
| UNIRTEXTO | TEXTJOIN | `=UNIRTEXTO(", ";VERDADEIRO;A2:A10)` | lista separada por vírgula |
| TEXTO | TEXT | `=TEXTO(B2;"dd/mm/aaaa")` | data como texto |
| VALOR | VALUE | `=VALOR("123")` | número 123 |
| DIVIDIRTEXTO **[365]** | TEXTSPLIT | `=DIVIDIRTEXTO("a;b;c";";")` | 3 colunas |

**Pegar o primeiro nome:** `=ESQUERDA(A2;LOCALIZAR(" ";A2)-1)`

**Ferramentas sem fórmula:** Dados → *Texto para Colunas*; `Ctrl + E` (Preenchimento Relâmpago); `Ctrl + U` (Localizar e Substituir).

**Número que virou texto:** selecione a coluna → Dados → Texto para Colunas → Concluir. Ou `=VALOR(A2)`, ou multiplique por 1.

### 6.2 Datas e horas

Datas são números (dias desde 1900); horas são frações do dia (12:00 = 0,5). Por isso dá para subtrair datas.

| Função | Uso |
|---|---|
| HOJE() / AGORA() | data atual / data e hora |
| DIA, MÊS, ANO | extraem partes: `=ANO(B2)` |
| DATA(ano;mês;dia) | monta uma data |
| DATADIF(início;fim;"y"/"m"/"d") | diferença em anos/meses/dias — idade: `=DATADIF(B2;HOJE();"y")` |
| DIATRABALHOTOTAL (NETWORKDAYS) | dias úteis entre duas datas (aceita lista de feriados) |
| DIATRABALHO (WORKDAY) | data após N dias úteis |
| FIMMÊS (EOMONTH) | último dia do mês: `=FIMMÊS(B2;0)` |
| DATAM (EDATE) | soma meses: vencimento em 3 meses `=DATAM(B2;3)` |
| DIA.DA.SEMANA (WEEKDAY) | 1 = domingo … 7 = sábado |
| NÚMSEMANA (WEEKNUM) | semana do ano |

**Horas acima de 24h:** formato personalizado `[h]:mm`.

**Exercício (aba M06_Texto_Datas):** limpe um cadastro de clientes, extraia primeiro nome, calcule idade, formate CPF e gere e-mails.

---

## Módulo 7 — Funções de procura

### 7.1 PROCV (VLOOKUP)

`=PROCV(valor_procurado; tabela; nº_da_coluna; FALSO)`

```
=PROCV(H4;$A$4:$E$18;2;FALSO)
```

- **Sempre** use `FALSO` (correspondência exata), a não ser em faixas (tabela de comissão, IR).
- Só procura para a **direita** da 1ª coluna.
- Tranque a tabela com `$`.
- Erro `#N/D` = não encontrou → trate com `SEERRO`.

**PROCV aproximado (faixas):** tabela com limites em ordem crescente, último argumento `VERDADEIRO`. Ex.: faixas de comissão 0 → 2%, 10.000 → 3%, 50.000 → 5%.

### 7.2 PROCX (XLOOKUP) **[365/2021]**

`=PROCX(valor; coluna_procura; coluna_retorno; [se_não_encontrar]; [modo])`

```
=PROCX(H4;A4:A18;E4:E18;"Não encontrado")
```

Vantagens: procura para qualquer lado, não conta colunas, já tem o "se não encontrar", procura de baixo para cima (último registro) com modo `-1`, retorna várias colunas de uma vez.

### 7.3 ÍNDICE + CORRESP (INDEX + MATCH)

Funciona em qualquer versão e para qualquer direção:

```
=ÍNDICE(C4:C18; CORRESP(H4; A4:A18; 0))
```

- `CORRESP` acha a **posição** (linha) do valor.
- `ÍNDICE` devolve o que está naquela posição.
- **Procura bidimensional:** `=ÍNDICE(dados; CORRESP(linha;...;0); CORRESP(coluna;...;0))`.

### 7.4 Outras

- **PROCH (HLOOKUP)** — igual ao PROCV, mas na horizontal.
- **ESCOLHER (CHOOSE)** — `=ESCOLHER(2;"A";"B";"C")` → B.
- **INDIRETO (INDIRECT)** — monta uma referência a partir de texto (útil para listas dependentes).

**Exercício (aba M07_Procura).**

---

## Módulo 8 — Tabelas, classificação e filtros

### 8.1 Base de dados bem feita (regra de ouro)

1. Uma linha de cabeçalho, sem células mescladas.
2. Cada coluna = um tipo de informação. Cada linha = um registro.
3. Sem linhas/colunas em branco no meio, sem subtotais no meio.
4. Datas como data, números como número.

### 8.2 Formatar como Tabela (`Ctrl + Alt + T` ou `Ctrl + T`)

Vantagens:

- Cresce sozinha quando você adiciona linhas — fórmulas, gráficos e tabelas dinâmicas acompanham.
- Fórmulas viram **referências estruturadas**, legíveis: `=SOMASES(tbVendas[Faturamento];tbVendas[Categoria];"Áudio")`.
- Linha de totais, segmentação de dados e filtros prontos.
- **Renomeie** a tabela (Design da Tabela → Nome) — ex.: `tbVendas`.

### 8.3 Classificar e filtrar

- Classificação personalizada com vários níveis (Região → Vendedor → Faturamento decrescente).
- Filtros de texto, número, data (ex.: "Este mês"), por cor.
- **Filtro avançado** (Dados → Avançado): critérios complexos e cópia para outro local.
- **Remover duplicatas** (Dados → Remover Duplicatas) — faça uma cópia antes!
- **SUBTOTAL(9;…)** / **AGREGAR** — somam só o que está visível após filtro.

**Exercício (aba M08_BaseVendas):** 2.000 vendas reais de exemplo. (1) Filtre só "E-commerce" em 2025; (2) classifique por faturamento decrescente; (3) ative a Linha de Totais; (4) na aba *M08_Resumo*, calcule faturamento, lucro e margem por categoria com SOMASES.

---

## Módulo 9 — Tabela Dinâmica e Gráficos

### 9.1 Tabela Dinâmica (Pivot Table)

Clique na base → Inserir → Tabela Dinâmica → Nova planilha.

Quatro áreas:

| Área | Coloque aqui | Exemplo |
|---|---|---|
| Linhas | o que vira linha | Vendedor |
| Colunas | o que vira coluna | Ano |
| Valores | o que será somado/contado | Faturamento |
| Filtros | filtro geral do relatório | Canal |

Recursos importantes:

- **Configurações do campo de valor:** Soma, Contagem, Média, Máx; *Mostrar valores como* → % do total geral, % da linha, diferença do mês anterior, ranking.
- **Agrupar** datas por mês/trimestre/ano; agrupar números em faixas (idade 18–25, 26–35…).
- **Campo calculado:** Analisar → Campos, Itens e Conjuntos → ex.: `Margem = Lucro / Faturamento`.
- **Segmentação de dados** e **Linha do tempo:** filtros visuais com botões. Conecte uma segmentação a várias tabelas dinâmicas (Conexões de Relatório).
- **Atualizar:** botão direito → Atualizar (ou `Alt + F5`; *Atualizar Tudo* = `Ctrl + Alt + F5`).
- **INFODADOSTABELADINÂMICA (GETPIVOTDATA):** fórmula que puxa um valor da dinâmica.
- **Mostrar páginas do filtro do relatório:** cria uma aba por vendedor automaticamente.

### 9.2 Gráficos — qual usar?

| Objetivo | Gráfico |
|---|---|
| Comparar categorias | Colunas ou barras (barras se os nomes forem longos) |
| Evolução no tempo | Linhas |
| Parte de um todo (até 5 fatias) | Pizza/rosca — melhor ainda: barra 100% |
| Relação entre duas medidas | Dispersão |
| Meta x realizado | Colunas + linha (gráfico de combinação) |
| Composição de um resultado | Cascata |
| Pequeno gráfico dentro da célula | Minigráficos (Sparklines) |

**Boas práticas:** título que diz a conclusão ("Áudio cresceu 18% em 2025"), menos linhas de grade, rótulos de dados no lugar do eixo, cores com propósito (destaque só o que importa), eixo de colunas começando no zero.

**Gráfico Dinâmico:** Inserir → Gráfico Dinâmico — já nasce ligado à Tabela Dinâmica e às segmentações.

**Exercício:** a partir de `tbVendas`, crie dinâmicas de faturamento por Vendedor × Ano, % por Canal e evolução mensal; insira gráficos e uma segmentação por Região.

---

# NÍVEL AVANÇADO

## Módulo 10 — Funções de matriz dinâmica **[365]**

Uma fórmula, vários resultados que "derramam" (spill) nas células vizinhas. Referência ao resultado inteiro: `A4#`.

| Função | Inglês | Exemplo |
|---|---|---|
| ÚNICO | UNIQUE | `=ÚNICO(tbVendas[Vendedor])` |
| CLASSIFICAR | SORT | `=CLASSIFICAR(intervalo;3;-1)` (coluna 3, decrescente) |
| CLASSIFICARPOR | SORTBY | ordena por outra coluna |
| FILTRO | FILTER | `=FILTRO(tbVendas;tbVendas[Canal]="Marketplace";"Nada")` |
| SEQUÊNCIA | SEQUENCE | `=SEQUÊNCIA(12)` → 1 a 12 |
| ESCOLHERCOLS / ESCOLHERLINS | CHOOSECOLS / CHOOSEROWS | escolhe colunas/linhas |
| EMPILHARV / EMPILHARH | VSTACK / HSTACK | junta tabelas de várias abas |
| LET | LET | dá nome a cálculos dentro da fórmula |
| LAMBDA | LAMBDA | cria sua própria função |

**Vários critérios no FILTRO:** E = multiplicar `*`; OU = somar `+`:

```
=FILTRO(tbVendas; (tbVendas[Canal]="E-commerce") * (tbVendas[Ano]=2025))
```

**LET deixa a fórmula legível:**

```
=LET(fat; SOMA(tbVendas[Faturamento]);
     luc; SOMA(tbVendas[Lucro]);
     luc / fat)
```

**LAMBDA** (Fórmulas → Gerenciador de Nomes → Novo, nome `MARGEM`, refere-se a `=LAMBDA(l;f;SEERRO(l/f;0))`) → depois use `=MARGEM(C4;B4)` em qualquer lugar da pasta.

Erro `#DESPEJAR!` (#SPILL!) = tem algo bloqueando as células onde o resultado iria cair.

**Exercício (aba M10_Dinamicas).**

---

## Módulo 11 — Validação de dados, formatação condicional e proteção

### 11.1 Validação de dados

Dados → Validação de Dados:

- **Lista suspensa:** origem `Aberto;Enviado;Entregue` ou um intervalo/coluna de Tabela.
- **Números/datas** dentro de limites, **comprimento** de texto (CPF = 11).
- **Personalizado:** fórmula — impedir duplicados: `=CONT.SE($A:$A;A4)=1`.
- **Mensagem de entrada** e **alerta de erro** personalizados.
- **Lista dependente** (Estado → Cidade): nomeie cada lista com o nome do estado e use `=INDIRETO(B4)` na validação da cidade.

### 11.2 Formatação condicional

Página Inicial → Formatação Condicional:

- Realçar regras (maior que, entre, texto que contém, duplicados, datas).
- Primeiros/últimos 10, acima da média.
- Barras de dados, escalas de cor, conjuntos de ícones (semáforo).
- **Com fórmula** (a mais poderosa): para pintar a **linha inteira** dos pedidos atrasados, selecione A4:F23 e use `=$F4="SIM"`. O `$` antes da coluna trava a coluna F para todas as colunas da linha.
- Gerenciar regras: ordem de prioridade e "Parar se verdadeiro".

### 11.3 Proteção

- **Proteger planilha** (Revisão): antes, desbloqueie as células que o usuário pode editar (`Ctrl + 1` → Proteção → desmarque *Bloqueada*).
- **Proteger pasta de trabalho:** impede criar/excluir/renomear abas.
- **Senha para abrir:** Arquivo → Informações → Proteger pasta de trabalho → Criptografar com senha.
- Ocultar fórmulas: `Ctrl + 1` → Proteção → *Oculta* + proteger planilha.

**Exercício (aba M11_Validacao).**

---

## Módulo 12 — Projeto: Dashboard de vendas

Passo a passo do dashboard da aba *M12_Dashboard*:

1. **Planeje:** quem vai usar? Que perguntas ele precisa responder em 5 segundos? (Quanto vendemos? Estamos lucrando? Quem vende mais? Por qual canal?)
2. **Base:** `tbVendas` formatada como Tabela.
3. **Seletor:** lista suspensa de ano em `C4`.
4. **KPIs (cartões):** faturamento, lucro, margem, nº de vendas e ticket médio, todos com `SOMASES`/`CONT.SES` filtrando pelo ano de `C4`.
5. **Tabelas de apoio** (vendedor e canal) com `SOMASES`.
6. **Gráficos:** barras por vendedor, pizza/rosca por canal, linhas por mês.
7. **Visual:** oculte as linhas de grade (Exibir), use 2–3 cores, alinhe tudo, deixe espaço em branco.
8. **Interatividade extra:** troque o seletor por Tabela Dinâmica + Segmentação conectada a vários gráficos dinâmicos.
9. **Entregue:** proteja a planilha, deixando editável só o seletor.

> Resolução completa na aba *M12_Dashboard* do arquivo de gabarito.

**Desafio:** adicione um cartão "variação vs. ano anterior" com seta ▲/▼ usando formato personalizado `▲ 0,0%;▼ 0,0%`.

---

## Módulo 13 — Matemática financeira e análise de hipóteses

### 13.1 Funções financeiras

Convenção: dinheiro que **sai** do seu bolso é negativo; que **entra** é positivo.

| Função | Inglês | Pergunta | Exemplo |
|---|---|---|---|
| PGTO | PMT | Qual a parcela? | `=PGTO(1,5%;48;-30000)` → R$ 881,25 |
| VF | FV | Quanto terei no futuro? | `=VF(0,8%;120;-500)` |
| VP | PV | Quanto vale hoje? | `=VP(2%;36;-900)` |
| TAXA | RATE | Qual o juro embutido? | `=TAXA(12;-110;1100)` → 2,92% a.m. |
| NPER | NPER | Quantas parcelas? | |
| VPL / XVPL | NPV / XNPV | valor presente líquido de um projeto | |
| TIR / XTIR | IRR / XIRR | taxa interna de retorno | |

Taxa mensal → anual equivalente: `=(1+taxa_mensal)^12-1`.

**Tabela de amortização (Price):** colunas Mês, Saldo inicial, Parcela (`PGTO`), Juros (`saldo × taxa`), Amortização (`parcela − juros`), Saldo final. Ou use `IPGTO` (juros) e `PPGTO` (amortização).

### 13.2 Teste de hipóteses (Dados → Teste de Hipóteses)

- **Atingir Meta:** "qual taxa faz a parcela ser R$ 800?".
- **Tabela de Dados:** simula vários cenários de uma vez (ex.: parcela para prazos 12–60 × taxas 1%–3%).
- **Gerenciador de Cenários:** otimista, realista, pessimista.
- **Solver** (suplemento): otimização com restrições (mix de produção, escala de equipe).
- **Planilha de Previsão** (Dados → Planilha de Previsão): projeta vendas futuras com sazonalidade.

**Exercício (aba M13_Financeiro).**

---

## Módulo 14 — Power Query, macros e automação

### 14.1 Power Query (Dados → Obter Dados)

O "robô de limpeza" do Excel: você ensina os passos uma vez e depois só clica em **Atualizar**.

- **Importar** de Excel, CSV, pasta (junta todos os arquivos de uma pasta!), web, banco de dados.
- **Transformar:** remover colunas/linhas, alterar tipo, dividir coluna por delimitador, substituir valores, preencher para baixo, **Mesclar consultas** (o "PROCV" do Power Query), **Acrescentar** (empilhar tabelas), **Desfazer Dinamização** (transformar meses em colunas em linhas), agrupar.
- **Carregar para:** Tabela ou apenas conexão / Modelo de Dados.

**Prática:** use `../powerbi/dados/base_suja_para_power_query.csv` — padronize as datas, limpe os nomes de produto, converta "R$ 1.234,00" em número, divida "vendedor/canal" em duas colunas e remova duplicatas. (O mesmo exercício é aprofundado no curso de Power BI — o Power Query é idêntico nos dois.)

### 14.2 Power Pivot e Modelo de Dados

Relacione várias tabelas (vendas, produtos, clientes) sem PROCV, crie **medidas DAX** (`Faturamento := SUM(fVendas[Valor])`) e use tudo numa Tabela Dinâmica. É a ponte natural para o Power BI.

### 14.3 Macros e VBA

1. Ative a guia **Desenvolvedor** (Arquivo → Opções → Personalizar Faixa de Opções).
2. **Gravar Macro**, execute as ações, **Parar Gravação**. Use *Referências Relativas* se a macro deve funcionar a partir de qualquer célula.
3. Salve como **.xlsm**.
4. `Alt + F11` abre o editor VBA. Exemplo — limpar e formatar um relatório:

```vba
Sub FormatarRelatorio()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    With ws.Range("A1").CurrentRegion
        .Rows(1).Font.Bold = True
        .Rows(1).Interior.Color = RGB(31, 78, 120)
        .Rows(1).Font.Color = vbWhite
        .Columns.AutoFit
        .Borders.LineStyle = xlContinuous
    End With
    MsgBox "Relatório formatado!", vbInformation
End Sub
```

Exemplo — criar uma aba por vendedor:

```vba
Sub AbaPorVendedor()
    Dim c As Range, nomes As New Collection, n As Variant
    On Error Resume Next
    For Each c In Sheets("M08_BaseVendas").Range("J2:J2001")
        nomes.Add c.Value, CStr(c.Value)
    Next c
    On Error GoTo 0
    For Each n In nomes
        Sheets.Add(After:=Sheets(Sheets.Count)).Name = Left(n, 31)
    Next n
End Sub
```

5. Atribua a macro a um botão: Inserir → Formas → botão direito → Atribuir Macro.

### 14.4 Automação moderna

- **Scripts do Office (Automatizar)** — gravador em TypeScript no Excel para a Web.
- **Power Automate** — dispara fluxos (ex.: e-mail quando uma linha nova entra na planilha do OneDrive).
- **Copilot / Analisar Dados** — perguntas em linguagem natural sobre a tabela (Microsoft 365).

---

# Encerramento e certificado

**Projeto de conclusão (para emitir certificado):** entregue uma pasta de trabalho com (1) base tratada no Power Query, (2) Tabela formatada, (3) ao menos 3 tabelas dinâmicas com segmentação, (4) dashboard com 5 KPIs e 3 gráficos, (5) uma macro com botão. Critérios de avaliação estão em `material-apoio/Checklist_Projeto_Final.md`.

**Próximo passo natural:** o curso de **Power BI do Básico ao Avançado** — você já domina Power Query e a lógica de medidas, que são a base dele.
