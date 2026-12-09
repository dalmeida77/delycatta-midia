---
title: "Guia Rápido de Excel"
subtitle: "Atalhos + Dicionário de funções PT ↔ EN + Erros comuns"
lang: pt-BR
---

# Atalhos indispensáveis

| Atalho | Ação |
|---|---|
| `Ctrl + 1` | Formatar células |
| `F2` | Editar célula |
| `F4` | Alternar `$` (na fórmula) / repetir última ação |
| `Ctrl + Seta` | Ir ao fim dos dados |
| `Ctrl + Shift + Seta` | Selecionar até o fim dos dados |
| `Ctrl + Espaço` / `Shift + Espaço` | Selecionar coluna / linha |
| `Ctrl + +` / `Ctrl + -` | Inserir / excluir linhas ou colunas |
| `Ctrl + T` | Formatar como Tabela |
| `Alt + =` | AutoSoma |
| `Ctrl + E` | Preenchimento Relâmpago |
| `Ctrl + D` / `Ctrl + R` | Copiar de cima / da esquerda |
| `Ctrl + ;` / `Ctrl + Shift + ;` | Inserir data / hora atual |
| `Ctrl + Shift + L` | Ligar/desligar filtro |
| `Alt + Enter` | Quebra de linha na célula |
| `Ctrl + Shift + $` / `%` | Formato moeda / porcentagem |
| `Ctrl + Alt + V` | Colar especial (valores, transpor…) |
| `Ctrl + PgDn` / `PgUp` | Próxima / anterior aba |
| `Ctrl + F3` | Gerenciador de nomes |
| `Ctrl + ´` (crase) | Mostrar fórmulas em vez de resultados |
| `F9` (dentro da fórmula, com trecho selecionado) | Avalia só aquele trecho |
| `Alt + F5` / `Ctrl + Alt + F5` | Atualizar dinâmica / Atualizar tudo |
| `Alt + F11` | Editor VBA |
| `Alt` (soltar) | Mostra as letras de atalho da faixa de opções |

# Dicionário de funções (Português → Inglês)

| Português | Inglês | Categoria |
|---|---|---|
| SOMA | SUM | Matemática |
| SOMASE / SOMASES | SUMIF / SUMIFS | Matemática |
| SOMARPRODUTO | SUMPRODUCT | Matemática |
| ARRED | ROUND | Matemática |
| MOD | MOD | Matemática |
| ALEATÓRIOENTRE | RANDBETWEEN | Matemática |
| SUBTOTAL / AGREGAR | SUBTOTAL / AGGREGATE | Matemática |
| MÉDIA / MÉDIASE / MÉDIASES | AVERAGE / AVERAGEIF / AVERAGEIFS | Estatística |
| MED / MODO | MEDIAN / MODE | Estatística |
| MÁXIMO / MÍNIMO | MAX / MIN | Estatística |
| MÁXIMOSES / MÍNIMOSES | MAXIFS / MINIFS | Estatística |
| MAIOR / MENOR | LARGE / SMALL | Estatística |
| ORDEM | RANK | Estatística |
| CONT.NÚM / CONT.VALORES | COUNT / COUNTA | Estatística |
| CONT.SE / CONT.SES | COUNTIF / COUNTIFS | Estatística |
| CONTAR.VAZIO | COUNTBLANK | Estatística |
| SE / SES | IF / IFS | Lógica |
| E / OU / NÃO | AND / OR / NOT | Lógica |
| SEERRO / SENÃODISP | IFERROR / IFNA | Lógica |
| PARÂMETRO | SWITCH | Lógica |
| PROCV / PROCH | VLOOKUP / HLOOKUP | Procura |
| PROCX | XLOOKUP | Procura |
| ÍNDICE / CORRESP | INDEX / MATCH | Procura |
| CORRESPX | XMATCH | Procura |
| DESLOC / INDIRETO | OFFSET / INDIRECT | Procura |
| ESCOLHER | CHOOSE | Procura |
| FILTRO / ÚNICO | FILTER / UNIQUE | Matriz dinâmica |
| CLASSIFICAR / CLASSIFICARPOR | SORT / SORTBY | Matriz dinâmica |
| SEQUÊNCIA | SEQUENCE | Matriz dinâmica |
| EMPILHARV / EMPILHARH | VSTACK / HSTACK | Matriz dinâmica |
| ESCOLHERCOLS / ESCOLHERLINS | CHOOSECOLS / CHOOSEROWS | Matriz dinâmica |
| LET / LAMBDA | LET / LAMBDA | Matriz dinâmica |
| ARRUMAR | TRIM | Texto |
| MAIÚSCULA / MINÚSCULA / PRI.MAIÚSCULA | UPPER / LOWER / PROPER | Texto |
| ESQUERDA / DIREITA / EXT.TEXTO | LEFT / RIGHT / MID | Texto |
| NÚM.CARACT | LEN | Texto |
| LOCALIZAR / PROCURAR | SEARCH / FIND | Texto |
| SUBSTITUIR / MUDAR | SUBSTITUTE / REPLACE | Texto |
| CONCAT / UNIRTEXTO | CONCAT / TEXTJOIN | Texto |
| TEXTO / VALOR | TEXT / VALUE | Texto |
| DIVIDIRTEXTO | TEXTSPLIT | Texto |
| HOJE / AGORA | TODAY / NOW | Data |
| DIA / MÊS / ANO | DAY / MONTH / YEAR | Data |
| DATA | DATE | Data |
| DATADIF | DATEDIF | Data |
| DATAM / FIMMÊS | EDATE / EOMONTH | Data |
| DIATRABALHO / DIATRABALHOTOTAL | WORKDAY / NETWORKDAYS | Data |
| DIA.DA.SEMANA / NÚMSEMANA | WEEKDAY / WEEKNUM | Data |
| PGTO / VP / VF / TAXA / NPER | PMT / PV / FV / RATE / NPER | Financeira |
| VPL / TIR / XTIR | NPV / IRR / XIRR | Financeira |
| INFODADOSTABELADINÂMICA | GETPIVOTDATA | Dinâmica |

# Erros comuns e como resolver

| Erro | Causa provável | Solução |
|---|---|---|
| `#####` | Coluna estreita (ou data negativa) | Aumente a coluna |
| `#DIV/0!` | Divisão por zero ou vazio | `=SEERRO(A/B;0)` ou `=SE(B=0;0;A/B)` |
| `#N/D` | PROCV/PROCX não encontrou | Confira espaços extras (ARRUMAR), número salvo como texto, use FALSO |
| `#NOME?` | Função escrita errado ou inexistente na sua versão | Confira o nome; texto sem aspas |
| `#VALOR!` | Tipo errado (texto numa conta) | Converta com VALOR; limpe a coluna |
| `#REF!` | Referência apagada | Desfaça (`Ctrl + Z`) ou refaça a fórmula |
| `#NÚM!` | Número inválido (ex.: TAXA sem solução) | Revise os argumentos |
| `#DESPEJAR!` | Matriz dinâmica bloqueada | Libere as células abaixo/à direita |
| Fórmula aparece como texto | Célula formatada como Texto | Formate como Geral, `F2` + Enter |
| Soma não bate | Números como texto | Dados → Texto para Colunas → Concluir |
| Fórmula não recalcula | Cálculo manual ligado | Fórmulas → Opções de Cálculo → Automático |
