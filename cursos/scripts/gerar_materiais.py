"""Gera as planilhas de exercícios do curso de Excel e as bases de dados do curso de Power BI.

Uso: python3 cursos/scripts/gerar_materiais.py
Os dados são fictícios e gerados com semente fixa (resultados sempre iguais),
então podem ser vendidos/distribuídos sem problema de direitos ou privacidade.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

random.seed(2027)
RAIZ = Path(__file__).resolve().parents[1]
EXCEL = RAIZ / "excel" / "planilhas"
PBI = RAIZ / "powerbi" / "dados"
EXCEL.mkdir(parents=True, exist_ok=True)
PBI.mkdir(parents=True, exist_ok=True)

AZUL = PatternFill("solid", fgColor="1F4E78")
VERDE = PatternFill("solid", fgColor="E2EFDA")
AMARELO = PatternFill("solid", fgColor="FFF2CC")
BRANCO_NEGRITO = Font(bold=True, color="FFFFFF")
FINA = Side(style="thin", color="BFBFBF")
BORDA = Border(left=FINA, right=FINA, top=FINA, bottom=FINA)

# ---------------------------------------------------------------- dados base
NOMES = ["Ana", "Bruno", "Carla", "Diego", "Elisa", "Fábio", "Gabriela", "Henrique", "Isabela", "João",
         "Larissa", "Marcos", "Natália", "Otávio", "Paula", "Rafael", "Sabrina", "Tiago", "Vanessa", "Wagner"]
SOBRENOMES = ["Silva", "Souza", "Oliveira", "Santos", "Lima", "Pereira", "Costa", "Almeida", "Ferreira", "Rocha"]
CIDADES = [("São Paulo", "SP", "Sudeste"), ("Rio de Janeiro", "RJ", "Sudeste"), ("Belo Horizonte", "MG", "Sudeste"),
           ("Curitiba", "PR", "Sul"), ("Porto Alegre", "RS", "Sul"), ("Florianópolis", "SC", "Sul"),
           ("Salvador", "BA", "Nordeste"), ("Recife", "PE", "Nordeste"), ("Fortaleza", "CE", "Nordeste"),
           ("Goiânia", "GO", "Centro-Oeste"), ("Brasília", "DF", "Centro-Oeste"), ("Manaus", "AM", "Norte"),
           ("Belém", "PA", "Norte")]
PRODUTOS = [
    # id, nome, categoria, custo, preco
    ("P001", "Notebook 14\"", "Informática", 2300, 3499),
    ("P002", "Mouse sem fio", "Informática", 35, 89),
    ("P003", "Teclado mecânico", "Informática", 140, 299),
    ("P004", "Monitor 24\"", "Informática", 620, 999),
    ("P005", "Headset", "Áudio", 90, 199),
    ("P006", "Caixa de som Bluetooth", "Áudio", 120, 259),
    ("P007", "Fone in-ear", "Áudio", 45, 119),
    ("P008", "Smartphone", "Telefonia", 1200, 1899),
    ("P009", "Capa de celular", "Telefonia", 8, 39),
    ("P010", "Carregador turbo", "Telefonia", 25, 79),
    ("P011", "Cadeira gamer", "Móveis", 480, 899),
    ("P012", "Mesa para escritório", "Móveis", 350, 649),
    ("P013", "Webcam Full HD", "Informática", 110, 229),
    ("P014", "Impressora multifuncional", "Informática", 520, 849),
    ("P015", "Smartwatch", "Telefonia", 310, 599),
]
VENDEDORES = [("V01", "Ana Souza"), ("V02", "Bruno Lima"), ("V03", "Carla Rocha"), ("V04", "Diego Costa"),
              ("V05", "Elisa Santos"), ("V06", "Fábio Almeida")]
CANAIS = ["Loja física", "E-commerce", "Marketplace"]
PAGAMENTOS = ["Pix", "Cartão de crédito", "Boleto", "Cartão de débito"]

clientes = []
for i in range(1, 301):
    cid, uf, reg = random.choice(CIDADES)
    nasc = date(1960, 1, 1) + timedelta(days=random.randint(0, 365 * 45))
    clientes.append({
        "ID_Cliente": f"C{i:04d}",
        "Nome": f"{random.choice(NOMES)} {random.choice(SOBRENOMES)}",
        "Sexo": random.choice(["F", "M"]),
        "Data_Nascimento": nasc.isoformat(),
        "Cidade": cid, "UF": uf, "Regiao": reg,
        "Segmento": random.choices(["Pessoa Física", "Pequena Empresa", "Corporativo"], [70, 20, 10])[0],
        "Data_Cadastro": (date(2023, 1, 1) + timedelta(days=random.randint(0, 900))).isoformat(),
    })

vendas = []
inicio = date(2024, 1, 1)
for i in range(1, 6001):
    d = inicio + timedelta(days=random.randint(0, 729))
    # sazonalidade: mais vendas em novembro/dezembro
    if d.month not in (11, 12) and random.random() < 0.12:  # sazonalidade de fim de ano
        d = date(d.year, random.choice([11, 12]), random.randint(1, 30))
    p = random.choices(PRODUTOS, weights=[6, 20, 10, 7, 12, 10, 14, 8, 25, 18, 4, 3, 8, 3, 6])[0]
    qtd = random.choices([1, 2, 3, 4, 5], [55, 25, 10, 6, 4])[0]
    desc = random.choices([0, 0.05, 0.10, 0.15], [60, 20, 15, 5])[0]
    v = random.choice(VENDEDORES)
    canal = random.choices(CANAIS, [40, 40, 20])[0]
    vendas.append({
        "ID_Venda": f"VD{i:05d}", "Data": d.isoformat(), "ID_Cliente": random.choice(clientes)["ID_Cliente"],
        "ID_Produto": p[0], "ID_Vendedor": v[0], "Canal": canal, "Pagamento": random.choice(PAGAMENTOS),
        "Quantidade": qtd, "Preco_Unitario": p[4], "Desconto": desc,
    })
vendas.sort(key=lambda r: (r["Data"], r["ID_Venda"]))

# ---------------------------------------------------------------- POWER BI (CSV)
def salvar_csv(nome, linhas, campos=None):
    campos = campos or list(linhas[0].keys())
    with open(PBI / nome, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, delimiter=";")
        w.writeheader()
        w.writerows(linhas)

salvar_csv("fVendas.csv", [{**r, "Desconto": str(r["Desconto"]).replace(".", ",")} for r in vendas])
salvar_csv("dClientes.csv", clientes)
salvar_csv("dProdutos.csv", [{"ID_Produto": p[0], "Produto": p[1], "Categoria": p[2],
                              "Custo_Unitario": p[3], "Preco_Lista": p[4]} for p in PRODUTOS])
salvar_csv("dVendedores.csv", [{"ID_Vendedor": v[0], "Vendedor": v[1],
                                "Equipe": "Equipe A" if int(v[0][1:]) <= 3 else "Equipe B"} for v in VENDEDORES])
metas = []
for ano in (2024, 2025):
    for mes in range(1, 13):
        for v in VENDEDORES:
            base = random.randint(90, 140) * 1000
            if mes in (11, 12):
                base = int(base * 1.3)
            metas.append({"Ano": ano, "Mes": mes, "ID_Vendedor": v[0], "Meta": base})
salvar_csv("fMetas.csv", metas)

# Base "suja" para treinar Power Query (tratamento de dados)
suja = []
for r in vendas[:400]:
    d = date.fromisoformat(r["Data"])
    fmt = random.choice(["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"])
    prod = next(p for p in PRODUTOS if p[0] == r["ID_Produto"])[1]
    nome = prod if random.random() > 0.2 else random.choice([prod.upper(), "  " + prod + " ", prod.lower()])
    suja.append({"data venda": d.strftime(fmt), "produto": nome, "qtd": r["Quantidade"] if random.random() > 0.03 else "",
                 "valor": f"R$ {r['Preco_Unitario']:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
                 "vendedor/canal": f"{dict(VENDEDORES)[r['ID_Vendedor']]} - {r['Canal']}"})
suja += random.sample(suja, 15)  # duplicadas
salvar_csv("base_suja_para_power_query.csv", suja)

# Planilha de metas em formato "largo" (para despivotar no Power Query)
wb = Workbook()
ws = wb.active
ws.title = "Metas_2025"
meses = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
ws.append(["Vendedor"] + meses)
for v in VENDEDORES:
    ws.append([v[1]] + [m["Meta"] for m in metas if m["ID_Vendedor"] == v[0] and m["Ano"] == 2025])
wb.save(PBI / "metas_formato_largo.xlsx")

# ---------------------------------------------------------------- EXCEL helpers
def cabecalho(ws, linha=1):
    for c in ws[linha]:
        if c.value is not None:
            c.fill, c.font, c.border = AZUL, BRANCO_NEGRITO, BORDA
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def largura(ws, larguras):
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def instrucoes(ws, texto, celula="A1"):
    ws[celula] = texto
    ws[celula].font = Font(bold=True, color="1F4E78", size=12)

def enunciado(ws, linhas, col="J", inicio=1):
    ws[f"{col}{inicio}"] = "EXERCÍCIOS"
    ws[f"{col}{inicio}"].font = Font(bold=True, size=12, color="C00000")
    for i, t in enumerate(linhas, inicio + 1):
        ws[f"{col}{i}"] = t
        ws[f"{col}{i}"].fill = AMARELO
    ws.column_dimensions[col].width = 95

PROD = {p[0]: p for p in PRODUTOS}
VEND = dict(VENDEDORES)
NOME_CLI = {c["ID_Cliente"]: c for c in clientes}


def construir_pasta(gabarito: bool):
    wb = Workbook()
    # ---- Capa
    ws = wb.active
    ws.title = "Capa"
    ws["B2"] = "CURSO EXCEL DO BÁSICO AO AVANÇADO"
    ws["B2"].font = Font(bold=True, size=20, color="1F4E78")
    ws["B3"] = "Caderno de exercícios" + (" — GABARITO" if gabarito else "")
    ws["B3"].font = Font(size=14, italic=True)
    roteiro = [
        ("M01_Basico", "Módulo 1-2: digitação, formatação, operações básicas"),
        ("M03_Referencias", "Módulo 3: referências relativas, absolutas ($) e mistas"),
        ("M04_Funcoes", "Módulo 4: SOMA, MÉDIA, MÁXIMO, MÍNIMO, CONT.VALORES, ARRED"),
        ("M05_Logicas", "Módulo 5: SE, E, OU, SES, SEERRO, SOMASES, CONT.SES"),
        ("M06_Texto_Datas", "Módulo 6: funções de texto e de data"),
        ("M07_Procura", "Módulo 7: PROCV, PROCX, ÍNDICE + CORRESP"),
        ("M08_BaseVendas", "Módulo 8-9: base para Tabelas, Tabela Dinâmica e Gráficos"),
        ("M10_Dinamicas", "Módulo 10: funções de matriz dinâmica (FILTRO, ÚNICO, CLASSIFICAR)"),
        ("M11_Validacao", "Módulo 11: validação de dados e formatação condicional"),
        ("M12_Dashboard", "Módulo 12: projeto final — dashboard de vendas"),
        ("M13_Financeiro", "Módulo 13: matemática financeira (PGTO, VP, VF, TAXA)"),
    ]
    ws["B5"], ws["C5"] = "Aba", "Conteúdo"
    cabecalho(ws, 5)
    for i, (a, t) in enumerate(roteiro, 6):
        ws[f"B{i}"], ws[f"C{i}"] = a, t
        ws[f"B{i}"].hyperlink = f"#'{a}'!A1"
        ws[f"B{i}"].font = Font(color="0563C1", underline="single")
    ws["B19"] = "Células AMARELAS = enunciados. Células VERDES = onde você deve digitar a resposta."
    largura(ws, [3, 20, 70])

    # ---- M01 Básico: lista de compras
    ws = wb.create_sheet("M01_Basico")
    instrucoes(ws, "Lista de compras do mês")
    ws.append([])
    ws.append(["Item", "Quantidade", "Preço unitário", "Total"])
    itens = [("Arroz 5kg", 2, 27.9), ("Feijão 1kg", 3, 8.5), ("Café 500g", 2, 18.9), ("Leite 1L", 12, 5.2),
             ("Açúcar 1kg", 2, 4.99), ("Óleo 900ml", 2, 7.8), ("Macarrão 500g", 4, 4.5), ("Sabão em pó", 1, 22.9)]
    for n, (it, q, p) in enumerate(itens, 4):
        ws.append([it, q, p, f"=B{n}*C{n}" if gabarito else None])
        ws[f"C{n}"].number_format = ws[f"D{n}"].number_format = '"R$" #,##0.00'
        if not gabarito:
            ws[f"D{n}"].fill = VERDE
    ws["C13"], ws["D13"] = "TOTAL", "=SUM(D4:D11)" if gabarito else None
    ws["C14"], ws["D14"] = "Orçamento", 250
    ws["C15"], ws["D15"] = "Sobra", "=D14-D13" if gabarito else None
    for c in ("D13", "D14", "D15"):
        ws[c].number_format = '"R$" #,##0.00'
    cabecalho(ws, 3)
    largura(ws, [20, 12, 16, 14])
    enunciado(ws, [
        "1) Na coluna D calcule o total de cada item (Quantidade × Preço).",
        "2) Em D13 some todos os totais.",
        "3) Em D15 calcule quanto sobra do orçamento (D14 − D13).",
        "4) Formate preços como moeda, aplique bordas e negrito no cabeçalho.",
        "5) Congele a linha 3 (Exibir > Congelar painéis).",
    ])

    # ---- M03 Referências: tabuada + comissão
    ws = wb.create_sheet("M03_Referencias")
    instrucoes(ws, "Referências absolutas e mistas")
    ws["A3"], ws["B3"] = "Taxa de comissão:", 0.05
    ws["B3"].number_format = "0%"
    ws["B3"].fill = AMARELO
    ws.append([])
    ws["A5"], ws["B5"], ws["C5"] = "Vendedor", "Vendas", "Comissão"
    for n, (vid, nome) in enumerate(VENDEDORES, 6):
        ws[f"A{n}"], ws[f"B{n}"] = nome, random.randint(40, 180) * 1000
        ws[f"C{n}"] = f"=B{n}*$B$3" if gabarito else None
        ws[f"B{n}"].number_format = ws[f"C{n}"].number_format = '"R$" #,##0.00'
    cabecalho(ws, 5)
    ws["A14"] = "Tabuada (use UMA fórmula com referência mista e arraste)"
    ws["A14"].font = Font(bold=True)
    for i in range(1, 11):
        ws.cell(15, i + 1, i).font = Font(bold=True)
        ws.cell(15 + i, 1, i).font = Font(bold=True)
        for j in range(1, 11):
            col = get_column_letter(j + 1)
            ws.cell(15 + i, j + 1, f"=$A{15 + i}*{col}$15" if gabarito else None)
    largura(ws, [18, 14, 14])
    enunciado(ws, [
        "1) Em C6 calcule a comissão usando a taxa de B3 com referência ABSOLUTA ($B$3) e arraste.",
        "2) Mude a taxa para 7% e veja todas as comissões mudarem.",
        "3) Em B16 escreva =$A16*B$15 e arraste para todo o quadro. Entenda por que funciona.",
    ], col="M")

    # ---- M04 Funções básicas: notas
    ws = wb.create_sheet("M04_Funcoes")
    instrucoes(ws, "Boletim escolar")
    ws.append([])
    ws.append(["Aluno", "Nota 1", "Nota 2", "Nota 3", "Nota 4", "Média", "Maior", "Menor"])
    for n in range(4, 24):
        notas = [round(random.uniform(3, 10), 1) for _ in range(4)]
        if n == 9:
            notas[2] = None  # falta
        ws.append([f"{random.choice(NOMES)} {random.choice(SOBRENOMES)}"] + notas +
                  ([f"=ROUND(AVERAGE(B{n}:E{n}),1)", f"=MAX(B{n}:E{n})", f"=MIN(B{n}:E{n})"] if gabarito else []))
    cabecalho(ws, 3)
    resumo = [("Média da turma", "=AVERAGE(F4:F23)"), ("Maior média", "=MAX(F4:F23)"),
              ("Menor média", "=MIN(F4:F23)"), ("Qtde de alunos", "=COUNTA(A4:A23)"),
              ("Qtde de notas lançadas", "=COUNT(B4:E23)"), ("Qtde de notas em branco", "=COUNTBLANK(B4:E23)")]
    for i, (r, f) in enumerate(resumo, 26):
        ws[f"A{i}"] = r
        ws[f"B{i}"] = f if gabarito else None
        ws[f"A{i}"].font = Font(bold=True)
    largura(ws, [22] + [10] * 7)
    enunciado(ws, [
        "1) Coluna F: média das 4 notas, arredondada para 1 casa (ARRED + MÉDIA).",
        "2) Colunas G e H: maior e menor nota de cada aluno.",
        "3) Preencha o resumo das linhas 26 a 31 (MÉDIA, MÁXIMO, MÍNIMO, CONT.VALORES, CONT.NÚM, CONTAR.VAZIO).",
        "4) Observe a linha 9: a nota em branco NÃO entra na média. Isso é diferente de nota zero!",
    ])

    # ---- M05 Lógicas
    ws = wb.create_sheet("M05_Logicas")
    instrucoes(ws, "Situação dos alunos e vendedores")
    ws.append([])
    ws.append(["Aluno", "Média", "Frequência", "Situação (SE)", "Aprovado direto? (E)", "Conceito (SES)"])
    for n in range(4, 19):
        m, fq = round(random.uniform(3, 10), 1), random.choice([0.6, 0.7, 0.75, 0.8, 0.9, 1.0])
        row = [f"{random.choice(NOMES)} {random.choice(SOBRENOMES)}", m, fq]
        if gabarito:
            row += [f'=IF(B{n}>=7,"Aprovado",IF(B{n}>=5,"Recuperação","Reprovado"))',
                    f'=IF(AND(B{n}>=7,C{n}>=0.75),"Sim","Não")',
                    f'=_xlfn.IFS(B{n}>=9,"A",B{n}>=7,"B",B{n}>=5,"C",TRUE,"D")']
        ws.append(row)
        ws[f"C{n}"].number_format = "0%"
    cabecalho(ws, 3)
    ws["A21"] = "Resumo"
    ws["A21"].font = Font(bold=True)
    res = [("Qtde aprovados", '=COUNTIF(D4:D18,"Aprovado")'),
           ("Qtde média ≥ 7 e frequência ≥ 75%", '=COUNTIFS(B4:B18,">=7",C4:C18,">=0.75")'),
           ("Média dos aprovados", '=AVERAGEIF(D4:D18,"Aprovado",B4:B18)'),
           ("Divisão segura: 10 / célula vazia", "=IFERROR(10/H1,\"Erro tratado\")")]
    for i, (r, f) in enumerate(res, 22):
        ws[f"A{i}"], ws[f"B{i}"] = r, f if gabarito else None
    largura(ws, [34, 10, 12, 18, 22, 16])
    enunciado(ws, [
        "1) Situação: média ≥ 7 Aprovado; ≥ 5 Recuperação; senão Reprovado (SE aninhado).",
        "2) Aprovado direto: Sim se média ≥ 7 E frequência ≥ 75% (SE + E).",
        "3) Conceito com SES: ≥9 A; ≥7 B; ≥5 C; senão D.",
        "4) Resumo: CONT.SE, CONT.SES, MÉDIASE e SEERRO.",
    ], col="H")

    # ---- M06 Texto e datas
    ws = wb.create_sheet("M06_Texto_Datas")
    instrucoes(ws, "Cadastro de clientes para limpar")
    ws.append([])
    ws.append(["Nome bagunçado", "Nascimento", "CPF (só números)", "Nome arrumado", "Primeiro nome",
               "Idade (anos)", "Mês de nascimento", "CPF formatado", "E-mail sugerido"])
    for n, c in enumerate(clientes[:20], 4):
        bag = random.choice([c["Nome"].upper(), "  " + c["Nome"].lower() + "  ", c["Nome"]])
        cpf = "".join(str(random.randint(0, 9)) for _ in range(11))
        ws.append([bag, date.fromisoformat(c["Data_Nascimento"]), cpf])
        ws[f"B{n}"].number_format = "dd/mm/yyyy"
        if gabarito:
            ws[f"D{n}"] = f"=PROPER(TRIM(A{n}))"
            ws[f"E{n}"] = f'=LEFT(D{n},FIND(" ",D{n})-1)'
            ws[f"F{n}"] = f'=DATEDIF(B{n},TODAY(),"y")'
            ws[f"G{n}"] = f'=TEXT(B{n},"mmmm")'
            ws[f"H{n}"] = (f'=LEFT(C{n},3)&"."&MID(C{n},4,3)&"."&MID(C{n},7,3)&"-"&RIGHT(C{n},2)')
            ws[f"I{n}"] = f'=LOWER(SUBSTITUTE(D{n}," ","."))&"@empresa.com.br"'
    cabecalho(ws, 3)
    largura(ws, [28, 13, 15, 24, 14, 12, 16, 18, 34])
    enunciado(ws, [
        "1) D: ARRUMAR + PRI.MAIÚSCULA.   2) E: ESQUERDA + LOCALIZAR(\" \").",
        "3) F: DATADIF(B;HOJE();\"y\").   4) G: TEXTO(B;\"mmmm\").",
        "5) H: CPF no formato 000.000.000-00 (ESQUERDA, EXT.TEXTO, DIREITA e &).",
        "6) I: e-mail nome.sobrenome@empresa.com.br (MINÚSCULA + SUBSTITUIR).",
    ], col="K")

    # ---- M07 Procura
    ws = wb.create_sheet("M07_Procura")
    instrucoes(ws, "Tabela de produtos (consulta)")
    ws.append([])
    ws.append(["Código", "Produto", "Categoria", "Custo", "Preço"])
    for p in PRODUTOS:
        ws.append(list(p))
    cabecalho(ws, 3)
    ws["H3"], ws["I3"], ws["J3"], ws["K3"], ws["L3"] = "Pedido: código", "Produto (PROCV)", "Preço (PROCX)", "Categoria (ÍNDICE+CORRESP)", "Qtde"
    cabecalho(ws, 3)
    for i, cod in enumerate(["P004", "P009", "P011", "P002", "P099"], 4):
        ws[f"H{i}"] = cod
        ws[f"L{i}"] = random.randint(1, 5)
        if gabarito:
            ws[f"I{i}"] = f'=IFERROR(VLOOKUP(H{i},$A$4:$E$18,2,FALSE),"Não encontrado")'
            ws[f"J{i}"] = f'=_xlfn.XLOOKUP(H{i},$A$4:$A$18,$E$4:$E$18,0)'
            ws[f"K{i}"] = f'=IFERROR(INDEX($C$4:$C$18,MATCH(H{i},$A$4:$A$18,0)),"-")'
    largura(ws, [9, 26, 14, 10, 10, 2, 2, 14, 24, 14, 24, 8])
    ws["H11"] = "1) PROCV com correspondência exata (FALSO) e SEERRO para o código P099 inexistente."
    ws["H12"] = "2) PROCX: procura à esquerda/direita sem contar colunas. 3) ÍNDICE+CORRESP: o clássico que funciona em qualquer versão."
    ws["H11"].fill = ws["H12"].fill = AMARELO

    # ---- M08 Base de vendas (2000 linhas) como Tabela
    ws = wb.create_sheet("M08_BaseVendas")
    cab = ["ID_Venda", "Data", "Ano", "Mês", "Cliente", "UF", "Região", "Produto", "Categoria", "Vendedor",
           "Canal", "Pagamento", "Qtd", "Preço", "Desconto", "Faturamento", "Custo", "Lucro"]
    ws.append(cab)
    amostra = sorted(random.sample(vendas, 2000), key=lambda r: (r["Data"], r["ID_Venda"]))
    for n, r in enumerate(amostra, 2):
        p, c = PROD[r["ID_Produto"]], NOME_CLI[r["ID_Cliente"]]
        d = date.fromisoformat(r["Data"])
        fat = round(r["Quantidade"] * r["Preco_Unitario"] * (1 - r["Desconto"]), 2)
        custo = r["Quantidade"] * p[3]
        ws.append([r["ID_Venda"], d, d.year, d.month, c["Nome"], c["UF"], c["Regiao"], p[1], p[2], VEND[r["ID_Vendedor"]],
                   r["Canal"], r["Pagamento"], r["Quantidade"], r["Preco_Unitario"], r["Desconto"], fat, custo,
                   round(fat - custo, 2)])
        ws[f"B{n}"].number_format = "dd/mm/yyyy"
        ws[f"O{n}"].number_format = "0%"
        for col in "NPQR":
            ws[f"{col}{n}"].number_format = '"R$" #,##0.00'
    tab = Table(displayName="tbVendas", ref="A1:R2001")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    ws.freeze_panes = "A2"
    largura(ws, [10, 11, 6, 5, 20, 5, 12, 24, 12, 14, 13, 17, 5, 11, 9, 13, 11, 11])

    # ---- M08 resumos com fórmulas (gabarito) + gráfico
    ws = wb.create_sheet("M08_Resumo")
    instrucoes(ws, "Resumo por categoria e por mês (SOMASES na Tabela tbVendas)")
    ws["A3"], ws["B3"], ws["C3"], ws["D3"] = "Categoria", "Faturamento", "Lucro", "Margem"
    cats = sorted({p[2] for p in PRODUTOS})
    for i, c in enumerate(cats, 4):
        ws[f"A{i}"] = c
        if gabarito:
            ws[f"B{i}"] = f'=SUMIFS(tbVendas[Faturamento],tbVendas[Categoria],A{i})'
            ws[f"C{i}"] = f'=SUMIFS(tbVendas[Lucro],tbVendas[Categoria],A{i})'
            ws[f"D{i}"] = f"=IFERROR(C{i}/B{i},0)"
        ws[f"B{i}"].number_format = ws[f"C{i}"].number_format = '"R$" #,##0'
        ws[f"D{i}"].number_format = "0.0%"
    cabecalho(ws, 3)
    ws["F3"], ws["G3"] = "Mês (2024)", "Faturamento"
    for m in range(1, 13):
        ws[f"F{m + 3}"] = m
        if gabarito:
            ws[f"G{m + 3}"] = f"=SUMIFS(tbVendas[Faturamento],tbVendas[Ano],2024,tbVendas[Mês],F{m + 3})"
        ws[f"G{m + 3}"].number_format = '"R$" #,##0'
    cabecalho(ws, 3)
    if gabarito:
        g = BarChart()
        g.title, g.y_axis.title = "Faturamento por categoria", "R$"
        g.add_data(Reference(ws, min_col=2, min_row=3, max_row=3 + len(cats)), titles_from_data=True)
        g.set_categories(Reference(ws, min_col=1, min_row=4, max_row=3 + len(cats)))
        ws.add_chart(g, "I3")
        lg = LineChart()
        lg.title = "Faturamento mensal 2024"
        lg.add_data(Reference(ws, min_col=7, min_row=3, max_row=15), titles_from_data=True)
        lg.set_categories(Reference(ws, min_col=6, min_row=4, max_row=15))
        ws.add_chart(lg, "I20")
    largura(ws, [16, 14, 14, 10, 2, 12, 14])

    # ---- M10 matriz dinâmica
    ws = wb.create_sheet("M10_Dinamicas")
    instrucoes(ws, "Funções de matriz dinâmica (Excel 365 / 2021)")
    linhas = [
        ("Lista única de categorias", "=_xlfn._xlws.SORT(_xlfn.UNIQUE(tbVendas[Categoria]))"),
        ("Vendas de Notebook (FILTRO)", '=_xlfn._xlws.FILTER(tbVendas[[ID_Venda]:[Produto]],tbVendas[Produto]="Notebook 14""")'),
        ("Top 5 maiores vendas", "=_xlfn._xlws.SORT(_xlfn._xlws.FILTER(tbVendas[[ID_Venda]:[Faturamento]],tbVendas[Faturamento]>=LARGE(tbVendas[Faturamento],5)),16,-1)"),
    ]
    for i, (t, f) in enumerate(linhas):
        ws.cell(3 + i * 25, 1, t).font = Font(bold=True)
        if gabarito:
            ws.cell(4 + i * 25, 1, f)
    enunciado(ws, [
        "1) Em A4: =CLASSIFICAR(ÚNICO(tbVendas[Categoria]))",
        "2) Em A29: =FILTRO(tbVendas[[ID_Venda]:[Produto]]; tbVendas[Produto]=\"Notebook 14\"\"\")",
        "3) Em A54: =CLASSIFICAR(FILTRO(tbVendas[[ID_Venda]:[Faturamento]];tbVendas[Faturamento]>=MAIOR(tbVendas[Faturamento];5));16;-1)",
        "Obs.: essas funções exigem Microsoft 365 ou Excel 2021+. No Excel 2019 use Tabela Dinâmica.",
    ], col="V")

    # ---- M11 validação + formatação condicional
    ws = wb.create_sheet("M11_Validacao")
    instrucoes(ws, "Controle de pedidos com lista suspensa e alertas")
    ws.append([])
    ws.append(["Pedido", "Vendedor", "Status", "Valor", "Prazo", "Atrasado?"])
    dv1 = DataValidation(type="list", formula1='"' + ",".join(v[1] for v in VENDEDORES) + '"', allow_blank=True)
    dv2 = DataValidation(type="list", formula1='"Aberto,Em separação,Enviado,Entregue,Cancelado"')
    dv3 = DataValidation(type="decimal", operator="between", formula1="0", formula2="100000",
                         error="Valor deve estar entre 0 e 100.000", showErrorMessage=True)
    for d in (dv1, dv2, dv3):
        ws.add_data_validation(d)
    for n in range(4, 24):
        ws.append([f"PD{n:03d}", random.choice(VENDEDORES)[1],
                   random.choice(["Aberto", "Em separação", "Enviado", "Entregue", "Cancelado"]),
                   random.randint(80, 9000), date(2026, 12, 1) + timedelta(days=random.randint(-10, 25)),
                   f'=IF(AND(E{n}<TODAY(),C{n}<>"Entregue"),"SIM","não")' if gabarito else None])
        ws[f"E{n}"].number_format = "dd/mm/yyyy"
        ws[f"D{n}"].number_format = '"R$" #,##0.00'
    dv1.add("B4:B23"); dv2.add("C4:C23"); dv3.add("D4:D23")
    cabecalho(ws, 3)
    if gabarito:
        ws.conditional_formatting.add("F4:F23", CellIsRule(operator="equal", formula=['"SIM"'],
                                      fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(color="9C0006")))
        ws.conditional_formatting.add("D4:D23", ColorScaleRule(start_type="min", start_color="F8696B",
                                      mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                      end_type="max", end_color="63BE7B"))
    largura(ws, [10, 16, 15, 12, 12, 11])
    enunciado(ws, [
        "1) Crie lista suspensa em B (vendedores) e C (status) — Dados > Validação de Dados > Lista.",
        "2) Restrinja D a valores entre 0 e 100.000 com mensagem de erro.",
        "3) F: SIM se prazo < HOJE() E status diferente de Entregue.",
        "4) Formatação condicional: pinte de vermelho os SIM; escala de cores nos valores.",
        "5) Desafio: pinte a LINHA inteira dos atrasados com a fórmula =$F4=\"SIM\".",
    ], col="H")

    # ---- M12 dashboard
    ws = wb.create_sheet("M12_Dashboard")
    ws["B2"] = "DASHBOARD DE VENDAS"
    ws["B2"].font = Font(bold=True, size=22, color="FFFFFF")
    for col in range(2, 15):
        ws.cell(2, col).fill = AZUL
    ws["B4"] = "Ano:"
    ws["C4"] = 2024
    ws["C4"].fill = AMARELO
    dvano = DataValidation(type="list", formula1='"2024,2025"')
    ws.add_data_validation(dvano)
    dvano.add("C4")
    kpis = [("Faturamento", '=SUMIFS(tbVendas[Faturamento],tbVendas[Ano],$C$4)', '"R$" #,##0'),
            ("Lucro", '=SUMIFS(tbVendas[Lucro],tbVendas[Ano],$C$4)', '"R$" #,##0'),
            ("Margem", "=IFERROR(E7/B7,0)", "0.0%"),
            ("Nº de vendas", "=COUNTIFS(tbVendas[Ano],$C$4)", "#,##0"),
            ("Ticket médio", "=IFERROR(B7/K7,0)", '"R$" #,##0.00')]
    for i, (t, f, fmt) in enumerate(kpis):
        col = get_column_letter(2 + i * 3)
        ws[f"{col}6"] = t
        ws[f"{col}6"].font = Font(bold=True, color="595959")
        ws[f"{col}7"] = f if gabarito else None
        ws[f"{col}7"].number_format = fmt
        ws[f"{col}7"].font = Font(bold=True, size=18, color="1F4E78")
        ws[f"{col}7"].fill = VERDE
    ws["B10"], ws["C10"] = "Vendedor", "Faturamento"
    for i, v in enumerate(VENDEDORES, 11):
        ws[f"B{i}"] = v[1]
        if gabarito:
            ws[f"C{i}"] = f"=SUMIFS(tbVendas[Faturamento],tbVendas[Vendedor],B{i},tbVendas[Ano],$C$4)"
        ws[f"C{i}"].number_format = '"R$" #,##0'
    ws["E10"], ws["F10"] = "Canal", "Faturamento"
    for i, c in enumerate(CANAIS, 11):
        ws[f"E{i}"] = c
        if gabarito:
            ws[f"F{i}"] = f"=SUMIFS(tbVendas[Faturamento],tbVendas[Canal],E{i},tbVendas[Ano],$C$4)"
        ws[f"F{i}"].number_format = '"R$" #,##0'
    cabecalho(ws, 10)
    if gabarito:
        b = BarChart(); b.type = "bar"; b.title = "Faturamento por vendedor"
        b.add_data(Reference(ws, min_col=3, min_row=10, max_row=16), titles_from_data=True)
        b.set_categories(Reference(ws, min_col=2, min_row=11, max_row=16))
        ws.add_chart(b, "B19")
        p = PieChart(); p.title = "Participação por canal"
        p.add_data(Reference(ws, min_col=6, min_row=10, max_row=13), titles_from_data=True)
        p.set_categories(Reference(ws, min_col=5, min_row=11, max_row=13))
        ws.add_chart(p, "J19")
    largura(ws, [2, 18, 14, 2, 14, 14, 2, 14, 2, 2, 14, 2, 2, 14])
    ws.sheet_view.showGridLines = False
    ws["H4"] = "Projeto final: KPIs + gráficos que mudam ao trocar o ano em C4." + (" " if gabarito else " Monte as fórmulas!")

    # ---- M13 financeiro
    ws = wb.create_sheet("M13_Financeiro")
    instrucoes(ws, "Matemática financeira")
    probs = [
        ("Financiamento de R$ 30.000 em 48x a 1,5% a.m. Qual a parcela?", "=PMT(1.5%,48,-30000)"),
        ("Guardando R$ 500/mês por 10 anos a 0,8% a.m., quanto terei?", "=FV(0.8%,120,-500)"),
        ("Parcela de R$ 900 por 36 meses a 2% a.m.: valor à vista?", "=PV(2%,36,-900)"),
        ("Pago 12x de R$ 110 num produto de R$ 1.100 à vista. Qual a taxa?", "=RATE(12,-110,1100)"),
        ("Converta 1% ao mês em taxa anual equivalente", "=(1+1%)^12-1"),
    ]
    ws["A3"], ws["B3"] = "Problema", "Resposta"
    cabecalho(ws, 3)
    for i, (t, f) in enumerate(probs, 4):
        ws[f"A{i}"] = t
        ws[f"B{i}"] = f if gabarito else None
        ws[f"B{i}"].number_format = '"R$" #,##0.00' if i < 7 else "0.00%"
        if not gabarito:
            ws[f"B{i}"].fill = VERDE
    largura(ws, [70, 16])

    for s in wb.worksheets:
        s.sheet_properties.tabColor = "1F4E78" if s.title != "Capa" else "C00000"
    return wb


construir_pasta(False).save(EXCEL / "Curso_Excel_Exercicios.xlsx")
construir_pasta(True).save(EXCEL / "Curso_Excel_Gabarito.xlsx")

# Base de vendas em xlsx para o Power BI também (para quem prefere Excel a CSV)
wb = Workbook()
ws = wb.active
ws.title = "fVendas"
ws.append(list(vendas[0].keys()))
for r in vendas:
    ws.append([date.fromisoformat(r["Data"]) if k == "Data" else v for k, v in r.items()])
wb.save(PBI / "fVendas.xlsx")
print("Materiais gerados em", RAIZ)
