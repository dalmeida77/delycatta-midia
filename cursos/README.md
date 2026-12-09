# Cursos: Excel e Power BI do Básico ao Avançado

Material completo de dois cursos prontos para gravar e vender (Hotmart, Kiwify, Eduzz, Udemy ou site próprio).

## Estrutura

```
cursos/
├── excel/
│   ├── Apostila_Excel_Basico_ao_Avancado.md   ← 14 módulos (teoria + passo a passo + exercícios)
│   ├── planilhas/
│   │   ├── Curso_Excel_Exercicios.xlsx         ← entregar ao aluno (1 aba por módulo)
│   │   └── Curso_Excel_Gabarito.xlsx           ← todas as respostas com fórmulas
│   └── material-apoio/
│       ├── Guia_Atalhos_e_Funcoes.md           ← atalhos, dicionário PT↔EN, erros comuns
│       └── Checklist_Projeto_Final.md          ← critérios do certificado
├── powerbi/
│   ├── Apostila_PowerBI_Basico_ao_Avancado.md ← 12 módulos + projeto TechMais
│   ├── dados/                                  ← 6.000 vendas, clientes, produtos, vendedores, metas,
│   │                                             base "suja" e metas em formato largo (tudo fictício)
│   └── material-apoio/
│       ├── Medidas_DAX_Projeto.md              ← todas as medidas DAX + cola rápida
│       └── tema_curso.json                     ← tema para importar no Power BI
├── vendas/
│   ├── Plano_de_Negocio_e_Lancamento.md        ← preços, plataformas, custos, lançamento em 4 semanas
│   ├── Pagina_de_Vendas.md                     ← textos prontos da página e legendas
│   └── Roteiro_de_Gravacao_das_Aulas.md        ← grade com 125 aulas e o material de cada uma
├── pdf/                                        ← versões em PDF de todos os documentos acima
└── scripts/
    ├── gerar_materiais.py                      ← recria planilhas e bases (python3, openpyxl)
    └── gerar_pdfs.sh                           ← recria os PDFs (pandoc + Playwright)
```

## O que entregar ao aluno

- **Curso de Excel:** `pdf/Apostila_Excel_...pdf`, `pdf/Guia_Atalhos_e_Funcoes.pdf`, `pdf/Checklist_Projeto_Final.pdf`, `excel/planilhas/Curso_Excel_Exercicios.xlsx`, e o gabarito liberado no fim de cada módulo (ou junto).
- **Curso de Power BI:** `pdf/Apostila_PowerBI_...pdf`, `pdf/Medidas_DAX_Projeto.pdf`, a pasta `powerbi/dados/` compactada em .zip e `tema_curso.json`.
- A pasta `vendas/` é **só para você** (estratégia e textos de venda).

## Observações

- As funções PROCX, FILTRO, ÚNICO e CLASSIFICAR do gabarito exigem Microsoft 365 / Excel 2021+; nas versões antigas aparecem como `#NOME?` (a apostila mostra a alternativa).
- Os dados são fictícios (semente fixa), então não há problema de direitos ou de privacidade ao vender.
- Para atualizar algo: edite o `.md` e rode `scripts/gerar_pdfs.sh`; para mudar os dados, edite e rode `scripts/gerar_materiais.py`.
