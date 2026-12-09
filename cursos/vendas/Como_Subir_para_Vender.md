---
title: "Como colocar os cursos à venda"
subtitle: "Passo a passo na Hotmart ou Kiwify"
lang: pt-BR
---

O cadastro na plataforma exige seus dados pessoais (CPF/CNPJ, conta bancária, verificação de identidade), por isso essa parte precisa ser feita por você. Todo o resto já está pronto.

# O que já está pronto

| Item | Arquivo |
|---|---|
| Logo | `marca/logo.png`, `marca/logo_fundo_escuro.png`, `marca/logo.svg` |
| Ícone / foto do produto (quadrada) | `marca/icone_512.png`, `marca/capa_quadrada_1080.png` |
| Capa horizontal (banner, área de membros, YouTube) | `marca/capa_16x9_1920.png` |
| Material do aluno — Excel | `entrega/Curso_Excel_Material_do_Aluno.zip` |
| Gabarito do Excel (liberar como aula final de cada módulo ou junto) | `entrega/Curso_Excel_Gabarito.zip` |
| Material do aluno — Power BI | `entrega/Curso_PowerBI_Material_do_Aluno.zip` |
| Textos da página de vendas | `vendas/Pagina_de_Vendas.md` |
| Página de vendas pronta (HTML) | `site/index.html` |
| Grade das aulas (nomes dos módulos e aulas) | `vendas/Roteiro_de_Gravacao_das_Aulas.md` |

# Passo a passo (Kiwify — o mais rápido; Hotmart é muito parecido)

1. Crie a conta em kiwify.com.br (ou hotmart.com) e complete a verificação de identidade e a conta bancária.
2. **Produtos → Criar produto → Curso/Área de membros.**
   - Nome: *Excel + Power BI do Básico ao Avançado — Combo Analista de Dados*
   - Imagem: `capa_quadrada_1080.png`
   - Descrição: copie de `Pagina_de_Vendas.md`
   - Preço: R$ 397 (parcelamento em até 12×)
   - Garantia: 7 dias
3. **Área de membros:** crie os módulos e aulas seguindo `Roteiro_de_Gravacao_das_Aulas.md`. Na primeira aula de cada curso, anexe o .zip do material do aluno. Use `capa_16x9_1920.png` como banner.
4. Repita para os produtos individuais (Excel R$ 197, Power BI R$ 247), se quiser vendê-los separados.
5. Copie o **link de checkout** de cada produto.
6. **Página de vendas:** em `site/index.html`, procure `const CHECKOUT` e cole os links:
   `const CHECKOUT={excel:"https://pay.kiwify.com.br/...",powerbi:"https://...",combo:"https://..."};`
   Depois publique (posso fazer isso por você: é só me enviar os links) ou use a própria página da plataforma.
7. Configure o certificado automático na plataforma (porcentagem mínima de aulas concluídas).
8. Teste uma compra com cupom de 100% antes de divulgar.

# Antes de abrir as vendas

- Grave as aulas (o material escrito não substitui o vídeo prometido na página).
- Revise os preços e os campos entre colchetes nos textos ([data], [link do checkout], [bônus]).
- Não use logos da Microsoft; a página já informa que o curso é independente.
