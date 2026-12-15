# 14/12/2026 — Potencial de venda às marcas que a Autopel compra (INTERROMPIDA)

## Pedido
Na planilha de compras "potencial vendas.... traz o nosso e retira o deles.xlsx" (pasta COMPRAS), analisar as
marcas da tabela da aba `xx`: CNPJ, UF, funcionários no Brasil, quantas filiais e fábricas. A aba `Geral` ajuda
a identificar pelos produtos. O arquivo de origem não foi alterado.

## Onde parou (o usuário desligou o computador)
Feito:
- 420 marcas extraídas com consumo médio mensal (coluna "Total Media") e principais fornecedores;
- 1ª busca na Receita concluída (37.857 empresas com nome parecido);
- decisão manual marca → empresa gravada em `dados/escolhas.py` (maioria das 420, com nível de confiança);
- funcionários pesquisados em fontes públicas para as maiores marcas e várias empresas grandes;
- script da planilha final (`gera.py`) escrito, **ainda não executado**.

Falta:
1. as 3 buscas na Receita terminaram e estão em `dados/` (rfb.pkl, rfb2.pkl, rfb3.pkl): não rodar de novo;
2. completar em `escolhas.py` o que essas buscas resolverem (ex.: DAC, Multilaser, Elgin, IBBL, Talge, Propel,
   Senhor Café, Conde, Souza, Aurora, Siris, Baby e outras marcas com razão descoberta depois);
3. rodar `gera.py` para uma planilha nova na pasta COMPRAS e conferir (matriz, filiais, somas);
4. conferir os grupos com várias empresas (Tramontina, InBetta, Newell);
5. atualizar o CLAUDE.md se surgir armadilha nova e versionar.

## Regras usadas
- Filiais = estabelecimentos ativos menos a matriz; fábricas = estabelecimentos ativos com CNAE industrial.
- Funcionários: só com fonte pública; "não encontrado" quando pesquisado sem número.
- "Já é cliente" (coluna extra): raiz do CNPJ no cadastro e no último faturamento do TOTVS.
- Créditos pagos de enriquecimento (Apollo, Lusha etc.) **não** foram usados; perguntar antes.

## Como retomar
Scripts e dados em `scripts cruzamento/avulsos/marcas_compras/` (ver LEIA-ME.md; `dados/` é local).
