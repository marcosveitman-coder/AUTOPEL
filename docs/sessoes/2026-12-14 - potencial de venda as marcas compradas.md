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

## Retomada em 15/12/2026
- `escolhas.py` completado com as marcas resolvidas pelas buscas 2 e 3 (Multilaser, Plastcor, Lightsweet, Propel, IBBL,
  Nutriex, Rancheiro, Florença etc.; as de indício fraco entram como "Conferir").
- `gera.py` rodado: 420 marcas. Confirmado 229, Provável 39, Conferir 44, marca própria 2 (14,3% do consumo),
  não é marca 7, não identificada 99 (4,3% do consumo). 297 com CNPJ; 76 com nº de funcionários.
- Planilha gravada na pasta COMPRAS (abas Marcas, Resumo, Como ler). Tramontina, 3M e BIC conferidos (grupo somado).
- `candidatos.py` e `q.py` agora leem também a 3ª busca (`rfb3.pkl`); `SO_FALTA=1` lista só as marcas sem escolha.

Falta:
1. funcionários: só 76 marcas têm número; o resto "não encontrado" ou vazio. Completar com Apollo/ZoomInfo/Lusha
   **só se o usuário autorizar o gasto de créditos**;
2. as 99 marcas não identificadas (marcas pequenas, 4,3% do consumo): pesquisa à mão se o usuário quiser;
3. funcionários grátis (15/12): só Multilaser (~5.000) e Alto Alegre (faixa >500) renderam; pequenas empresas não têm número público
4. conferir InBetta e Newell (grupos com várias empresas).

## Regras usadas
- Filiais = estabelecimentos ativos menos a matriz; fábricas = estabelecimentos ativos com CNAE industrial.
- Funcionários: só com fonte pública; "não encontrado" quando pesquisado sem número.
- "Já é cliente" (coluna extra): raiz do CNPJ no cadastro e no último faturamento do TOTVS.
- Créditos pagos de enriquecimento (Apollo, Lusha etc.) **não** foram usados; perguntar antes.

## Como retomar
Scripts e dados em `scripts cruzamento/avulsos/marcas_compras/` (ver LEIA-ME.md; `dados/` é local).

## Firecrawl + Jina (15/12)
- Pedido do usuário. Firecrawl acha a página de empresa no LinkedIn (2 créditos por busca, ~26 créditos no total); o Jina Reader lê a faixa de funcionários grátis.
- Entraram 12 marcas (Multilaser, Alto Alegre, Knauf, Mundi, Supermax, Ouroppel, Incoterm, Tectape, Plastcor, Senhor Café, Rancheiro, Conde): 88 marcas com número. Várias buscas não acharam a página (Poliprint, KL Paper, Fatto, Fraterno, Total Tape, Morello, Inteligência).
- Falta: repetir para as demais marcas com CNPJ sem número (~210), em lotes.
- Lotes 1 e 2 (15/12, ~40 buscas): +22 marcas (a faixa do LinkedIn vem no trecho da busca com `includeDomains: linkedin.com`, sem precisar do Jina). Só vale se o nome da página bate com a razão e a UF. Vários resultados eram de outra empresa (ex.: Mobiloc, Vagalume, Acrinil) e foram descartados. Multinacionais (HP, Canon, Brother, Lexmark, Hikvision, Atacadão) não foram buscadas: a página é global. Script `dados/aplica_func.py` grava os números no `escolhas.py`.

## Lotes 3 a 6 (15/12/2026, autorizados "todos os lotes")
- Mais ~80 buscas Firecrawl (2 créditos cada, ~160 créditos) em 4 lotes; só entrou página do LinkedIn com nome **e** cidade/UF batendo. Multinacionais e nomes ambíguos ficaram de fora.
- Resultado: 153 das 297 marcas com CNPJ ficaram com faixa de funcionários (eram 110). A taxa de acerto cai: sobram marcas pequenas, sem página própria.
- Descartados por ambiguidade: Polycart, Zoom, Artpel, Uniplastic, Plastman, Edipro, Archote, Leão (bebidas ≠ alimentos), Maxfix.
- Falta: ~140 marcas com CNPJ sem número (as menores), 99 marcas não identificadas, grupos InBetta e Newell. Créditos pagos (Apollo/ZoomInfo/Lusha) continuam não autorizados.

## Varredura grátis por endereço (15/12/2026)
- `avulsos/marcas_compras/slugs_jina.py`: testa endereços de página do LinkedIn (marca, razão) via Jina Reader, sem créditos, ~45 min para 134 marcas. Só lista candidatos; conferir nome e UF à mão (muitos homônimos no exterior, ex.: "KL" na Dinamarca).
- 13 marcas aceitas (nome e UF batendo); descartadas as de UF diferente (Totalplast SC × SP, Arqplast SP × RS, Moblioc RJ × SP, Poliprint AM × SP).

## Revisão com o cadastro de fornecedores do Protheus (15/12/2026)

Pedido: "revise o arquivo com base nesse anexo que tem todos os CNPJs (agora temos certeza, pois é um CNPJ)".
Entrada: `Cadastros de Fornecedores.xlsx` (A2_COD, A2_NOME, A2_CGC; 13.366 linhas, 11.707 nomes; 534 nomes com mais de um CNPJ = matriz e filiais).

- `forn_raizes.py` liga cada fornecedor das compras da marca ao cadastro pelo **nome normalizado**: 937 de 940 achados (3 com acento quebrado).
  Grava `dados/res_forn.json` e as 513 raízes de CNPJ, que entram em `dados/extras.py` (RAIZES) para a 3ª busca na Receita (`busca_rfb3.py`, agora com `set`, ~6 min).
- `gera.py` ganhou 3 colunas: CNPJ do fornecedor (cadastro), UF do fornecedor (Receita) e "Conferência com o cadastro de fornecedores".
- Resultado da conferência: raiz escolhida = raiz de fornecedor da marca em 221 marcas; fornecedor é outra empresa (revenda/distribuidor, dona pela Receita) em 75;
  dona não identificada em 107 (98 com fornecedor de CNPJ certo).
- Marcas "Provável/Conferir" cuja raiz é fornecedora da marca passaram a **Confirmado** (automático no `gera.py`).
- 7 marcas antes não identificadas ganharam dona (nome do fornecedor = marca, ou CNPJ do cadastro é o da empresa da marca).
- Conflitos de mesmo nome com CNPJ diferente (3): uma marca passou a "Conferir"; nas outras duas a escolhida (fabricante) ficou, com aviso na observação.
- Números: Confirmado 229 → 272; Não identificada 99 → 92; com CNPJ 297 → 304; com funcionários numéricos 166.

Lição: o cadastro de fornecedores dá o CNPJ **de quem vende à Autopel**, que é a dona da marca só quando o fornecedor é o fabricante.

### Fechamento (15/12/2026)
- Fornecedores com acento quebrado (`\ufffd`) agora casam com o cadastro: 940 de 940 com CNPJ; uma raiz nova buscada na Receita.
- Uma marca com o nome igual ao de outra empresa em UF diferente: o CNPJ do cadastro é o de quem vende à Autopel e passou a valer (Confirmado); a faixa de funcionários achada era da outra empresa e foi retirada.
- Números finais: Confirmado 273, Provável 15, Conferir 31, Não identificada 92; 304 com CNPJ; 165 com faixa de funcionários.
- Pendente (precisa do usuário): dizer quais das 92 marcas sem dona são marcas próprias dos fornecedores; funcionários das marcas pequenas sem página pública.
