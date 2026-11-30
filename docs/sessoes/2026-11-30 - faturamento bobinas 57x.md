# 30/11/2026 — Faturamento das bobinas 57x16, 57x18, 57x20, 57x22 e 57x24

## Pedido
Com os arquivos `Downloads\12.11.2026\faturamento 2025 (jan_jun)`, `2025 (jul_dez)`, `2026 (jan_jul)` e `2026 (ago_ontem)`:
uma tabela por medida (5) com nome fantasia nas linhas e faturamento 2025 / 2026 nas colunas, somando a VLR_TOTAL (T)
dos produtos cuja DES_PROD (Q) tem a medida.

## Entrega
`Bases Claude\faturamento bobinas 57x (2025-2026).xlsx` (fora do git):
- RESUMO: as 5 medidas, 2025, 2026, total e nº de clientes (fórmulas que puxam o TOTAL de cada aba);
- abas 57x16 … 57x24: NOME FANTASIA × FATURAMENTO 2025 × FATURAMENTO 2026, ordem decrescente, linha TOTAL;
- DETALHE: as 3.973 linhas usadas (medida, emissão, cliente, código/loja, CNPJ, produto, valor), para conferência.

## Regras
- Medida achada por regex `(?<!\d)57\s*X\s*(16|18|20|22|24)(?!\d)`: maiúscula/minúscula, com ou sem espaço, sem dígito
  colado (157X16 e 57X160 não entram). "57X22,5M" (Stone) entra em 57x22.
- Entra todo produto com a medida no texto, inclusive 1 caixa de embalagem "CAIXA … 57X20 C/56".
- Nome fantasia = `N Fantasia` do `Clientes - SQL.csv` (TOTVS) por COD_CLI + COD_LOJA; sem fantasia → razão da nota.
  Todos os clientes acharam cadastro. Lojas com o mesmo fantasia somam juntas.
- Ano = ano da EMISSAO. O `ago_ontem` tem o título do relatório na linha 1 (cabeçalho na 2): o script acha o cabeçalho.
- Valores negativos/zero (73 linhas) somados como vêm.

## Conferência
Soma por arquivo (2025: 44,0 + 45,9 mi; 2026: 39,2 + 27,2 mi) = total das 5 tabelas, R$ 156.307.565,46.
2025 = R$ 89.917.807,99; 2026 (até 18/11) = R$ 66.389.757,47. Sem sobreposição de datas entre os arquivos.

## Scripts
`scripts cruzamento/avulsos/medidas_57/extrai_57.py` (1 processo por arquivo, ~5 min em paralelo) → `monta_57.py`.

## 2ª parte — aba CLIENTES e versão de um vendedor
- Aba **CLIENTES** no arquivo geral: uma linha por nome fantasia (802), soma das 5 medidas em 2025, 2026 e total, mais a
  abertura 2025/2026 por medida. Soma igual à das 5 abas.
- Versão filtrada por um COD_VENDEDOR (vendedor da nota), pedida pelo usuário: `monta_57.py --vendedor <código>`, arquivo
  `faturamento bobinas 57x (2025-2026) - vendedor <código>.xlsx`. 549 linhas, 21 clientes (fantasia). O `extrai_57.py`
  passou a guardar COD_VENDEDOR e NOME_VENDEDOR.
- **3ª parte (decisão do usuário):** fantasia que é um endereço (tipo de logradouro solto + número, ex. "AV DR … 3333",
  "GETNET - RUA … 383") → razão social da nota (122 linhas no geral). Nome sem ponto final, espaços repetidos e sem
  LTDA/S.A/S/A/EIRELI/ME/EPP no fim, para a fantasia e a razão da mesma empresa caírem na mesma linha. Resultado: 786
  clientes no geral e 18 na versão do vendedor; totais iguais. Duas pessoas jurídicas diferentes do mesmo grupo
  (ex.: instituição de pagamento × representações) continuam em linhas separadas.
