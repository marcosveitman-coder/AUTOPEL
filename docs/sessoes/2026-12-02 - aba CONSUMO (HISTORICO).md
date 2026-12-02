# 02/12/2026 — Aba CONSUMO (HISTORICO) do MAPA

## Pedido
Na aba nova "CONSUMO (HISTORICO)" (criada vazia pelo usuário), analisar por segmento o consumo das macro famílias BOBINAS,
ETIQUETAS e TAG, com drill down para as micro famílias (DESC_FAMILIA, coluna AC) pela quantidade (QUANT, coluna R), a partir de
"faturamento 2025 (jan_jun)", "2025 (jul_dez)", "2026 (jan_jul)" e "2026 (ago_ontem)" (pasta 12.11.2026).

## Como foi feito (`scripts cruzamento/avulsos/tracking/`)
1. `consumo_base.py`: lê os 4 arquivos pelo cabeçalho (EMISSAO, SEGMENTO, Estado, DESC_FAMILIA, QUANT, VLR_TOTAL, NTA_FISCAL),
   macro família pelo começo da DESC_FAMILIA (BOBINA/ETIQUETA/TAG; o resto fica fora), soma por ano, mês, segmento, UF, macro e
   micro. **Período comparável pelo dia**: 1º/jan até a última data de 2026 (18/11), igual em 2025 — pelo mês, novembro de 2025
   entrava inteiro contra metade de novembro de 2026.
2. `consumo_grava.ps1`: aba CONSUMO (BASE) (tabela tbConsumo, 18.453 linhas) logo depois da CONSUMO (HISTORICO) e, nela, 4
   dinâmicas: (1) segmento › macro › micro com +/- (abre fechado na macro), 2025 × 2026 e variação; (2) consumo geral macro ›
   micro; (3) segmento × macro com % do segmento na família; (4) mês a mês por macro. 7 segmentações (segmento, macro, micro, ano,
   período comparável, mês, UF), ligadas às 4. Abre com "período comparável = SIM".

## Números (1º/jan a 18/11)
- Bobinas 83,8 mi → 89,8 mi (+7,1%); etiquetas 9,8 mi → 5,9 mi (−40,2%); tag 183 mil → 223 mil (+21,9%) — na unidade de venda
  de cada produto (comparar dentro da mesma micro família).
- 9 micro famílias de bobina, 15 de etiqueta, 8 de tag.

## Conferência
- Totais da dinâmica 2 = base; nenhuma outra aba mudou; macro do duplo clique 390/390; MAPA conferido igual ao do usuário
  antes da troca (salvo por ele às 9h52 com a aba vazia).

## Lições
- Valor de dinâmica com nome igual ao campo ("Quantidade" × QUANTIDADE) dá erro 0x800A03EC (mesma armadilha do TRACKING).
- Comparar ano contra ano sempre pelo dia, não pelo mês, quando o último mês está incompleto.
- O SEGMENTO é o do faturamento (da nota), que o CLAUDE.md já aponta como pouco confiável sozinho.
