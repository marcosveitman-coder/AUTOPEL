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

## 2º pedido (02/12): cliente, porte e média mês
- **Cliente** como último nível de drill down nas 4 dinâmicas (1: segmento › macro › micro › cliente; 2: macro › micro › cliente;
  3: segmento › porte › cliente × macro; 4: ano › mês › cliente). Abrem fechadas antes do cliente.
- **Porte do cliente** = curva ABC dentro do segmento pelo valor total comprado em 2025 + 2026 (todos os produtos, não só as 3
  famílias): A = primeiros 80% do valor, B = 15% seguintes, C = 5% finais. Segmentação nova "Porte do cliente".
- **Média mês** = quantidade ÷ meses com dados (2025: 12; 2026: 10,59 = 1º/jan a 18/11). A variação % das dinâmicas passou a
  comparar as médias mês (2025 inteiro × 2026 até hoje). A segmentação "Período comparável" abre limpa; com SIM, a média de 2025
  fica subestimada (aviso na A3).
- **Tabela 0 (pronta, não segue as segmentações)**: segmento × porte × macro, com nº de clientes e média mensal **por cliente**
  em 2025 e 2026 e a variação. A dinâmica comum não conta clientes distintos (precisaria do modelo de dados), por isso ela sai
  calculada no `consumo_base.py` (`medias.tsv`). 24 segmentos, 94 linhas. As dinâmicas começam na linha 126.
- Base: 77.514 linhas (antes 18.453). Conferido: totais = base (2026 BOBINAS 89,8 mi; média mês 8,48 mi × 7,98 mi = +6,3%),
  nenhuma outra aba mudou, macro 390/390. O MAPA tinha sido salvo pelo usuário às 11h15 só com as dinâmicas da CONSUMO abertas.
- Lição: no PowerShell, `$m[$i + 1, $j]` vira lista de índices; usar `$m[($i + 1), $j]`. Legenda de valor igual ao nome do
  campo sem diferenciar maiúsculas ("Média mês" × "MÉDIA MÊS") também dá erro.

## 3º pedido (02/12): uma grande rede em vários códigos e clientes com o mesmo nome em códigos diferentes
- O número na frente do cliente é o código do TOTVS (COD_CLI); a CONSUMO soma por código.
- `tracking/consumo_codigos.py` → planilha local na pasta COMERCIAL (NOVO) (fora do git: nomes, códigos e CNPJs). Abas RESUMO,
  rede (códigos), rede (lojas), MESMO NOME e MESMA RAIZ. As raízes do grupo ficam em `tracking/dados/grupo_carrefour.json`
  (local; `AUTOPEL_GRUPO_CARREFOUR`).
- **Grupo da rede**: achado pela **raiz do CNPJ** das empresas do grupo (a rede, o atacarejo, as redes compradas e o banco).
  Palavra comum de formato no nome (atacarejo, "BIG") **não** vale: dezenas de lojas sem relação. Nome da rede só no fantasia
  ou no grupo de vendas = outra empresa (estacionamento, quiosque em shopping, prestador). 89 códigos do grupo, 2 prováveis e
  23 de outras empresas.
- **Mesmo nome**: cada código entra pelo nome principal (o da CONSUMO/última nota) e pela raiz das lojas com esse nome. Há
  **códigos reaproveitados** com lojas de outras empresas; sem isso, o nome de uma loja antiga juntava empresas diferentes
  (1ª versão: 489 grupos; correta: 232). Veredito: 146 mesma empresa, 77 homônimos, 7 mistos, 2 sem CNPJ; em 52 grupos da
  mesma empresa, 2+ códigos compraram. MESMA RAIZ: 61 raízes em 2+ códigos que compraram.
- Lição: lista de raízes de CNPJ de um grupo não vai no script (repositório público): arquivo local em `dados/`.

## 4º pedido (02/12): juntar os códigos da mesma empresa na CONSUMO
- Resposta "Sim, juntar". Nível novo **EMPRESA** = raiz do CNPJ **da nota** (coluna CNPJ dos faturamentos), antes do CLIENTE nas 4
  dinâmicas (abrem fechadas na empresa). Pela nota, e não pelo cadastro, porque há códigos reaproveitados com lojas de outras
  empresas. Sem CNPJ de 14 dígitos (CPF), a empresa é o próprio código. Rótulo = razão social com mais valor + raiz + nº de códigos.
- **Porte (curva ABC) e tabela 0 passaram a ser por empresa** ("Empresas 2025/2026", "Média mês por empresa").
- 10.199 empresas; 65 com 2+ códigos que compraram as 3 famílias. Totais do período comparável iguais aos da versão anterior.
- Conferido numa cópia: nenhuma outra aba mudou, macro 390/390.
