# 30/11/2026 — Revisão do STATUS AUTOPEL da aba REDE DE LOJAS FINAL

## Pedido
Revisar o status de atividade (ATIVO / INATIVO / NÃO É CLIENTE) **só da aba REDE DE LOJAS FINAL** do MAPA, com os relatórios do
TOTVS das pastas `CSV\`, `Pedidos emitidos\` e `produtos\`, conferindo por: descrição do produto (marca no fim da descrição),
grupo de cliente, nome fantasia e razão social.

## Fontes usadas
- `CSV\Clientes - SQL.csv` (cadastro), `CSV\Ultimo faturamento - SQL.csv` (última nota por cliente e grupo), `CSV\FAT - SQL.csv`
  (notas do mês);
- `Pedidos emitidos\*.csv` (12 meses; só item com nota fiscal, data de faturamento e valor > 0);
- `produtos\PROTUDOS TOTVS - SQL.csv` (catálogo);
- agregados das bases de faturamento 2018–2026 (`%TEMP%\cruzamento_supermercados\agg`): última compra por raiz e por descrição.

## Como foi feito (scripts em `scripts cruzamento/avulsos/status_autopel/`)
1. `lojas_carrega.py` → pickle com clientes, compras por produto, catálogo e histórico.
2. `lojas_revisa.py` → para cada rede da aba (linhas 7–332; embaixo ficam as dinâmicas do usuário), vínculos por CNPJ (raiz da F
   e da H), razão social igual, nome da rede como palavras inteiras no nome fantasia/razão, no grupo do cliente e no fim da
   descrição do produto (depois da medida). Leva ~25 min.
3. `lojas_compara.py` → data de cada cliente = a mais recente entre último faturamento, pedidos faturados e a raiz nas bases;
   reconfere o vínculo que já estava na coluna AA; marca escrita separada ("ART WALK" = ARTWALK). **Vínculo fraco só vale se
   aceito à mão** (arquivo local `dados/lojas_aceitos_3011.json`, fora do git).
4. `lojas_conferencia.py` → planilha de conferência na pasta do usuário (fora do git).

## Revisão à mão dos vínculos fracos
- 686 candidatos em 76 redes. Recusados: ruas e endereços, pessoas, agências e órgãos públicos, supermercados e postos com o
  mesmo nome, outra marca do mesmo grupo, distribuidor dentro do grupo da marca.
- **Rede regional (uma UF) com cliente achado pelo nome em outra UF = homônimo** (5 casos).
- Aceitos: a própria rede com outra razão social e franqueado de franquia nacional.

## Resultado (aprovado e gravado em 30/11)
- 5 redes mudam de status: 3 de NÃO É CLIENTE para INATIVO (franqueado cadastrado) e 2 de ATIVO para INATIVO (a última compra
  passou de 360 dias desde a gravação anterior).
- 17 redes mantêm o status com a última compra mais recente.
- As demais conferem com a aba.

## Pendente
- Gravado com `lojas_gravacao.py` → `grava_celulas.ps1` (cópia, célula por célula): 27 células (W, Y e AA de 22 linhas; AA só nas
  redes que não tinham vínculo). Conferido em todas as abas: só essas 27 células mudaram. Backup no scratchpad.
- Os números fixos de potencial da ORGANOGRAMA não acompanham: 2 redes saíram do ATIVO (o potencial de rede de lojas sobe 2).
- A coluna Z (vendedor do cadastro) não foi revista.

## Lições
- O "Ultimo faturamento" tem DT_FAT vazia em ~52 mil clientes: a data precisa vir também dos pedidos faturados e das bases.
- Nome de uma palavra (nome de rua, de pessoa, palavra comum) pega muita coisa errada: vínculo fraco precisa de revisão à mão e de
  trava de UF para rede regional.
- O status por 360 dias muda sozinho com o tempo: rever a data, não só o vínculo.

## 2ª parte — potencial da ORGANOGRAMA atualizado
- O `org_potencial.py` não serve mais (procura o cabeçalho "OPORTUNID.", que saiu quando a aba ganhou as 3 métricas em 16/11). O
  caminho atual é o de 16/11: `org_dados` → `org_layout` → `org_impressao` → `org_detalhe` (com o Ultimo faturamento do dia) e,
  numa cópia, `org_detalhe.ps1` → `org_grava.ps1` (layout) → `org_grava.ps1` (impressão). Anotado no CLAUDE.md.
- O organograma estava com os números anteriores às revisões de status feitas depois de 17/11: mudaram rede de lojas (+1 rede),
  alimentação (−3), postos (−1) e drogarias (−1), as contagens da Ale Dayan de 4 listas TOP 50 e as caixas/PDV correspondentes.
- Conferido: só mudaram ORGANOGRAMA (94 células), ORGANOGRAMA impressao (81) e CONFIG DETALHE (82), todas números de potencial
  (e a data da configuração); outras abas, dinâmicas, caches e nomes definidos iguais; mesmas 10 quebras de página.
