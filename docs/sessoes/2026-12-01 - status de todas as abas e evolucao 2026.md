# 01/12/2026 — Status de todas as abas, organograma e evolução 2026 por vendedor

## Pedidos
1. Revisar o STATUS AUTOPEL em todas as abas com os relatórios do TOTVS atualizados (CSV, Pedidos emitidos, produtos) e
   atualizar a ORGANOGRAMA impressao.
2. Montar no MAPA a aba "evolução 2026": por vendedor, mês a mês em 2026, clientes por status (no e fora do segmento),
   leads (no e fora do segmento), valor de vendas, nº de pedidos, nº de ligações e de comentários (CRM).

## 1. Status de todas as abas (gravado)
- Motor de 16/11: `atualiza_clientes.py` (clientes.pkl de 19/11 + CSVs de hoje: 179 clientes novos, 4.186 datas novas) →
  `coleta.py` → `avalia.py` (98.318 linhas) → `prepara_gravacao.py` → `so_diferencas.py`: 424 células diferentes.
- Revisão à mão das mudanças de status: ATIVO → INATIVO só por passar de 360 dias; INATIVO → ATIVO por compra nova pelo CNPJ;
  NÃO É CLIENTE → INATIVO por cadastro novo pelo CNPJ (farmácias) e por e-mail da marca (franqueado).
- **Mantidas as decisões de 30/11 na REDE DE LOJAS FINAL** (o motor não tem os vínculos aceitos à mão naquele dia): 11 células
  tiradas. Uma rede da lista da Alessandra/TOP 50 passou para INATIVO para ficar igual à aba FINAL (mesma marca = um status).
- Gravadas 413 células (`grava_celulas.ps1`, cópia) + 12 células dos textos fixos dos resumos (`textos_resumos.py`).
  Conferido: só as células esperadas mudaram em todas as abas.

## 2. Organograma (gravado)
- `org_dados` → `org_layout` → `org_impressao` → `org_detalhe` e, numa cópia, `org_detalhe.ps1` → `org_grava.ps1` ×2.
  `org_confere.py`: só ORGANOGRAMA, ORGANOGRAMA impressao e CONFIG DETALHE mudaram; dinâmicas, caches e nomes iguais.

## 3. Evolução 2026 (em andamento)
- Parte do TOTVS: `organograma/evolucao_2026.py` (carteira por vendedor + código, status no fim de cada mês: ativo ≤ 290 dias,
  perdendo ≤ 365; vendas faturadas e pedidos emitidos dos clientes da carteira; aderência pela exportação da carteira do CRM).
  - A nota fiscal sai quase toda no nome do diretor: vendas e pedidos vão para o vendedor da carteira do cliente.
  - A carteira é a de hoje para todos os meses (o TOTVS não guarda a carteira de cada mês).
  - Conferido com o CRM: uma vendedora de segmento simples bate (40 ativos no segmento); com a aderência do CRM (exportação de
    10/11) a vendedora de carteira grande fica próxima.
  - Vendas de janeiro altas (~34 mi) são reais: poucos clientes grandes faturados no mês.
- Falta: login do usuário no CRM (crm.autopel.online) para leads, ligações, comentários e a exportação da carteira de hoje;
  depois criar a aba "evolução 2026" no MAPA (cópia, Excel), conferir e trocar.
