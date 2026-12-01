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

## 3. Evolução 2026 (gravada)
- Parte do TOTVS: `organograma/evolucao_2026.py` (carteira por vendedor + código, status no fim de cada mês: ativo ≤ 290 dias,
  perdendo ≤ 365; vendas faturadas e pedidos emitidos dos clientes da carteira; aderência pela exportação da carteira do CRM).
  - A nota fiscal sai quase toda no nome do diretor: vendas e pedidos vão para o vendedor da carteira do cliente.
  - A carteira é a de hoje para todos os meses (o TOTVS não guarda a carteira de cada mês).
  - Conferido com o CRM: uma vendedora de segmento simples bate (40 ativos no segmento); com a aderência do CRM (exportação de
    10/11) a vendedora de carteira grande fica próxima.
  - Vendas de janeiro altas (~34 mi) são reais: poucos clientes grandes faturados no mês.
- **CRM** (pelo Chrome do usuário, que estava logado; o navegador embutido ficou na tela de login):
  - não há histórico mensal de ligações e comentários: a "Visão do gestor" (`/visao-gestor`) só conta o mês corrente (testados
    vários parâmetros de mês, sem efeito); `/observacoes` traz só as 20 últimas; o detalhe do cliente não lista ligações;
  - a exportação de leads (autorizada pelo usuário; gerada em "Exportações" e baixada em Downloads) não tem data de criação;
  - por isso leads, ligações e comentários entram como **foto do mês corrente** a partir de dezembro/2026
    (`organograma/evolucao_crm.py`, que guarda cada mês em `dados/evolucao_crm.json`, local). Rodar todo mês;
  - o vendedor do lead vem como apelido do CRM ou código: `dados/crm_vendedores.tsv` (local) liga apelido → código;
  - lead no segmento: segmento do lead traduzido para a chave do CRM ("Redes de Lojas" → REDE DE LOJAS etc.); sem segmento =
    fora. Leads de vendedores fora do organograma não entram no TOTAL.
- **Aba "evolução 2026"** (`evolucao_monta.py` → `evolucao_grava.ps1`, Excel numa cópia): nova, logo depois da ORGANOGRAMA
  impressao (a CONFIG DETALHE continua a última). TOTAL, supervisores e pessoas × 12 indicadores × 12 meses, com filtro e
  painel congelado. Conferido: a aba bate com a tabela (257 linhas, 0 erradas); nenhuma outra aba mudou; o único nome definido
  novo é o filtro da aba nova; dinâmicas iguais.
- Macro do duplo clique testada depois da aba nova: 390 de 390 números iguais ao esperado. MAPA trocado.

## Pendente / rotina
- Todo começo de mês: rodar `evolucao_2026.py` (TOTVS) e, com a exportação de leads e a Visão do gestor do CRM, `evolucao_crm.py`;
  depois `evolucao_monta.py` → `evolucao_grava.ps1` (refaz a aba). Rodar a Visão do gestor no ÚLTIMO dia do mês, antes de virar.
- Pedir ao responsável pelo CRM uma exportação de ligações e observações com data, para preencher jan–nov.
- A aderência usou a exportação da carteira do CRM de 10/11; com uma de hoje os números "no/fora do segmento" ficam mais exatos.

## Lições
- O CRM (Laravel + Inertia) expõe as rotas no `window.Ziggy`: dá para ver o que existe sem clicar em tudo.
- O login do usuário estava no Chrome dele; o navegador embutido não compartilha sessão.
- A nota fiscal sai no nome do diretor: venda por vendedor só pela carteira do cliente.
