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

## 4. O MAPA voltou para a versão da manhã (18:33) e foi reposto
- Às 18:33 o MAPA ficou byte a byte igual à cópia das 10h (antes de qualquer gravação do dia): sumiram o status, o organograma
  e a aba "evolução 2026". Provável: uma cópia aberta desde de manhã em outro lugar foi salva por cima, ou o OneDrive
  sincronizou uma versão antiga. A aba TRACKING que o usuário disse ter criado também não estava no arquivo.
- Como o arquivo era idêntico ao da manhã (nenhuma edição do usuário a perder), foi reposta a versão final do dia (cópia
  conferida, com a macro testada). Lição: antes de gravar, comparar o MAPA com a última cópia gravada; se voltou, parar e avisar.

## 5. Aba TRACKING (painel com segmentação de dados)
- Pedido: no MAPA, aba TRACKING com o racional da "2024 vs 2025 (Visao Cliente)" do TRACKING AUTOPEL v3, mais visão de
  segmentos e de clientes por status, para medir a evolução e o engajamento dos vendedores com as listas de prospecção.
- Scripts em `scripts cruzamento/avulsos/tracking/`:
  1. `vendas_base.py`: faturamento 2025 e 2026 (arquivos "faturamento AAAA (...).xlsx" + FAT do mês para os dias depois do
     último arquivo) → soma por ano, mês, semana ISO (2026), código de cliente e família (BOBINA/ETIQUETA/TAG/VOLANTE/
     SUPRIMENTOS). 71.867 chaves, dados até 30/11/2026;
  2. `tabelas.py`: três bases — VENDAS (com atributos do cliente), CLIENTES (status de hoje como o CRM, aderência do CRM,
     venda 2025 e 2026 no período comparável, movimento novo/recuperado/mantido/perdido, veio de lead) e LEADS (exportação do
     CRM ligada ao TOTVS pelo CNPJ: cadastrado, comprou em 2026, mês da 1ª compra, valor);
  3. `tracking_grava.ps1`: grava as abas TRACKING VENDAS / CLIENTES / LEADS (tabelas do Excel) e monta a TRACKING com 15
     dinâmicas e 28 segmentações (cada bloco tem as suas; elas filtram todas as dinâmicas do bloco).
- Blocos: vendas (região/UF, segmento, família por segmento, vendedor com peso, mês a mês, últimas 10 semanas, top 50
  clientes, pedidos por mês), carteira (vendedor × status, segmento × status, aderência × status, movimento 2025→2026) e
  leads (por vendedor: compraram em 2026 e R$; conversão por mês da 1ª compra; segmento × status).
- Conferido: período comparável 2025 R$ 674.773.755 e 2026 R$ 785.084.798 (igual à base); carteira 40.338 clientes; leads
  14.841; nenhuma outra aba mudou; nomes novos só das segmentações; macro do duplo clique 390/390. MAPA trocado (64 MB).
- Armadilhas do Excel pelo COM (anotadas no CLAUDE.md): nome do valor na dinâmica não pode ser igual ao nome do campo
  ("Pedidos" × PEDIDOS); campo de valor só tem `NumberFormat`, que aqui é lido em português; filtro de página precisa de
  2 linhas livres acima da dinâmica; `RowGrand` é a coluna de total e `ColumnGrand` a linha de total.
- Pendente (para os ajustes com o usuário): vendedor pela carteira de hoje (não a de cada mês); lead sem CNPJ não liga ao
  TOTVS; ligações e comentários do CRM ainda não entram no TRACKING (estão na "evolução 2026", só a partir de dezembro).

## 6. Pendências do TRACKING resolvidas ("resolva tudo")
- **Vendedor da nota:** `vendas_base.py` guarda o NOME_VENDEDOR de cada nota; a base de vendas ganhou a coluna VENDEDOR DA NOTA
  (o de maior valor no mês/semana), com dinâmica "4b" e segmentação própria. O vendedor da carteira continua sendo o de hoje
  (o TOTVS não guarda a carteira de cada mês): as duas visões ficam lado a lado.
- **Leads sem CNPJ:** ligados pelo nome igual ao razão social ou fantasia do cadastro, mesma UF, um só código, e só com razão
  completa (LTDA/ME/EPP…) ou 3+ palavras — nomes genéricos ("ARCO IRIS", "CASA GRANDE") pegavam outra empresa. +51 leads,
  marcados "NOME + UF (conferir)" (coluna COMO LIGOU AO TOTVS, com segmentação). Total ligado: 1.362 de 14.841.
- **Ligações e comentários do CRM no TRACKING:** aba nova TRACKING CRM (histórico mensal do `evolucao_crm.json`) e bloco 16
  com segmentações. Dezembro atualizado (66 ligações e 62 comentários); a "evolução 2026" também.
- **Códigos sem zero à esquerda:** o Excel convertia "000129" em 129 e "01-JAN" em data; agora código, CNPJ e meses vão como
  texto (`textCols` no `tracking_grava.ps1`).
- **Vendedor do lead só com código** (ex.: 3.335 leads num código que não existe no CRM nem no TOTVS): aparece como
  "CÓDIGO xxxxxx (sem nome no TOTVS/CRM)".
- **Aba TRACKING antiga do usuário:** não existe em nenhum arquivo local recente; se teve conteúdo, só no histórico de versões
  do OneDrive.
- Roteiro de atualização: `avulsos/tracking/LEIA-ME.md`.
- Conferido: 17 dinâmicas e 33 segmentações; totais iguais (674,8 mi × 785,1 mi); nenhuma outra aba mudou; macro 390/390.
- **Troca do MAPA pendente:** na hora de trocar, o arquivo estava aberto (acesso negado). A cópia pronta fica no rascunho;
  trocar quando o usuário fechar o MAPA (conferindo antes que ele não mudou desde a cópia).
