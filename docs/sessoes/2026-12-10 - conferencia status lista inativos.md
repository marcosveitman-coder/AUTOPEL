# 2026-12-10 — Conferência de STATUS / ÚLTIMA COMPRA / VENDEDOR numa lista de inativos

**Pedido:** numa lista de 101 redes tirada das abas FINAL (todas com status INATIVO), conferir as colunas W (STATUS AUTOPEL),
Y (ÚLTIMA COMPRA AUTOPEL) e Z (VENDEDOR (CADASTRO)) com os relatórios do TOTVS do dia e atualizar as datas.

**Script:** `avulsos/status_autopel/confere_lista_status.py LISTA.xlsx SAIDA.tsv DD/MM/AAAA`
- Vínculo de cada linha: a raiz do CNPJ das colunas F e H, mais o cliente citado na coluna AA ("COMO FOI ACHADO").
- Datas: Ultimo faturamento, FAT da semana e Pedidos emitidos já faturados (com nota e data de faturamento). Pedido em
  aberto não conta como compra.
- A data que já estava na lista vale quando é mais nova: veio das bases de faturamento, com nota que o relatório não traz.
- Z = carteira do cadastro do cliente da compra mais recente. Sem compra, é a carteira-pessoa mais comum entre os clientes
  da raiz. Se ninguém tiver carteira-pessoa, mostra a carteira como está no cadastro.

**Resultado:**
- W: as 101 continuam INATIVO, e nenhuma rede comprou desde a gravação anterior.
- Y: todas as datas foram confirmadas. Em 2 linhas a lista tinha uma data das bases que o relatório não tem, e essa data foi
  mantida.
- Z: 3 linhas estavam vazias e foram preenchidas com a carteira do cadastro. Em 5 linhas a rede tem clientes (lojas) em
  carteiras diferentes: a lista mostra uma delas, a conferência mostra todas, e nada foi trocado.
- Gravação: só as 3 células da Z, pelo XML (`gravar_celulas`), com backup no scratchpad. Na conferência célula a célula,
  só essas 3 mudaram.
- A planilha de conferência foi para a pasta Downloads do usuário (tem nomes, fora do git).

**Lição:** a coluna "VENDEDOR (CADASTRO)" mostra a carteira como está no cadastro, mesmo quando não é pessoa. O filtro de
"não é pessoa" serve só para escolher entre várias carteiras.

**Decisão do usuário (2ª parte):** manter todas as redes como INATIVO e excluir da lista a linha da Zara Home, porque o
grupo dono dela (a mesma empresa da Zara) compra bobinas da Autopel. A exclusão foi feita pelo Excel (COM) numa cópia.
Ficaram 100 redes, e as demais linhas conferem com o original.
