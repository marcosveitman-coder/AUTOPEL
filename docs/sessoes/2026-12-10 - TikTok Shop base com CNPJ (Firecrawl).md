# 10/12/2026 — TikTok Shop, base com CNPJ: decisores no LinkedIn pelo Firecrawl

## Pedido
Continuar a base "Leads + CNPJ" (planilha de lojas do TikTok Shop com CNPJ e sócios, na pasta Downloads do usuário):
CEO, diretor e gerente + link do LinkedIn, usando o Firecrawl. O usuário perguntou se precisa logar no LinkedIn: não, o
Firecrawl busca páginas públicas indexadas. Escopo escolhido: prioridade A + confiança Alta ainda sem perfil (270 lojas).

## Como foi feito
- `firecrawl_search`, `site:linkedin.com/in "<loja>" OR "<sócio>"` (às vezes + UF/cidade), limit 5, só web.
- Fila `dados/li3_fila.json` ordenada pela receita mensal estimada; lojas com nome de marca famosa ficaram fora
  (revendedores, conferido pela razão social).
- Aceito: perfil que cita a loja com cargo atual, ou sócio do QSA com sobrenome raro; UF conferida.
- Recusados: homônimos de outra UF, representante comercial da marca, distribuidor, empresa de outro ramo com o mesmo nome,
  grupo de cosméticos com marca igual mas razão social diferente.

## Entrega
- Colunas U–Z da aba "Leads + CNPJ" regravadas (`grava_li2.py`): agora 18 lojas com perfil (8 CEO, 5 diretor, 8 gerente),
  7 a mais que em 08/12. As outras linhas do escopo têm o nome do sócio do QSA, sem link.
- Conferência: só `sheet3.xml` mudou, 0 diferença em A–T, Excel abre (U1 = "Nome CEO").
- Backup antes da gravação em `tiktok_shop/dados/backup_li2/` (local).

## Números
- 65 lojas pesquisadas nesta passada (fila de ~265), ~7 achados: rendimento ~1 a cada 10 buscas.
- Créditos do Firecrawl usados no dia: cerca de 90–100.

## Pendente
- ~200 lojas da fila sem busca (muitas MEI com nome genérico ou sócio estrangeiro, rendimento baixo esperado).
  Continuar com `li3_fila.json` − `li3_feitos.json` quando houver créditos.

## Lições
- Loja pequena de moda quase não tem perfil no LinkedIn; acerta mais loja com marca própria e equipe (cosméticos, casa).
- Busca vazia não cobra crédito: nomes raros podem ir sozinhos, sem OR.

## Continuação em 11/12 (fila finalizada a pedido do usuário)
- A tarefa agendada diária foi **pausada** (o usuário pediu para terminar a lista na hora).
- Mais 176 lojas pesquisadas, com buscas agrupadas (3–4 lojas por busca com OR; busca vazia não cobra). ~100 créditos.
- +9 lojas com perfil: agora **27 lojas** com link (13 CEO, 7 diretor, 10 gerente) das 281 do escopo.
  Três aceitas pelo sócio do QSA com perfil de outra empresa ou cargo genérico ficaram com o cargo marcado "conferir"
  ou "sócio no QSA".
- **Sem busca: 24 lojas** de nome genérico (ex.: uma palavra comum, "Modas <nome>", franquia) e sócios com nome
  estrangeiro muito comum; resultado esperado nulo. Ficam em `li3_fila.json` − `li3_feitos.json`.
- Gravação conferida: só `sheet3.xml` mudou, A–T iguais ao backup de 11/12.
- Lição: agrupar lojas com OR na mesma busca rende igual e gasta 3–4× menos créditos.

## 11/12 (tarde) — nomes do QSA para a base inteira
- O usuário achou fraco o resultado (poucos links). Explicado: só 281 lojas (A/Alta) tinham sido pesquisadas e loja
  MEI de moda quase não tem LinkedIn indexado no Google.
- Pedido 2: nome do CEO/diretor pelo QSA para todas as lojas. `linkedin_lista_cnpj.py <base> dados/li4_lista.json
  A,B,C Alta,Média,Baixa` (3.129 de 3.169 lojas; 40 sem nome utilizável) → `grava_li2.py` com a li4. Resultado:
  nome do CEO em 2.670 linhas (antes 256), diretor em 687; links inalterados (13 CEO, 7 dir, 10 ger).
  Conferido: só `sheet3.xml` mudou, A–T iguais, nenhuma célula de U–Z perdeu valor, Excel abre.
  Lojas de confiança Baixa podem ter o sócio de outra empresa (a coluna de confiança fica na planilha).
- Pedido 1 (teste da busca interna de pessoas do LinkedIn, HarvestAPI `linkedin/search-profiles` pelo Firecrawl,
  ~2 créditos por busca): **não rodou** — créditos do dia esgotados (HTTP 402). 20 lojas de teste (todas negativas no
  Google) em `dados/li5_teste.json`. O agendamento automático foi bloqueado pela permissão; rodar quando o usuário pedir,
  depois que os créditos renovarem (~09:00).

## 11/12 (fim) — contatos diretos
- Pedido: enriquecer para chegar rápido nas pessoas. A coluna "E-mail Receita" estava vazia nas 3.169 lojas.
- `contatos_receita.py` (cópia local da Receita, 2026-10): 2.934 de 3.031 CNPJs achados, 2.594 com e-mail.
- `grava_contatos.py`: e-mail em 2.696 linhas (R), telefone em mais 439 (Q, só vazias), WhatsApp clicável em 1.799 (AA),
  link do TikTok em 1.811 (AB), 398 e-mails marcados como provável contador (AC).
- Conferido: só `sheet3.xml` mudou; nenhuma célula fora de Q/R/AA–AC mudou; Q/R já preenchidas intactas; Excel abre.
