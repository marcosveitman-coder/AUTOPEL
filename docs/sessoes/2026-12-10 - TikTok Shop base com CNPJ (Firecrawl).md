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
