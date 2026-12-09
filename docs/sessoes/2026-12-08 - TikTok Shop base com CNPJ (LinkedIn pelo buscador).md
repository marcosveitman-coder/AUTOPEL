# 2026-12-08 — TikTok Shop, base com CNPJ: decisores no LinkedIn pelo buscador

## Pedido
Base nova `Downloads\renato ticktok.xlsx` (aba "Leads + CNPJ", 3.169 lojas com CNPJ, sócios e confiança Alta/Média/Baixa).
Mapear CEO, diretor e gerente com link do perfil do LinkedIn, no mesmo modelo da base de 27/11.

## Decisões do usuário
- Escopo: **prioridade A com CNPJ de confiança Alta (281 lojas)**; o resto fica para depois (limite do LinkedIn).
- Gravar em **6 colunas novas na própria aba "Leads + CNPJ"** (U–Z: nome/LinkedIn de CEO, diretor e gerente).
- O usuário pediu para criar uma conta nova no LinkedIn para as buscas: recusado (perfil falso / contornar limite; cadastro
  passa por verificação e aceite de termos). Oferecidas: conta existente, conta paga, busca pública.
- Pediu a busca pelos buscadores, copiando os links do LinkedIn.

## O que foi feito
- `tiktok_shop/linkedin_lista_cnpj.py`: lista das lojas (nome da loja/fantasia/razão, sócios por qualificação, UF).
- Claude in Chrome sem navegador conectado; navegador do app não usado (o usuário pediu buscador).
- Bing por script ignora `site:` (só traz lojas e dicionários); Firecrawl sem crédito no dia. **WebSearch com
  `allowed_domains: ["linkedin.com"]`** traz perfis `linkedin.com/in/...` com nome e empresa: uma busca por loja (ou 3–4
  nomes pequenos juntos com OR). O WebSearch às vezes se recusa a buscar nome de pessoa: buscar pelo nome da loja.
- Aceito só perfil que cita a loja/empresa ou que é do sócio do QSA com nome raro. **Marca famosa: conferir a razão social**
  — "Contém1g" da base era um revendedor na BA (perfil retirado); Shiseido, Mantecorp (Cosmed), FutFanatics, Baggio Café,
  Café Italle e Simple Organic eram as empresas de verdade. Lojas com nome de marca e CNPJ de revendedor (Lancôme,
  Maybelline, Primark) não foram buscadas pela marca.
- Gravação: `tiktok_shop/grava_li2.py` (XML da aba, backup em `tiktok_shop/dados/backup_li2`, local). Conferido: só
  `sheet3.xml` mudou, 0 células de A–T diferentes, Excel abre.

## Números
- 281 lojas pesquisadas; **11 lojas com perfil**: 4 CEOs, 2 diretores, 5 gerentes (links em V, X e Z).
- U preenchida em 255 lojas (sócio do QSA) e W em 52 (2º sócio), mesmo sem link.

## Pendências
- As outras 2.105 lojas Alta/Média (B, C e A Média) não foram pesquisadas.
- Rendimento baixo pelo buscador (~4%): loja pequena quase não tem perfil indexado. A busca logada no LinkedIn (base de 27/11)
  rendeu ~12%.
