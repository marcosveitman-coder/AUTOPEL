# 2026-12-07 — Decisores de 15 redes de farmácia

## Pedido
Uma lista de 15 redes de farmácia, com prioridades P1, P2 e P3, veio numa imagem. Para cada rede, achar os decisores:
CEO, diretor de compras, diretor de supply, gerente de compras e gerente de supply. Primeiro olhar se o MAPA já tem o
contato; se não tiver, buscar no LinkedIn.

## Entrega
- `COMERCIAL (NOVO)\Decisores - 15 redes de farmacia (07.12.2026).xlsx`, fora do git, com 3 abas:
  - **RESUMO**: rede × 5 cargos. Verde = cargo achado; amarelo = só outro decisor (diretor comercial, coordenador…);
    cinza = nada. Traz também a coluna "Já no MAPA" e a linha "Redes com o cargo achado";
  - **DECISORES**: uma linha por pessoa (51), com rede, cargo pedido, cargo no LinkedIn, link, fonte e nível de
    confiança. Tem filtro e cabeçalho congelado;
  - **COMO FOI FEITO**: método, níveis de confiança e cuidados.
- Script: `scripts cruzamento/avulsos/mapa_final/decisores_planilha.py <cand.tsv> <saida.xlsx>`.
  - O `cand.tsv` (rede, alvo, nome, link, cargo, fonte) fica em `mapa_final/dados/contatos_2311/decisores_0712/`,
    local e fora do git, porque tem nomes.

## Como foi feito
1. Contatos que já existiam: aba "Alessandra Dayan VF", colunas P:AD (5 cargos × Nome/LinkedIn/Cargo). 5 das 15 redes já
   tinham alguém.
2. Busca pública: `site:br.linkedin.com/in "<rede>" (compras OR supply OR diretor OR CEO OR suprimentos)`, pelo
   Firecrawl. Quando não vinha nada, a busca era ampliada (sem aspas ou com o nome alternativo da rede). Também foram
   usadas notícias e páginas de RI para achar o CEO.
3. Níveis de confiança:
   - "Confirmado no perfil";
   - "Trecho do LinkedIn (conferir)";
   - "Aproximado";
   - "Notícia (sem perfil achado)".

## Números de conferência
- 51 pessoas.
- Redes com o cargo achado:
  - CEO: 8 de 15;
  - diretor de compras: 4;
  - diretor de supply: 1;
  - gerente de compras: 7;
  - gerente de supply: 6.
- Redes fracas, sem compras/supply: 4 (a rede de SP de nome "Drogão", a de ES, uma das do RJ e uma de SP com o CEO
  achado só em notícia).

## Pendente
- Aprofundar as redes fracas pela aba **Pessoas** da página da empresa no LinkedIn, na conta do usuário. Ir devagar
  (regras no CLAUDE.md).
- Se o usuário pedir, gravar os contatos novos na Alessandra Dayan VF P:AD.

## Lições
- Rede pequena/regional quase não tem diretor de supply no LinkedIn: o cargo costuma ser "gerente de compras e
  suprimentos" ou "diretor comercial". A planilha põe essas pessoas como "outro decisor" e não força o cargo.
- O título do perfil pode estar desatualizado (pessoa que mudou de rede): marcar "conferir".

## 2ª parte: aprofundar as 4 redes fracas
- **LinkedIn pela conta do usuário não funcionou no navegador embutido**: o usuário entrou e o feed abriu, mas na página
  seguinte o LinkedIn voltou para a tela de login. Isso aconteceu 3 vezes, e a sessão não fica salva.
- O que funcionou foi a busca pública com mais palavras de cargo:
  - `site:br.linkedin.com/in "<rede>" (compras OR comprador OR suprimentos OR logística OR diretor OR sócio)`;
  - a busca "<rede>" + "CEO" em notícias (Abrafarma Talks, jornais locais e o QSA para os sócios).
  Os créditos diários do Firecrawl acabaram no fim.
- +12 pessoas, total de 63. CEO em 10 de 15 redes e gerente de supply em 8 de 15. As 4 redes fracas agora têm CEO ou sócio
  e alguém de compras: coordenador, comprador ou gestor de abastecimento.
- Um perfil de gerente de compras apareceu na busca, mas a pessoa já tinha saído da rede (o título atual era de outra
  empresa). Ficou fora. Sempre conferir o título atual, e não só a experiência listada.

## 3ª parte: busca pela conta do LinkedIn (07/12, mesmo dia)
- O login no navegador embutido **funcionou na 3ª tentativa**. Duas coisas mudaram:
  1. o usuário entrou pela tela de login aberta no painel;
  2. as trocas de página foram feitas **por dentro da página** (`location.href` via JavaScript), e não pela navegação da
     ferramenta, que derrubava a sessão.
  O Chrome do usuário não tinha sessão do LinkedIn. O Edge não pode ser operado.
- O LinkedIn pediu uma tela de cadastro ("qual é a sua localidade?"). Quem preencheu foi o usuário.
- 17 buscas de pessoas (`/search/results/people/?keywords="<rede>" <cargo>`), com 10 s entre elas. O extrator fica no
  localStorage (`__x`) e lê nome, título e o campo "Atual" de cada cartão. Usar uma palavra de cargo por busca: com OR
  vêm muitos CEOs de outras empresas.
- +12 pessoas, total de 75. Novo nível de confiança: "Cargo atual (busca na conta do LinkedIn)".
- CEO em 12 de 15 redes, gerente de supply em 9 e gerente de compras em 8. A Drogaria Moderna continua sem diretoria.

## 4ª parte: dentro do MAPA, com links por nível
- Pedido: colocar tudo no **MAPA MERCADO V2.xlsm**, numa aba com a data de hoje, sem arquivo separado, e com os links do
  LinkedIn numa coluna para cada nível hierárquico.
- Entrega: aba **"DECISORES 07.12.2026"**, no fim do MAPA.
  - Cabeçalho na linha 6. As linhas 1–3 têm o título, como ler e a legenda das marcas.
  - A–D: prioridade, rede, nº de lojas e UF.
  - 4 grupos de Nome | Cargo | LinkedIn: CEO/SÓCIO (E–G), DIRETORIA (H–J), GERÊNCIA (K–M) e COORDENAÇÃO/COMPRADOR (N–P).
  - Rede com mais de uma pessoa no mesmo nível ganha mais linhas (37 linhas para 75 pessoas). Compras e supply vêm
    primeiro.
  - 68 hiperlinks. 7 pessoas vieram de notícia e estão como "perfil não achado".
  - Marcas no cargo: [conferir], [notícia; conferir] e [já no MAPA].
  - Tem filtro e painel congelado.
- Scripts:
  - `mapa_final/decisores_mapa.py` (cand.tsv → grade.tsv, local);
  - `mapa_final/decisores_grava.ps1`, que grava numa cópia pelo Excel com macros desligadas e eventos parados.
- Conferência:
  - valores de todas as outras abas iguais ao backup (só entrou a aba nova);
  - teste da macro do duplo clique com 390/390 OK;
  - MAPA conferido pelo hash antes da troca (o usuário o salvou às 13:13).
- A planilha separada foi apagada, a pedido do usuário. Há uma cópia no %TEMP%\dec.

## 5ª parte: lojas próprias × franquia/associação (coluna A da aba DECISORES)
- O usuário criou a coluna A ("lojas proprias OU franquias/ associaçoes"). Ela foi preenchida nas linhas 7–43 com a
  classificação e a evidência.
- Método:
  1. sites e imprensa do setor (Giro News, Mercado & Consumo, Brazil Journal, sites das redes);
  2. **Receita, cópia local**: `mapa_final/modelo_redes_receita.py` conta as lojas ativas (CNAE de farmácia/perfumaria) com
     o nome da rede no fantasia, agrupadas pela raiz do CNPJ. Quase tudo numa raiz (ou em poucas do grupo) = lojas
     próprias. Dezenas de raízes com 1 loja cada = associação/franquia. Roda em cerca de 10 min.
- Resultado:
  - 12 redes de lojas próprias;
  - Drogaria Total é **associação**: 148 lojas em 132 CNPJs, Grupo Total com a cooperativa Coopertotal;
  - Grupo Tapajós é **misto**: lojas próprias + franquias Flexfarma;
  - Farma Ponte tem lojas próprias em 14 CNPJs do grupo familiar, marcada para conferir;
  - **Lojas REDE não é drogaria**: é uma rede de perfumaria e beleza de MG.
- Armadilhas da contagem pelo nome:
  - nomes genéricos (Rosário, Farmalife, Venâncio) pegam farmácias homônimas de 1 loja; olhar só as raízes grandes;
  - redes cujas lojas têm outro nome fantasia (Tapajós: Santo Remédio/FarmaBem; A Nossa Drogaria) dão 0 e precisam da
    notícia.
- Gravação: `decisores_coluna.ps1` (só a coluna A) numa cópia. Conferência: só 37 células da coluna A mudaram, nenhuma
  outra aba mudou, macro com 390/390 OK.
