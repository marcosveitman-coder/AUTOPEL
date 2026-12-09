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

---

## Parte 6 (08/12/2026) — complemento com as redes da "Alessandra Dayan VF" filtrada

**Pedido:** completar a aba DECISORES 07.12.2026 com as redes de farmácia e os possíveis contatos das linhas **visíveis** da
"Alessandra Dayan VF", sem mexer no filtro dela.

**Filtro encontrado na VF:** cabeçalho na linha 8, autofiltro D8:O558, com STATUS AUTOPEL = INATIVO ou NÃO É CLIENTE e
SEGMENTO = DROGARIA. Ficam **24 redes visíveis**. Cinco já estavam na aba: Drogal, Nissei, d1000, Venâncio e Redepharma
(na VF aparece como "PEDPHARMA; REDEBELLA"). **Entraram 19 redes novas.**

**Como foi feito:**
- os contatos que já estavam na VF (colunas P:AD) entram marcados com [já no MAPA];
- os outros vêm da busca pública `site:br.linkedin.com/in "<rede>" + cargos`, pelo Firecrawl (créditos renovados), e ficam marcados com [conferir];
- uma pessoa da VF que faltava numa rede já existente (compras da Redepharma) entrou num espaço vazio da coordenação, na linha 30;
- cargos antigos ficaram fora: o diretor da Afiminas de 2016–2018 e o gerente da Nossa Rede de 2012–2015, que estavam na VF;
- perfis genéricos com o nome da empresa (UAI Farma, Nossa Rede) também ficaram fora.

**Entrega:**
- MAPA MERCADO V2, aba DECISORES 07.12.2026: **linhas 44–78** (35 linhas, 19 redes, 67 pessoas). Na aba toda são 136 hiperlinks.
- PRIORIDADE = "VF" + a letra do porte da VF (A–D).
- Coluna A = REDE PRÓPRIA ou ASSOCIAÇÃO / FRANQUIA, com a classificação da VF. Para essas redes não houve pesquisa na Receita.
- O filtro da aba vai até B6:Q78, e o título da B1 foi atualizado.
- A Afiminas ficou sem nome: a busca só trouxe consultores e marketing.

**Conferência:**
- só a aba DECISORES mudou (`difere.py`);
- o filtro da VF está igual (o XML do autoFilter é idêntico);
- teste da macro: 390/390 OK;
- o MAPA não tinha mudado desde o backup e estava fechado quando foi trocado.

**Scripts:**
- `mapa_final/decisores_mapa.py`: o 3º argumento opcional é o TSV de redes (prior, chave, nome, lojas, uf, modelo);
- `mapa_final/decisores_anexa.ps1` (novo): acrescenta redes no fim da aba que já existe e põe pessoas extras numa coordenação vazia.

**Dados locais (fora do git):** em `dados/contatos_2311/decisores_0712/`, os arquivos `redes_vf_0812.tsv`, `cand_vf_0812.tsv`,
`grade_vf_0812.tsv` e `extra_vf_0812.tsv`.

**Pendente / cuidado:**
- os cargos marcados [conferir] vêm do trecho da busca;
- "Gerente" de rede associativa pode ser gerente de loja (Capilé, Drogamais);
- o CEO/presidente da Drogaria Araujo não apareceu na busca.

---

## Parte 7 — aba própria de uma rede: DROGAL (08/12/2026)

**Pedidos:**
1. buscar os perfis de compradores e decisores da Drogal e os links do LinkedIn deles;
2. criar uma aba **DROGAL** no MAPA com a tabela.

**Busca:** Firecrawl com `site:br.linkedin.com/in "Drogal"` mais grupos de cargos (comprador/compras/suprimentos;
diretor/gerente/CEO/head; coordenador/supervisor/logística/operações; supply/categorias), além de notícias para achar o diretor.
- Resultado: **27 pessoas** em 4 níveis. **5 já estavam** na DECISORES 07.12.2026 e **22 são novas**.
- O diretor administrativo (que também preside a associação do setor) aparece em notícias, mas o perfil dele no LinkedIn
  não foi achado.
- Ficaram de fora: gerentes de loja, farmacêuticos e auxiliares.
- O cargo foi lido no resumo do perfil e precisa ser conferido antes da abordagem.

**Entrega:** aba **DROGAL** no fim do MAPA MERCADO V2 (69 abas no total).
- Título nas linhas 1–3 e cabeçalho na linha 5: NÍVEL | NOME | CARGO | LINKEDIN | FOCO AUTOPEL | JÁ NA DECISORES | FONTE.
- 27 linhas e 26 hiperlinks, com filtro e o painel congelado em C6.
- **FOCO AUTOPEL = SIM** quando o cargo é de suprimentos, não medicamentos, logística ou despesas.

**Conferência:**
- `difere.py`: só a aba DROGAL é nova e nenhuma outra aba mudou;
- o filtro da VF está igual;
- macro: 390/390 OK;
- o MAPA estava fechado e sem mudança desde o backup quando foi trocado.

**Script:** `mapa_final/decisores_aba_rede.ps1` (novo). Ele cria a aba de uma rede a partir de um TSV com
nivel | nome | cargo | link | fonte | ja_no_mapa. Serve para outras redes.

**Dados locais (fora do git):** `dados/contatos_2311/decisores_0712/drogal_0812.tsv`.

---

## Parte 8 — aba da rede Drogarias Nissei (08/12/2026)

**Pedido:** fazer para a Nissei o mesmo que foi feito para a Drogal: buscar compradores e decisores com o link do LinkedIn
e criar uma aba "Drogarias Nissei" com a tabela.

**Busca:**
- Firecrawl com `site:br.linkedin.com/in "Nissei"` mais grupos de cargos.
- A página **Diretoria** do site de RI da Nissei (empresa aberta) dá a diretoria oficial com a área de cada diretor. O
  **CFO responde também por compras indiretas**, ou seja, materiais de uso e consumo.
- No meio da busca os créditos do Firecrawl acabaram; ele volta no dia seguinte, com o crédito diário. O resto da busca
  foi feito pelo WebSearch com `allowed_domains: ["linkedin.com"]`.
- Resultado: **33 pessoas**:
  - diretoria: 7 (3 sem perfil localizado);
  - gerência: 9;
  - coordenação: 7;
  - compradores: 10.
- **6 já estavam** na DECISORES 07.12.2026.
- Ficaram de fora:
  - ex-funcionários (o trecho mostra que saíram em 2026);
  - gerentes de loja e farmacêuticos;
  - perfis sem cargo legível.
- Os perfis com "Farmacias e Drogarias Nissei" (nome antigo) estão marcados com [data a conferir].

**Entrega:**
- aba **Drogarias Nissei** no fim do MAPA (70 abas no total), com 33 linhas e 30 links;
- mesmo layout da DROGAL.
- O FOCO AUTOPEL agora também pega "indiretas" e "supply".

**Conferência:**
- só a aba nova difere;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde o backup quando foi trocado.

**Dados locais:** `dados/contatos_2311/decisores_0712/nissei_0812.tsv`.

**Lição:** para empresa de capital aberto, a página de diretoria do site de RI é a melhor fonte de decisores: é oficial e
diz a área de cada diretor.

---

## Parte 9 — aba da rede DROGARIA TOTAL (08/12/2026)

**Pedido:** fazer a mesma aba para a Drogaria Total. O usuário escolheu o "caminho 1": seguir sem o Firecrawl (sem crédito
até 09/12 ~9h) e buscar pelo WebSearch com `allowed_domains: ["linkedin.com"]`. Há mais 13 redes pela frente, uma por pedido.

**O que muda numa rede associativa:**
- o Grupo Total administra as bandeiras Drogaria Total e Total Popular;
- as compras, a armazenagem e a distribuição centrais ficam na **Coopertotal**, a cooperativa de compras em Jardinópolis-SP;
- quem decide compra para a rede está na Coopertotal, e as lojas são de associados;
- o gerente de compras de uma associada (ex.: loja de Barretos) pode comprar só para ela.

**Resultado:** 12 pessoas, 6 já na DECISORES:
- diretoria (6): presidente pelas notícias (sem perfil);
- gerência (4): 2 da Coopertotal, achados só na lista de funcionários da página da empresa, com o link da lista;
- compradores (2): a compradora da Coopertotal e o analista de estoque.

Ficaram de fora:
- a **Total Distribuidora** (Fortaleza), que usa "#GrupoTotal", mas é outra empresa;
- os ex-funcionários.

**Entrega:** aba **DROGARIA TOTAL** no fim do MAPA (71 abas), com 12 linhas e 11 links.

**Mudança no script:** o FOCO AUTOPEL ganhou "central de compras".

**Conferência:**
- só a aba nova difere;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde a gravação da Nissei.

**Dados locais:** `dados/contatos_2311/decisores_0712/total_0812.tsv`.

**Lição:** em rede associativa, procurar a **central de compras ou cooperativa** da rede (Coopertotal, Febrafar…). É lá
que estão os compradores, e não nas lojas.

---

## Parte 10 — aba da REDE D1000 (PROFARMA) (08/12/2026)

**Pedido:** a mesma aba para a d1000, o varejo da Profarma (Drogasmil, Farmalife, Tamoio e Rosário). A busca foi pelo
WebSearch com `allowed_domains: ["linkedin.com"]`, porque o Firecrawl estava sem crédito.

**Resultado:** 11 pessoas, 5 já estavam na DECISORES. Rede com poucos perfis públicos com cargo legível.
- **Diretoria (7):**
  - CEO;
  - presidente do conselho;
  - diretor comercial;
  - diretor de operações e expansão;
  - CFO/COO do grupo, marcado [aproximado];
  - diretor de TI do grupo;
  - diretora financeira e de RI de 2023, sem perfil, a conferir.
- Supply: 1 gerente e 1 coordenador.
- 1 coordenador de operações.
- 1 pessoa do time de marcas exclusivas, que negocia com fornecedores.

**Saída de diretor:** o diretor comercial que estava na DECISORES 07.12.2026 publicou que **saiu da d1000**. Ficou fora
da aba nova. **A linha dele na DECISORES não foi alterada**, e o usuário foi avisado.

**Site de RI da d1000:** `ri.d1000varejofarma.com.br` não abre por curl nesta rede (código 000).

**Entrega:** aba **REDE D1000 (PROFARMA)** no fim do MAPA (72 abas), com 11 linhas e 10 links.

**Conferência:**
- só a aba nova difere;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde a gravação da Drogaria Total.

**Dados locais:** `dados/contatos_2311/decisores_0712/d1000_0812.tsv`.

---

## Parte 11 — aba da DROGARIA VENANCIO (08/12/2026)

**Pedido:** a mesma aba para a Venancio. A busca foi pelo WebSearch com `allowed_domains: ["linkedin.com"]`.

**Resultado:** 14 pessoas, 6 já estavam na DECISORES.
- **Diretoria (7):**
  - presidente e fundador;
  - 2 diretores da família;
  - diretor comercial/supply;
  - diretor de operações e vendas;
  - **diretor de logística** (3 CDs);
  - finanças, marcado [aproximado].
- **Gerência (4):** 2 de compras, 1 de supply e estoque, 1 financeiro.
- **Supervisores (2):** planejamento de demanda e abastecimento; logística.
- **Comprador sênior (1).**
- Ficaram de fora:
  - ex-funcionários (um gerente de produto que foi para outra empresa; um ex-líder de logística);
  - o diretor comercial citado numa matéria de 2023, que parece ter sido substituído.

**Entrega:** aba **DROGARIA VENANCIO** no fim do MAPA (73 abas), com 14 linhas e 14 links.

**Conferência:**
- só a aba nova difere;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde a gravação da d1000.

**Dados locais:** `dados/contatos_2311/decisores_0712/venancio_0812.tsv`.

---

## Parte 12 — conferência da empresa atual nas abas sem Firecrawl (08/12/2026)

**Pedido:** conferir as abas feitas sem o Firecrawl (DROGARIA TOTAL, REDE D1000 (PROFARMA) e DROGARIA VENANCIO) com o
método novo: buscador para achar a pessoa e Jina Reader (`r.jina.ai/<url>`) para ler a empresa atual do perfil.

**O Jina não serve em escala para o LinkedIn.**
- Ele leu o 1º perfil de cada lista: o título "Nome - Empresa | LinkedIn" e o link `topcard-current-company`.
- Depois disso o LinkedIn manda para a tela de login, mesmo com `x-no-cache` e pausa de 25 s.
- Ele confirmou só 3 pessoas (`mapa_final/jina_empresa_atual.py`).
- A conferência das outras foi feita pelo buscador (WebSearch). Uma busca por pessoa: "nome" + rede, com
  `allowed_domains: ["linkedin.com"]`. Também valem notícias e sites de mercado para quem é diretor de empresa aberta.
- Vale como prova:
  - o título do perfil com a rede;
  - a experiência "até o momento";
  - uma notícia recente.

**Resultado:**

| Aba | Confirmados | Não confirmados |
|---|---|---|
| DROGARIA TOTAL | 6 | 6 |
| REDE D1000 | 11 | 2 |
| DROGARIA VENANCIO | 13 | 1 |

- Na Total, os não confirmados são:
  - o presidente de notícia antiga;
  - 2 perfis que o buscador não acha;
  - um homônimo (consultor agro);
  - 2 nomes sem perfil próprio.
- Na d1000:
  - o "diretor comercial" tem no perfil o título de **gerente** de produto do varejo (marcas exclusivas) e passou para a
    gerência;
  - **entraram 2 pessoas** achadas na conferência: o vice-presidente da rede e um gerente de planejamento de demanda do
    grupo (supply; pode ser da distribuição).
- Ninguém foi tirado: quem não foi confirmado ficou na aba, marcado.

**Entrega:** as 3 abas foram regravadas no mesmo lugar, com a coluna nova **H "CONFERÊNCIA DA EMPRESA ATUAL"**:
- verde = confirmado;
- vermelho = NÃO CONFIRMADO;
- nota na A4.

O `decisores_aba_rede.ps1` ganhou:
- a 7ª coluna opcional no TSV (`conferencia`);
- `-Substituir`, que limpa a aba e regrava no mesmo lugar.

**Conferência:**
- só as 3 abas diferem;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde a gravação da Venancio.

**Dados locais:** `*_0812_conf.tsv` e `jina_*.tsv` em `dados/contatos_2311/decisores_0712/`.

**Lição:** o Jina Reader lê bem páginas abertas, mas não perfis do LinkedIn em série. Para conferir a empresa atual, o
caminho é o buscador. Para muitas pessoas, use o Firecrawl ou a conta do usuário, devagar.

---

## Parte 13 — abas de 10 redes de uma vez (08/12/2026)

**Pedido:** uma aba por rede, com compradores e decisores e o link do LinkedIn, para estas redes:
FARMA PONTE, DROGÃO SUPER, DROGARIA MODERNA, DROGARIA MINAS BRASIL, GRUPO TAPAJOS, REDEPHARMA, A NOSSA DROGARIA,
FARMACIA SANTA LUCIA, FARMACIAS VALE VERDE e FARMACIAS LOJAS REDE. Os nomes das abas são os do usuário.

**Método:**
- 2 a 3 buscas por rede (WebSearch, `allowed_domains: ["linkedin.com"]`, cargos de diretoria, compras, supply e
  logística), mais notícias para CEO e sócios;
- as pessoas que já estavam na aba DECISORES 07.12.2026 foram aproveitadas e marcadas;
- conferência da empresa atual pelo buscador, uma busca por pessoa ou por grupo de nomes da mesma rede.

**Resultado:** 64 pessoas no total, de 3 a 8 por rede. 36 confirmadas (perfil, post ou notícia) e 28 não confirmadas, que
ficaram marcadas em vermelho.
- Saíram da lista as pessoas cujo perfil atual é de outra empresa (por exemplo, um gerente regional que hoje está em
  outra rede e um gerente de supply que hoje está na indústria).
- **Lojas REDE** é rede de perfumaria e beleza em BH, e não drogaria. Isso está avisado no título da aba.
- **Grupo Tapajós:** varejo (Santo Remédio, FarmaBem, FlexFarma) e atacado (Tapajós Distribuidora). O comprador do
  atacado está marcado como tal.
- Os nomes que o buscador não acha são, quase todos, perfis pequenos que vieram da DECISORES. Dá para refazer a
  conferência pelo Firecrawl quando os créditos voltarem.

**Entrega:** 10 abas novas no fim do MAPA (83 abas), com o layout da DROGAL e a coluna H de conferência.

**Conferência:**
- só as 10 abas novas diferem;
- o filtro da VF está igual;
- macro: 390/390;
- o MAPA estava fechado e sem mudança desde a gravação da parte 12.

**Dados locais:** `dados/contatos_2311/decisores_0712/lote_0812/*.tsv`.

**Lição:** o buscador trata OR entre nomes de forma fraca. Para conferir pessoas, faça uma busca por pessoa, com nome e
rede. Rede pequena tem pouco perfil público, e o que sobra é post da empresa, notícia e QSA.

---

## Parte 14 — revisão geral das 15 redes (08/12/2026, noite)

**Pedido:** revisão geral das 15 abas de decisores, acrescentando pessoas correlacionadas com cargo interessante.

**Método:**
- o Firecrawl estava sem créditos, então usamos só o buscador (WebSearch com domínio linkedin.com);
- uma busca de compras, suprimentos e logística por rede, mais buscas por nome para os perfis que apareceram;
- conferência das 15 listas entre si: nomes e links repetidos, links fora do padrão, cargo vazio e caracteres quebrados.

**Resultado:**
- 163 pessoas, sem repetição entre redes. Os únicos links fora do padrão (página "pessoas" da Coopertotal) são propositais.
- Entraram 3 pessoas:
  - Drogão Super: compradora de suprimentos da distribuidora do mesmo grupo;
  - Lojas REDE: superintendente comercial e gerente comercial.
- Nenhuma troca de empresa nova. O gerente regional que tinha saído da Moderna continua na Venancio.
- **Achado:** a Drogaria Moderna (Volta Redonda) pertence ao grupo OFS RJ. Um post antigo de funcionário da Moderna cita um diretor
  com o mesmo nome do diretor da A Nossa Drogaria. Ficou fora da aba da Moderna até ser confirmado.
- O caractere quebrado na aba com "Ã" era só do terminal: a célula está certa (U+00C3).

**Gravação:** as duas abas foram regravadas com `decisores_aba_rede.ps1 -Substituir`. Conferência: só essas abas mudaram, o filtro
da VF está igual e a macro passou (390/390).

**Lição:** para checar acento numa célula, ver o código do caractere e não o que o terminal mostra (o console do Git Bash não mostra
o "Ã").

---

## Parte 15 — coluna "TIPO DA REDE" nas 15 abas (08/12/2026, noite)

**Pedido:** distinguir, em cada aba de decisores, se a rede é de lojas próprias, franquia ou associação/cooperativa.

**Fontes:**
- coluna TIPO e contagem na Receita (estabelecimentos nas raízes da rede) da aba "FARMACIA VF";
- notícias;
- para 2 redes fora da VF, a contagem na cópia local da Receita (estabelecimentos ativos da raiz, ~4 min para varrer os 10 zips).

**Resultado:**
- 12 redes de lojas próprias;
- 1 associação/cooperativa (rede associativa com central de compras);
- 1 mista: bandeiras próprias e uma bandeira franqueada desde 2021;
- 1 marcada como "a conferir": a rede de perfumaria tem só 11 lojas ativas no CNPJ principal contra ~80 anunciadas, e o resto está
  em outros CNPJs. Não achamos menção a franquia.

**Script:** `decisores_aba_rede.ps1` ganhou `-Tipo "texto"`. A coluna "TIPO DA REDE" vira a última e se repete em todas as linhas
(para o filtro). Os textos ficam no `lote_0812/tipos.tsv` (local). **Ao regravar uma aba com `-Substituir`, passar o `-Tipo`**: sem
ele, a coluna some.

**Conferência:**
- só as 15 abas mudaram;
- o filtro da VF está igual;
- macro: 390/390.

**Lição:** no PowerShell, `$arr[$i, $x - 1]` é lido como `($i, $x) - 1` e dá erro de `op_Subtraction`. Usar `$arr[$i, ($x - 1)]`.


## Parte 16 — conferência das pessoas "NÃO CONFIRMADO" pelo Firecrawl (09/12/2026, tarefa agendada)

(A tarefa pedia "Parte 15", mas esse número já estava em uso; esta é a seguinte.)

**O que foi feito:** as 37 pessoas que ainda estavam como "NÃO CONFIRMADO" (13 redes) foram conferidas. As 27 com link foram
lidas com `firecrawl_scrape` (formato `summary`, que na maioria dos casos custa 0 crédito; 5 caíram no provedor pago, 10 créditos
cada). As 10 sem link foram buscadas com `firecrawl_search` (2 créditos cada).

**Resultado:** 30 confirmadas, 1 removida, 6 mantidas como "NÃO CONFIRMADO".
- Confirmadas por rede: Drogaria Total 6, d1000 2, Venancio 1, Drogão Super 2, Farma Ponte 1, Lojas Rede 2, Minas Brasil 2,
  Moderna 2, A Nossa Drogaria 2, Redepharma 1, Santa Lúcia 3, Tapajós 2, Vale Verde 4.
- Removida: 1 (Redepharma; o perfil mostra cargo administrativo, não de compras).
- Mantidas: Farma Ponte 2, A Nossa Drogaria 1, Santa Lúcia 2, Vale Verde 1 (empregador atual do perfil não ficou claro,
  perfil com dados incoerentes, post de despedida da empresa ou só cadastro de terceiros).
- Ajustes de cargo/nível em 7 confirmadas (cargo atual diferente do que estava na aba) e 4 links novos.

**Gravação:** as 13 abas com mudança foram regravadas numa cópia com `decisores_aba_rede.ps1 -Substituir -Tipo` (a coluna
"TIPO DA REDE" foi mantida) e a cópia substituiu o MAPA depois de backup e de conferir que o arquivo estava fechado e igual ao
backup. Conferência: 15 outras abas comparadas célula a célula (0 diferenças), autoFilter da "Alessandra Dayan VF" igual, macro 390/390 OK.

**Lições:**
- O Firecrawl `scrape` com `formats: ["summary"]` de perfil do LinkedIn devolve cargo e empresa atuais de forma compacta e quase sempre
  grátis; o markdown completo custa 10 créditos e tem ~4 mil tokens por perfil.
- Rodar o `decisores_aba_rede.ps1` em lote numa só chamada travou uma vez no fim do salvamento de uma aba (Excel parado sem erro).
  Rodar com `Start-Process` e tempo limite, e encerrar só o Excel desse lote (o usuário pode ter outro aberto).
- Os datalegion/summary às vezes trazem datas futuras ("dezembro de 2026" como data de carga): ignorar.

---

## Parte 17 — mais contatos da DROGARIA TOTAL pelo Firecrawl (09/12/2026)

**Pedido:** trazer mais contatos da rede Drogaria Total pelo Firecrawl e pôr na aba DROGARIA TOTAL.

**Método:** 3 buscas `site:br.linkedin.com/in` (Coopertotal; Grupo Total + cargos; compras, logística e marketing). Depois, a
leitura do perfil de cada candidato pelo Firecrawl, para ver cargo e empresa atuais. A leitura de perfil quase não gasta crédito
(fonte "datalegion"); a busca gasta 4 créditos. Os créditos acabaram na 4ª busca, porque a conferência das 9h30 usou quase tudo.

**Resultado:** a aba foi de 12 para 21 pessoas, todas com conferência pelo Firecrawl.
- Entraram 10: 1 de diretoria, 4 de gerência, 3 de coordenação e 2 de compras/logística.
- Saiu 1: a compradora da central de compras foi para outra empresa em mar/2026. Ela usava outro perfil no LinkedIn, e quem
  apontou a mudança foi a busca.
- Ficaram de fora operadores de estoque, farmacêuticos de loja e donos de lojas associadas.

**Gravação:**
- só depois que a tarefa agendada terminou de trocar o MAPA;
- `decisores_aba_rede.ps1 -Tipo ... -Substituir`.
Conferência: só a aba mudou, o filtro da VF está igual e a macro passou (390/390).

**Lição:** pessoa que troca de emprego pode abrir um perfil novo no LinkedIn. Conferir o link antigo não basta: buscar também
pelo nome + empresa.

---

## Parte 18 — enriquecer a lista: caminhos 1, 2 e 3 (09/12/2026)

**Pedido:** "o que podemos fazer para enriquecer a lista e achar mais contatos?". Foram propostos 5 caminhos e o usuário
pediu os caminhos 1, 2 e 3 na hora.

**Caminho 2 — e-mail pelo Apollo: não dá no plano gratuito.**
- O usuário aprovou gastar até 75 créditos: os 36 de diretoria e os 39 compradores com LinkedIn das 15 redes.
- O Apollo recusou o enriquecimento, tanto em lote quanto um por um: "People Enrichment needs a paid Apollo plan". Nenhum
  crédito foi gasto.
- Os 80 "lead credits" do plano Free não servem para revelar e-mail pela automação. O Apollo também tem 0 crédito de telefone.
- O Lusha está no plano free, com 4 créditos (1 por e-mail, 5 por telefone).
- **Lição:** antes de prometer e-mail ou telefone, testar 1 enriquecimento. Saldo de créditos não quer dizer que a função existe.

**Caminho 1 — busca por empresa e cargo.**
- O Firecrawl (busca `harvestapi/linkedin/search-profiles`, até 2 créditos por página) estava sem créditos até 10/12, e o
  caminho ficou para amanhã.
- Hoje foi feito pelo buscador gratuito (WebSearch com `allowed_domains: linkedin.com`), com uma busca de compras/suprimentos
  por rede.
- **Quase tudo o que apareceu já estava nas listas.** Para dados públicos, as listas estão perto do limite.
- Entraram 3 pessoas: uma gerente regional de operações (Moderna), um gerente de CRM (Redepharma) e uma pessoa de suprimentos
  (Santa Lúcia).
- Saiu a gerente de compras da Santa Lúcia, que estava como NÃO CONFIRMADO: uma publicação de despedida mostra que ela saiu.

**Caminho 3 — lojas associadas da Drogaria Total pela Receita.**
- `associadas_rede.py` lista os estabelecimentos ativos com CNAE de farmácia e a bandeira no nome fantasia ou na razão social,
  mais a cooperativa. Leva cerca de 7 min.
- Resultado: 154 lojas de 137 empresas, sendo 135 em SP. A rede diz ter mais de 600 associadas: a maioria usa na Receita o nome
  do dono e não aparece pela bandeira.
- Os sócios vêm do QSA, pela BrasilAPI (`socios_receita_qsa.py`). A tabela é montada por `associadas_tabela.py` e a aba é
  gravada por `aba_de_tsv.ps1`, que é genérico (TSV → aba no layout das abas de decisores).

**Gravação (09/12, fim da tarde):**
- Abas DROGARIA MODERNA, REDEPHARMA e FARMACIA SANTA LUCIA regravadas com as listas novas.
- Aba nova **TOTAL ASSOCIADAS**, logo depois da DROGARIA TOTAL: 154 lojas, sócios do QSA (decisor em 147) e o e-mail da Receita.
  A coluna ATENÇÃO marca as lojas fora de SP, que podem ser homônimas.
- Conferência: só essas abas mudaram, o filtro da VF está igual e a macro passou (390/390).
- O MAPA tinha sido salvo pelo usuário às 16h27, sem mudar nenhuma célula; a gravação partiu dessa versão.

**Armadilhas do Excel pelo COM (09/12):**
- Criar aba "depois da última" derrubou o Excel (RPC 0x800706BE). O `aba_de_tsv.ps1` ganhou o `-Depois "ABA"`.
- `$ref = if (...) { $wb.Worksheets.Item(...) }` faz o PowerShell desmontar o objeto, e o `Worksheets.Add` criou 15 abas vazias
  ("Planilha2…16"). Passar o `Worksheets.Item(nome)` direto no `Add`, com Count = 1. O `difere.py` pegou as abas a mais.
- `AutoFilterMode = $false` passou a dar erro numa aba com filtro; no erro, usar `AutoFilter.Range.AutoFilter()` (liga/desliga).

**Pendente:** caminho 1 com o Firecrawl (`harvestapi/linkedin/search-profiles`) quando os créditos voltarem (10/12, ~9h).
