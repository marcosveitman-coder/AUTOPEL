# 2026-12-14 — 12 maiores redes de farmácia: conferência no MAPA e abas de decisores das 7 que faltavam

**Pedido (2 etapas):**
1. Com a imagem "as 12 maiores redes de farmácias do Brasil em 2026" (2T2026, nº de lojas por rede), conferir se cada rede
   está no MAPA MERCADO V2 e se tem aba própria com nomes e LinkedIn. Abas a olhar: DECISORES 07.12.2026, as 16 abas de
   rede (DROGAL … FARMACIAS LOJAS REDE) e a **Alessandra Dayan VF "do jeito que está filtrada"** (o usuário avisou para
   não tirar o filtro). Nesta etapa, só conferir.
2. Depois do "VAI OU RACHA": criar a aba de cada rede que não constava, com CEO, diretores, gerentes, coordenadores e
   compradores dos cargos de sempre (compras, suprimentos, logística, supply), buscando pelo Firecrawl.

## Etapa 1 — conferência (só leitura, numa cópia do MAPA)

- A VF tem filtro em J (INATIVO / NÃO É CLIENTE) e K (DROGARIA): 24 linhas visíveis, 526 ocultas.
- **3 redes têm aba própria** (Drogal, Nissei, Rede d1000) e estão também na VF visível e na DECISORES.
- **2 redes estão na VF visível e na DECISORES, sem aba própria** (a 4ª e a 9ª do ranking).
- **7 redes não aparecem em nenhuma das abas pedidas** (1ª, 2ª, 3ª, 5ª, 6ª, 10ª e 12ª do ranking): só existem em linhas
  da VF que o filtro esconde.
- Falsos encontros descartados: sobrenome igual ao nome de uma rede (2 casos) e um cargo antigo, em outra rede, de uma
  pessoa da aba d1000.

## Etapa 2 — abas novas

**Busca:** Firecrawl `site:br.linkedin.com/in "<rede>" + cargos` (2 a 4 buscas por rede; buscas com muitos OR aninhados
voltam vazias, então usar consultas simples, por exemplo "compras indiretas suprimentos"). Os contatos que já estavam nas
linhas ocultas da VF (colunas P–AD) entraram com a fonte "MAPA (Alessandra Dayan VF)".

**Conferência da empresa atual:** `firecrawl_scrape` com `formats: ["summary"]` no perfil (quase sempre 0 crédito; às vezes
10). O resumo diz o cargo e a empresa de hoje. Assim saíram da lista, por estarem em outra empresa: 1 ex-diretor de varejo,
1 diretor de logística homônimo, 1 gerente de supply chain de outra rede, 2 gerentes que mudaram de empresa, 1 ex-diretor
comercial, 2 consultores e outros que só tinham a rede no passado.

**Entrega:** 7 abas novas no fim do MAPA MERCADO V2, no layout da DROGAL com a coluna H de conferência e a I "TIPO DA REDE"
(nº de lojas da imagem, 2T2026):

| Aba | Pessoas | Diretoria | Gerência | Coordenação | Compradores |
|---|---|---|---|---|---|
| RD SAÚDE (RAIA DROGASIL) | 20 | 4 | 7 | 4 | 5 |
| PAGUE MENOS | 13 | 6 | 4 | 0 | 3 |
| GRUPO DPSP (DSP E PACHECO) | 13 | 4 | 3 | 2 | 4 |
| GRUPO PANVEL | 13 | 5 | 3 | 3 | 2 |
| CLAMED | 11 | 2 | 1 | 2 | 6 |
| FARMA CONDE | 7 | 4 | 1 | 2 | 0 |
| FARMÁCIA INDIANA | 12 | 1 | 6 | 4 | 1 |
| **Total** | **89** | 26 | 25 | 17 | 21 |

- Conferência (coluna H): 85 CONFIRMADO e 4 em vermelho. Dos 4, 2 contatos que estavam na VF saíram da rede (um está em
  outra rede de farmácias, o outro procura nova posição) e 2 não têm prova de que seguem na rede.
- Nenhuma das 89 pessoas estava na DECISORES 07.12.2026.

**Conferência do arquivo** (`difere_abas.py`, backup antes da gravação no scratchpad):
- 85 abas antigas na mesma ordem, 0 célula diferente; 7 abas novas no fim (92 abas);
- filtro da Alessandra Dayan VF igual no XML, as mesmas 526 linhas ocultas;
- 49 dinâmicas, 18 caches e 2 segmentações iguais; nomes definidos antigos iguais (só 7 `_FilterDatabase` novos);
- macro: o código dos 2 módulos é idêntico (o `vbaProject.bin` muda de tamanho porque o Excel refaz o cache compilado);
  teste do duplo clique 390/390 OK;
- abas novas: 89 hiperlinks, filtro A5:I e painel congelado; aba ativa do arquivo igual;
- o MAPA estava fechado e igual ao backup (10/12 09:17) quando foi trocado.

## Scripts

- `mapa_final/decisores_aba_rede.ps1` (já existia): uma chamada por rede, com `-Tipo`, numa cópia do MAPA.
- `mapa_final/difere_abas.py` (novo): compara a cópia gravada pelo Excel com o original (abas antigas na mesma ordem e
  célula a célula, filtro e linhas ocultas da VF pelo XML, macro, dinâmicas, caches e nomes definidos).
- TSVs das redes e o gerador ficam fora do git (têm nomes): scratchpad da sessão.

## Etapa 3 — abas da São João e da Araujo (pedido do usuário: "Sim, criar as duas")

As duas estavam na VF visível e na DECISORES sem aba própria. Agora as 12 redes da imagem têm aba.

| Aba | Pessoas | Já na DECISORES | Vermelho |
|---|---|---|---|
| FARMÁCIAS SÃO JOÃO | 11 | 8 | 0 |
| DROGARIA ARAUJO | 14 (13 com link) | 7 | 1 |

- Os contatos da DECISORES foram conferidos de novo pelo resumo do perfil (Firecrawl `summary`, 0 crédito). A pessoa de
  supply chain da Araujo que estava na DECISORES já saiu da rede: fica na aba em vermelho, para não abordar.
- Na São João entram também 2 pessoas da Comércio de Medicamentos Brair, empresa do grupo, com essa nota no cargo.
- O presidente da Araujo não tem perfil público achado: está na aba sem link, com a fonte em notícias e em post da empresa.
- Ficaram de fora: quem já saiu da rede (um ex-diretor de digital e supply chain da São João, um ex-gestor de logística)
  e um gerente de compras de outra rede que apareceu na busca.
- Conferência (`difere_abas.py`, backup das 19h): as 92 abas antigas têm 0 célula diferente; o filtro e as 526 linhas
  ocultas da VF estão iguais; o código da macro é idêntico; o teste do duplo clique deu 390/390. O MAPA tem 94 abas e
  foi trocado com o arquivo fechado e igual ao backup.

## Etapa 4 — ampliação "ultra máximo" das 12 redes (pedido: "lista quente e robusta")

Pergunta do usuário: as buscas no LinkedIn estavam esgotadas e o Jina foi usado? **Não estavam** (4 a 5 buscas por rede).

- **Jina, testado de novo:** o leitor (`r.jina.ai`) devolve a tela de login do LinkedIn e a busca (`s.jina.ai`) exige chave
  paga (401). Não serve.
- **Fonte nova: `people_company_search` do Firecrawl** (base de pessoas por empresa: FullEnrich, LeadOcean). Filtro pelo
  domínio da rede + lista de cargos; cerca de 1 crédito por pessoa e uma página de 6 a 10 nomes por chamada.
  - Cargos amplos ("compras", "logística") trazem auxiliar e assistente. Funciona melhor com cargos específicos
    ("gerente de compras", "compras indiretas", "gerente de centro de distribuição"...). Cargo + `seniority` juntos dão vazio.
  - Domínios: rdsaude.com.br, paguemenos.com.br, drogariasaopaulo.com.br/drogariaspacheco.com.br/grupodpsp.com.br,
    grupopanvel.com.br/grupodimed.com.br, clamed.com.br, farmaconde.com.br, farmaciaindiana.com.br,
    saojoaofarmacias.com.br (a empresa aparece como Comércio de Medicamentos Brair), araujo.com.br, farmaciasnissei.com.br,
    drogal.com.br. A d1000 não tem domínio próprio na base (profarma.com.br é a distribuidora): foi pela busca pública.
- **Conferência:** 35 dos 107 novos foram conferidos no resumo do perfil; todos seguiam na rede (alguns com o cargo
  mais exato, que foi usado). Os demais ficam com "CARGO ATUAL segundo a base de pessoas por empresa".
- 35 nomes achados já estavam nas abas (comparação pelo endereço do perfil e pelo nome).

| Aba | Antes | Novos | Agora |
|---|---|---|---|
| RD SAÚDE | 20 | 24 | 44 |
| PAGUE MENOS | 13 | 19 | 32 |
| DROGARIA ARAUJO | 14 | 14 | 28 |
| GRUPO PANVEL | 13 | 13 | 26 |
| GRUPO DPSP | 13 | 10 | 23 |
| REDE D1000 | 13 | 7 | 20 |
| CLAMED | 11 | 6 | 17 |
| FARMÁCIA INDIANA | 12 | 4 | 16 |
| FARMÁCIAS SÃO JOÃO | 11 | 3 | 14 |
| FARMA CONDE | 7 | 4 | 11 |
| Drogarias Nissei | 33 | 3 | 36 |
| DROGAL | 27 | 0 | 27 (não mexida) |

- Destaques para a Autopel: gerente de compras indiretas e gerentes de suprimentos (indiretos de TI e marketing) da RD,
  VP comercial e supply chain e gerente executiva de procurement da Pague Menos, gerente de suprimentos da Panvel,
  coordenadora de compras da DPSP, gerentes de CD e de transportes (RD, Pague Menos, Araujo, Panvel, Farma Conde).
- `decisores_aba_rede.ps1`: o FOCO AUTOPEL passou a incluir procurement, manutenção, facilities, almoxarifado, centro de
  distribuição e transporte (95 das 267 pessoas). O texto de fonte cita a base de pessoas.
- As 11 abas foram regravadas com `-Substituir`; a Nissei passou para o layout com a coluna de conferência.
- Conferência: só as 11 abas mudaram (as outras 83 com 0 célula diferente), cada aba igual à lista e sem perder ninguém
  que já estava, filtro e 526 linhas ocultas da VF iguais, código da macro idêntico, teste do duplo clique 390/390.
  O MAPA foi trocado fechado e igual ao backup.

## Pendente

- Nada desta entrega. Não houve commit (o usuário não pediu).

## Lições

- Antes de dizer "a rede não está no MAPA", olhar também as linhas que o filtro esconde: a VF filtrada mostra só uma
  parte das redes.
- O resumo do perfil pelo Firecrawl (`summary`) mostra a empresa atual. O trecho do buscador muitas vezes mostra uma
  experiência antiga como se fosse atual: 2 contatos da VF já tinham saído da rede.
- Teste da macro chamado pelo Bash: passar os caminhos com `cygpath -w`. O `Start-Process` com lista de argumentos não
  põe aspas nos caminhos com espaço, e o teste sai sem rodar.
- O código da macro se compara pelo `dir` do `vbaProject.bin` (MODULEOFFSET de cada módulo), porque o Excel refaz o
  cache compilado e o arquivo muda de tamanho.
- Para pessoas de uma empresa grande, o `people_company_search` (filtro por domínio + cargos específicos) achou muito mais
  gente atual do que a busca `site:linkedin.com/in`, e os dados conferidos batiam com o perfil.

## Etapa 5 — status das 12 redes e slides novos na apresentação (identidade Autopel)

Pedido: conferir quais das 12 redes da foto já são clientes (com certeza, pelos relatórios TOTVS do dia), deixar as ativas
fora da apresentação e inserir as inativas / não clientes, com os decisores de hoje, na
"FARMACIAS REDES E DECISORES - apresentacao executiva (identidade Autopel).pptx", na mesma paleta.

- **Método do status** (regra do STATUS AUTOPEL: ativo = nota com valor > 0 há menos de 360 dias):
  - raízes de CNPJ das redes pela FARMACIA VF (a DPSP tem 2 raízes e a d1000, 3);
  - `Clientes - SQL.csv` (cadastro e carteira), `Ultimo faturamento - SQL.csv` (última nota por cliente + loja),
    `FAT - SQL.csv` (mês) e `Pedidos abertos - SQL.csv` (só informação: pedido não conta como compra), todos de 14/12;
  - confirmação nas bases de faturamento 2018–2026 (cache `agg`, por raiz) e busca do nome da rede no produto
    personalizado: nada mudou;
  - vínculos só por nome foram descartados quando o comprador era de outra raiz e de outra UF (homônimos).
- **Resultado:** 6 ativas (compra nos últimos 30 dias) e 6 a trabalhar: 5 inativas (uma delas só com cadastro, sem
  nota) e 1 não cliente.
- **Divergência com o MAPA:** na FARMACIA VF (status de 16/11), uma das redes estava ATIVO por "nome fantasia igual"
  a uma rede homônima de outra UF (outra raiz). Pelo TOTVS ela é INATIVO (cadastro sem nota). O MAPA não foi alterado.
- **Slides novos** (12 e 13; o deck passou de 13 para 15): "6 das 12 maiores redes ainda estão fora" (cards com posição no
  ranking, lojas, status e última compra; 3.519 lojas, 142 decisores, 41 com foco Autopel) e "Quem decide nessas 6 redes"
  (tabela com 3 nomes por rede e a faixa "por onde entrar").
  - Gerador: `avulsos/apresentacoes/farmacias_12maiores.js` (pptxgenjs, já na paleta Autopel; fora do git, tem nomes).
  - Inserção: `avulsos/apresentacoes/insere_slides.ps1` (PowerPoint COM, `Slides.InsertFromFile`, grava numa saída).
  - Conferido em imagem (`render.ps1`). Backup do deck anterior no scratchpad.
- **Paleta Autopel com atalho:**
  - Office: cores de tema "Autopel" em `%APPDATA%\Microsoft\Templates\Document Themes\Theme Colors\Autopel.xml`
    (PowerPoint/Word: Design > Variantes > Cores; Excel: Layout da Página > Cores). Testado pelo COM (accent1 = 0290B7).
  - Claude: skill de usuário `/paleta-autopel` (`~/.claude/skills/paleta-autopel/SKILL.md`) com a tabela e as regras.

## Lições (etapa 5)

- O status da FARMACIA VF é de 16/11 e tem vínculo fraco por nome fantasia: para dizer "é cliente" com certeza, refazer
  pela raiz do CNPJ nos relatórios do dia.
- Para pôr slides novos num deck do usuário sem python-pptx: gerar os slides com pptxgenjs na paleta certa e inserir pelo
  PowerPoint (`InsertFromFile`), que mantém o resto do arquivo como está.

## Etapa 6 — correção do status na FARMACIA VF (decisão do usuário: "Sim, corrigir")

- A linha de rede da FARMACIA VF que estava ATIVO por nome fantasia de um homônimo passou a INATIVO: M (data) vazia,
  N = INATIVO, O = "CNPJ (raiz)", P = razão social da própria raiz, T = carteira do cadastro. Fórmula de caixas intacta.
- Textos fixos refeitos: "FARMACIA VF RESUMO" (A5 com a nota da correção, A11 e a tabela D15/F15/D19/F19) e
  "... port A e B" (A7 e D10/F10/D12/F12). Totais novos: ATIVO 823 linhas / 174.173 caixas; INATIVO 1.348 / 79.510.
- As 6 dinâmicas com fonte na FARMACIA VF foram atualizadas pelo Excel (só elas; larguras devolvidas). Antes já estavam
  um pouco defasadas da aba (185.196 × 185.257 caixas ATIVO); agora batem exatamente com a VF.
- Script: `corrige_clamed.ps1` (scratchpad, uso único). Conferência: `difere_abas.py` (só as 3 abas mudaram; filtro e 526
  ocultas da Alessandra Dayan VF iguais), código da macro idêntico, teste do duplo clique 390/390. MAPA trocado fechado e
  igual ao backup.
- Em seguida o usuário pediu para corrigir também as outras abas e o ORGANOGRAMA (etapa 7).

## Etapa 7 — a mesma correção nas outras abas e no ORGANOGRAMA ("Sim, corrigir tudo")

- Status trocado para INATIVO na Alessandra Dayan VF (J), DROGARIA (TOP 50) (G) e Alessandra Dayan (G). Na
  I.R.T.T.__Por bandeira (FINAL), a linha da bandeira ficou igual à da outra bandeira da mesma rede: E = "Cadastrado sem
  compra", G vazia (a F, fórmula, vai para "a trabalhar"), T = "CNPJ (raiz)", W e AG = INATIVOS. A IRTT tem filtro ligado:
  gravação célula a célula.
- **Alessandra Dayan VF filtrada:** o filtro (INATIVO / NÃO É CLIENTE, DROGARIA) não foi mexido. A linha da rede passou a
  atender o filtro e foi reexibida (ocultas 526 → 525), como o próprio filtro faria ao ser reaplicado.
- Dinâmicas atualizadas só nas fontes mexidas: 4 da Alessandra Dayan VF (embaixo da tabela) e 4 do IRTT (TAB DIN. I.R.T.T.
  e I.R.T. T. resumo). As da Alessandra Dayan VF estavam defasadas da própria tabela em outros segmentos (o usuário editou
  as linhas depois da última atualização); agora batem com a tabela. Drogaria: 25 redes / 9.660 lojas (antes 24 / 9.008).
- ORGANOGRAMA: `org_dados` → `org_layout` → `org_impressao` → `org_detalhe` (CSV do dia) e, na cópia, `org_detalhe.ps1` →
  `org_grava.ps1` ×2. Antes de gravar, o `org_dados.json` novo foi comparado com o de 01/12: só mudaram drogarias (+1 rede,
  +652 PDV, +11.084 caixas no potencial) e a linha Ale Dayan de drogaria (1 ativo a menos, 1 inativo a mais).
- Conferência: só as abas esperadas mudaram (as 4 corrigidas, as 2 de dinâmica do IRTT, ORGANOGRAMA, impressão e CONFIG
  DETALHE); impressão com 11 páginas e 0 quebra vertical; código da macro idêntico; teste do duplo clique 390/390. MAPA
  trocado fechado e igual ao backup.
- Em seguida o usuário pediu para atualizar a apresentação (etapa 8).

## Etapa 8 — números da apresentação com a lista filtrada nova ("Sim, atualizar")

- Lista filtrada da Alessandra Dayan VF recontada (linhas visíveis, rede própria ou associação): 25 redes (16 associações,
  9 redes próprias; 17 inativas, 8 não clientes), 9.660 lojas, 149.615 caixas/mês, 47 contatos.
- Slides 3, 4, 5, 7 e 14 atualizados pelo PowerPoint (COM) numa cópia, com `TextRange.Replace` (mantém a formatação) e os
  dados dos 2 gráficos (rosca por status; 8 maiores por lojas, onde a nova rede entra e a 8ª antiga sai).
- Slide 6 ("Os gigantes"): a coluna das redes próprias mostra as 8 maiores; a nova rede entrou em 2º e a menor (96 lojas)
  saiu. Selos com cor e contorno copiados dos selos da coluna ao lado.
- Conferência: imagens dos slides vistas uma a uma; nenhum número antigo sobrou no texto; 15 slides; original sem
  mudança antes da troca. Script: `atualiza_numeros.ps1` + `ajuste2.ps1` (scratchpad).
- **Lição (PowerShell):** em modo de comando, `F $obj.Metodo(3) 'x'` não passa o resultado do método como argumento:
  guardar o objeto numa variável antes. `[ordered]@{}` como argumento de função deu "conversão não válida" no
  `Range().Value2`: gravar célula a célula.

## Etapa 9 (15/12) — tabela só das farmácias inativas / não clientes, com cargos e nomes dos decisores

**Pedido:** uma tabela com foco 100% nas redes inativas e não clientes: quais são as farmácias, os cargos e os nomes dos
decisores que mapeamos.

**Entrega:** arquivo novo em `COMERCIAL (NOVO)\FARMACIAS INATIVAS E NAO CLIENTES - DECISORES 15.12.2026.xlsx` (fora do git; o
MAPA não foi mexido). Abas:
- **RESUMO POR REDE**: uma linha por rede (tipo, UF, nº de lojas, status, última compra, nº de decisores, com foco Autopel,
  lista de cargos e os nomes por nível: CEO/sócio, diretoria, gerência, coordenação/comprador; ★ = foco Autopel);
- **DECISORES (1 POR LINHA)**: rede, nível, nome, cargo, foco, LinkedIn (link), confiança e onde está no MAPA;
- **COMO FOI FEITO**: regras e fontes.

**Números:** 32 redes (24 inativas, 8 não clientes), 10.125 lojas, 265 decisores, 128 com foco Autopel.
- 25 redes do filtro da Alessandra Dayan VF (DROGARIA, INATIVO/NÃO É CLIENTE) + 7 redes com aba própria de decisores que não
  estão nessa lista (status e lojas pelas linhas "Rede (CNPJ próprio)" da FARMACIA VF).
- Status conferido de novo pela raiz do CNPJ no TOTVS de 15/12: nenhuma virou ATIVO. Última compra = a mais recente entre a raiz
  no Ultimo faturamento e a data da FARMACIA VF (que inclui associadas); todas com mais de 360 dias.
- Decisores: abas por rede (com conferência da empresa atual) > aba DECISORES 07.12 > contatos P:AD da Alessandra Dayan VF;
  mesma pessoa (primeiro + último nome) na mesma rede aparece uma vez. Confiança: 136 confirmados, 120 a conferir, 6 aproximados,
  4 não confirmados.
- Fora: redes ativas (RD, Pague Menos, DPSP, Panvel, Farma Conde, Indiana, Drogaria Total, Farma Ponte…) e Lojas REDE
  (perfumaria).

**Scripts:** `mapa_final/inativas_extrai.py` (MAPA + TOTVS → mapa.pkl/alvo.pkl) → `inativas_junta.py` (junta e deduplica) →
`inativas_planilha.py <saida.xlsx>`. Rodar numa pasta de trabalho fora do git (os pkl têm nomes).

**Lições:**
- Associação pode estar INATIVO sem nota na raiz dela: a data vem das associadas (linha da rede na FARMACIA VF).
- Cargo com "[aproximado]"/"[conferir]" vem das anotações das buscas: tirar da planilha e levar para a coluna CONFIANÇA.

## Etapa 10 (15/12): LinkedIn e e-mail na tabela das 32 redes

**Pedido:** acrescentar à tabela das 32 redes (principais decisores por rede) uma coluna com o LinkedIn e outra com o e-mail,
buscando no Apollo, Lusha ou ZoomInfo.

**Entrega:** no mesmo arquivo `FARMACIAS INATIVAS E NAO CLIENTES - DECISORES 15.12.2026.xlsx` (backup antes no scratchpad):
- aba nova **TABELA 32 REDES** (1ª aba): Nº, rede, UF, lojas, status, última compra, nome, cargo, foco, LINKEDIN, E-MAIL, uma
  linha por decisor principal (90 linhas; rede sem diretor/comprador identificado fica com uma linha avisando);
- aba DECISORES ganhou a coluna **E-MAIL** (K) e a fonte do e-mail na FONTE NO MAPA; RESUMO conferido igual ao anterior.

**Números:** 88 decisores principais; 81 com LinkedIn (7 sem perfil localizado); **30 e-mails** corporativos (Lusha, A+).
- **Apollo** (plano Free): enriquecimento de pessoas bloqueado, um a um e em lote (nenhum crédito gasto).
- **Lusha** (Free, 40 créditos): busca por `linkedinUrls` (até 50 por busca, 1 crédito por 25 resultados) achou 46 + 22
  registros; e-mail revelado (1 crédito cada, `waterfallEnabled: false`) só de quem está na rede certa. Ficaram de fora registros
  em outra empresa (indício de que a pessoa saiu: um comprador está hoje numa distribuidora, um CEO numa consultoria). Sobraram
  6 créditos. Busca por nome + domínio para os 7 sem LinkedIn não achou ninguém.
- **ZoomInfo**: acha a pessoa (FULL_MATCH), mas o plano não devolve e-mail nem links.

**Script:** `inativas_planilha.py <saida.xlsx> [contatos.tsv]`; o TSV (nome | linkedin | email | fonte | principal) fica fora
do git em `mapa_final/dados/inativas_contatos_1512.tsv`. A chave é nome + link (há homônimos em redes diferentes).

**Pendente:** e-mail dos outros 58 (exige plano pago ou mais créditos do Lusha); validar os e-mails antes de envio em massa.

**Apollo pela tela (15/12, depois):** o bloqueio é só da automação (API) no plano Free. Com o usuário logado no navegador
embutido, o botão "Access email" da busca de pessoas funciona: 1 crédito por e-mail achado, "No email" não cobra. O topo mostra
um limite "Email enrichment N / 10". Teste: 1 sem e-mail, 1 e-mail verificado (CEO de uma rede) → **31 e-mails** na planilha.
Pendente: o usuário decidir se usa os 9 restantes do limite nos decisores de compras sem e-mail.

**Redes sem e-mail (15/12, pedido "não podemos ter 17 redes sem nenhum e-mail"):** busca rede a rede.
- Apollo pela tela (limite 10/10 usado): e-mail de decisores já mapeados em 7 redes e de pessoas novas (achadas pela busca da
  empresa no Apollo) em 2 redes. "No email" não cobra; a busca de pessoas por nome ou empresa é grátis.
- Lusha: busca por nome/domínio de empresa com `existing_data_points: ["work_email"]` (uma rede grande ocupa a página toda:
  usar `exclude.companies.domains`) + revelação de 2 e-mails. Sobraram 2 créditos.
- ZoomInfo: sem e-mail no plano.
- Resultado: 43 e-mails, **26 das 32 redes com pelo menos 1 e-mail**; 270 decisores (5 novos, marcados "base de contatos").
- Sem e-mail em nenhuma das 3 bases: 6 redes pequenas/associativas. Próximas tentativas: limite do Apollo renovado e créditos
  do Lusha do mês seguinte.
- Script: `inativas_planilha.py` aceita no TSV de contatos as colunas extras rede | cargo | nível | foco para pessoa nova.

**Plano de ação (15/12):** a aba TABELA 32 REDES foi copiada sozinha para `COMERCIAL (NOVO)\plano ação farmacias inativas e
n-cliente.xlsx` (aba "PLANO DE AÇÃO"; "/" não vale em nome de arquivo no Windows, ficou "n-cliente"). Para refazer: gerar a
planilha com `inativas_planilha.py`, abrir com openpyxl, apagar as outras abas e salvar com o nome novo (arquivo sem dinâmica).
