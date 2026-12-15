# CLAUDE.md — Bases Claude (Autopel)

Planejamento comercial da Autopel. O trabalho aqui é cruzar listas de mercado (supermercados mapeados, ranking ABRAS,
ranking IRTT, listas do CRM) com as **bases de faturamento** e com o **cadastro de clientes** do TOTVS, para dizer se
o cliente já é atendido, quando foi a última compra e qual vendedor o atende. O usuário fala português e trabalha em
Excel: as entregas são planilhas, e as explicações são em português simples.

---

## ⭐ Golden rules

### Golden rule nº 1 — fechar toda sessão documentada e versionada
**Ao final de cada sessão de trabalho**, antes da mensagem final:

1. **Documentar** tudo o que foi feito em `docs/sessoes/AAAA-MM-DD - <assunto>.md`, seguindo o modelo das sessões
   que já existem. Registrar: pedidos, entregas (arquivo, aba, coluna), regras usadas, números de conferência,
   decisões do usuário, o que ficou pendente e lições aprendidas.
2. **Atualizar este CLAUDE.md** se surgir regra nova, armadilha nova ou mudança de layout das bases.
3. **Salvar os scripts** que geraram as entregas em `scripts cruzamento/` (ou `scripts cruzamento/avulsos/`).
   O scratchpad é apagado; o que não estiver no repositório se perde.
4. **Commit e push**: `git status` → conferir que **só código e documentação** entraram → `git commit` → `git push`.

Se o usuário encerrar no meio de uma tarefa, documentar o estado (o que está feito, o que falta) e versionar mesmo assim.

---

## 🔒 Repositório público: o que nunca pode subir

O remote `origin` (github.com/marcosveitman-coder/AUTOPEL) é **PÚBLICO**.

- O `.gitignore` é lista de permissão: só entram `*.py`, `*.bat`, `*.txt`, `*.md`, `*.sql`. Planilhas e CSVs
  nunca entram. Não forçar (`git add -f`) arquivo de dados.
- **Nunca** escrever em arquivo versionado nem em mensagem de commit:
  - nomes de clientes junto com data de compra ou vendedor;
  - CNPJs, códigos de cliente ou nomes de vendedores;
  - caminhos com nome de outras pessoas.
  Use contagens e exemplos genéricos ("marca colada × separada").
- Caminhos de arquivos de dados nos scripts: relativos à pasta `Bases Claude` ou por variável de ambiente
  (`AUTOPEL_CLIENTES_CSV`, `AUTOPEL_IRTT`, `AUTOPEL_ABRAS`).
- PowerShell 5.1: `git commit -F -` com here-string não funciona → gravar a mensagem num arquivo e usar `-F arquivo`.
  O push já tem credencial salva.

---

## 📂 Estrutura

```
Bases Claude/                       (fora do git: fat *.xlsx, supermercados*.xlsx, Ultimo faturamento - SQL.csv)
├── CLAUDE.md                       este arquivo
├── docs/sessoes/                   registro de cada sessão (golden rule nº 1)
└── scripts cruzamento/
    ├── rodar_cruzamento.bat        supermercados.xlsx × faturamento (extract → match → build)
    ├── extract.py / match.py / build.py / common.py / conferir.py
    ├── LEIA-ME.txt                 como rodar e regras, para o usuário
    └── avulsos/                    scripts das entregas pontuais (IRTT, ABRAS, vendedor, XML…) + LEIA-ME.md
        ├── farmacias/              base consolidada de farmácias (Receita + redes + faturamento) + LEIA-ME.md
        ├── kraft_heinz/            prospecção de um grupo: Receita por razão social + linhas de uma raiz nas bases
        ├── mapa_final/             abas FINAL do MAPA (alimentação, lojas, construção, postos, pet, estacionamento) + LEIA-ME.md
        ├── organograma/            aba ORGANOGRAMA do MAPA MERCADO (equipe, segmentos, carteira do CRM, potencial) + LEIA-ME.md
        ├── tiktok_shop/            CNPJ e sócios de uma lista de lojas do TikTok Shop pelo nome (Receita + QSA) + LEIA-ME.md
        ├── pesquisa_cliente/       "pesquisa completa" de um cliente (Receita, IE, TOTVS, bases, empresas ligadas) + LEIA-ME.md
        └── midia/                  ver fotos e vídeos sem ffmpeg/Pillow (folha de contato, servidor com Range)
```

Fontes de dados fora desta pasta (só leitura):
- `Clientes - SQL.csv`: cadastro de clientes do TOTVS (Codigo, Loja, Nome, N Fantasia, CNPJ/CPF, **Vendedor = código**,
  Estado, E-mail NF-e, Segmento…). Fica numa pasta compartilhada de relatórios TOTVS.
- `Ultimo faturamento - SQL.csv` (nesta pasta): por cliente, a última nota e o vendedor (código + nome).
  É a fonte da tradução **código → nome do vendedor**.
- Na pasta de relatórios TOTVS (`CSV\`) também ficam `FAT - SQL.csv` (só a semana corrente) e `Pedidos abertos - SQL.csv`.
- **Atualizar esses CSVs pelo TOTVS** (Gera Dados Excel → `C:\Excel\listagem.xlsx` → CSV com ";"): roteiro e script em
  `avulsos/totvs_relatorios/` (25/11/2026). O login é do usuário. A listagem aberta no Excel trava o próximo relatório.
- Planilhas de trabalho do usuário: OneDrive `Planejamento comercial_AUTOPEL\2026\COMERCIAL (NOVO)\` e `Downloads\`.

---

## 📊 Bases de faturamento (`fat AAAA.N.xlsx`)

- São cerca de 6,3 milhões de linhas (2018–2026). Ler **pelo nome do cabeçalho, nunca pela letra**: o usuário descreve
  colunas por letra e o layout muda.
- Colunas usadas: `EMISSAO`, `COD_CLI`, `COD_LOJA`, `COD_VENDEDOR`, `NOME_VENDEDOR`, `CNPJ`, `Estado`, `CLIENTE`
  (razão social), `DES_PROD`, `VLR_TOTAL`, `SEGMENTO`.
- 2026 tem uma coluna `MUNICIPIO` extra, então `DES_PROD` vai da P para a Q. `fat 2025.2.xlsx` tem **2 abas**. A coluna
  D é `COD_LOJA`, não o nome fantasia.
- `EMISSAO` vem às vezes como texto `dd/mm/aaaa   ` e às vezes como data.
- A leitura com openpyxl `read_only` leva cerca de 11–13 min com 4 processos. Os agregados ficam em cache em
  `%TEMP%\cruzamento_supermercados\agg\*.pkl` (por raiz de CNPJ, por cliente+UF, por produto+UF). Reaproveitar o
  cache em vez de reler.
- Quando o pedido for "2019 até 2026", pular o pkl de 2018.
- **A pasta `Legacy\` dos RELATORIOS TOTVS fica só na nuvem** (o OneDrive baixa ~700 MB e a leitura trava) e as de 2026 são
  parciais: ler as cópias locais `fat AAAA.N.xlsx` desta pasta. Última nota por cliente + loja: `avulsos/status_autopel/ultima_nota_loja.py`.
- **Lista de redes → uma linha por cadastro (código + loja)** no layout do Ultimo faturamento: `status_autopel/base_final_lojas.py`
  → `grava_base_final.ps1` (14/12). Não abrir "todas as lojas do código": há código reaproveitado por outra empresa.
  Certeza de L/M: `certeza_base_final.py` (nota por loja, CNPJ e raiz em todas as fontes + nome da rede no produto e no
  cadastro) e `produto_rede_bases.py`; vínculos aceitos à mão em `dados/base_final_extras.json` (local). Nome fantasia pode
  ser de empresa antiga do código: conferir o CNPJ na Receita.
- **IRTT (Ranking-Top300-IRTT.xlsx):** venda e lojas vêm com o ponto de milhar lido como decimal (120,6 = R$ 120.600 mi;
  1,007 = 1.007 lojas). Valores abaixo de R$ 50 mi são dado não divulgado. Os números são de 2024 por grupo, não por bandeira.
- **`fat 2025.2.xlsx`: a aba Planilha1 é cópia exata de dezembro/2025 da Listagem.** Somar as duas dobra dezembro.
- **As bases de faturamento não têm toda a venda do TOTVS** (faltam canais; informática quase some): 565 SKUs batem
  com a MedContr e 919 quase não aparecem. Para demanda por SKU, usar MES_01..03 do relatório do Protheus.
- O `SEGMENTO` do faturamento é pouco confiável: há rede de lojas classificada como DROGARIAS e distribuidor como
  REVENDA. Não usar como única trava.

---

## 🏛️ Dados abertos do CNPJ (Receita Federal)

- **Fonte oficial** para completar e validar CNPJ, razão social, nome fantasia, situação, município e nº de lojas.
  O usuário autoriza o download.
- **Onde baixar:** `https://arquivos.receitafederal.gov.br/public.php/webdav/AAAA-MM/` (WebDAV, usuário
  `YggdBLfdninEJX9`, senha vazia).
- **Arquivos:** `Estabelecimentos0-9.zip` (~5,3 GB), `Empresas0-9.zip` (~1,3 GB) e `Municipios.zip`.
- **Cópia local permanente** (decisão do usuário, 21/10/2026): `C:\dados_receita\AAAA-MM\` (hoje `2026-10`, 6,4 GB),
  fora do OneDrive e do git. Os scripts leem de `AUTOPEL_RECEITA` ou da pasta mais nova em `C:\dados_receita`.
  **Não baixar de novo nem apagar.** Só baixar o mês novo quando o usuário pedir ou a cópia passar de um mês; aí
  apagar a pasta do mês antigo.
  - Não vai para o GitHub: arquivos de até 2,3 GB, acima do limite de 100 MB, e o repositório é público.
  - Inclui `Municipios.zip` (código → nome do município).
- **Estabelecimentos**, separados por `";"`, em latin-1. Índices das colunas:
  - 0 raiz, 1 ordem, 2 DV, 3 matriz/filial (1/2), 4 nome fantasia;
  - 5 situação: 2 ativa, 3 suspensa, 4 inapta, 8 baixada;
  - 11 CNAE principal, 19 UF, 20 código do município, 27 e-mail.
- **Empresas:** 0 raiz, 1 razão social, 2 natureza, 4 capital, 5 porte.
- **Farmácia** = CNAE principal 4771-7/01, /02 ou /03. O 4771-7/04 é veterinária e fica fora. O universo ativo tem
  cerca de 120 mil lojas e 92 mil empresas.
- **Nº de lojas** de uma empresa = estabelecimentos **ativos** da raiz, filtrados pelo CNAE do segmento.
  - **Supermercado:** CNAEs 4711-3/01, 4711-3/02, 4712-1/00, 4729-6/99 **e os de atacarejo** (4691-5/00, 4639-7/01,
    4639-7/02, 4693-1/00), sem estabelecimento chamado CD, depósito ou escritório. Atacarejo usa CNAE de atacado: sem eles,
    a Tenda dá 0 loja.
  - **Achar a raiz pelo nome:** razão igual + UF; depois o miolo igual (sem palavras de tipo, com iniciais, sem o CPF
    do fim). A raiz só vale se tiver loja ativa na UF, porque razão genérica de grupo casa com holding ou empresa de
    serviços. Para busca em massa, indexar pela 1ª palavra (`avulsos/resumos/receita/`).
- Scripts em `scripts cruzamento/avulsos/farmacias/` (pipeline completo da base de farmácias).
- **Consulta pontual de CNPJ:** BrasilAPI `https://brasilapi.com.br/api/cnpj/v1/<14 dígitos>`. Usar via `curl`, porque o
  urllib do Python leva 403.
- **Inscrição estadual** (SINTEGRA): CNPJ.ws `https://publica.cnpj.ws/cnpj/<14 dígitos>`, via `curl -A "Mozilla/5.0"`.
- **Empresas de um sócio:** a cópia local não tem o arquivo de sócios. Usar sites de QSA (advdinamico.com.br,
  consultasocio.com) e conferir cada CNPJ na BrasilAPI.
- **E-mail da Receita** é declarado pela empresa e pode ser de domínio inexistente. Conferir em
  `https://rdap.registro.br/domain/<domínio>` (404 = não registrado).
- **Funcionários de uma empresa sem login** (15/12): `firecrawl_search` com `<empresa> site:linkedin.com/company` (2 créditos, `domainTools:false`) acha o endereço; depois `curl https://r.jina.ai/https://br.linkedin.com/company/<slug>` (Jina, grátis) traz "Tamanho da empresa" (faixa) e o nº de perfis. Pausa de 3 s entre chamadas. Conferir se a página é da empresa certa (ex.: Giglio aparece como serviços ambientais).
- **Pesquisa completa de um cliente:** roteiro em `avulsos/pesquisa_cliente/LEIA-ME.md`. Instagram e Facebook não abrem
  nesta rede (curl 000; erro de certificado no navegador embutido) e o LinkedIn devolve 999: só os trechos dos buscadores.
- **CNPJ pelo nome de loja online** (TikTok Shop, 27/11): só nome igual (também colado) + CNAE compatível com a categoria
  (`avulsos/tiktok_shop/ramo.py`); vários candidatos = em branco. LinkedIn de loja pequena: buscar **pelo nome da loja** na conta do usuário (~1 em 10 tem
  alguém), nunca pelo nome do sócio; link só do perfil confirmado (`tiktok_shop/LEIA-ME.md`). Sem login: WebSearch com
  `allowed_domains: ["linkedin.com"]` (~4%). Loja com nome de marca famosa pode ser revendedor: conferir a razão social.
- **Marcas que a Autopel compra** (14–15/12; `avulsos/marcas_compras/`): o **cadastro de fornecedores do Protheus**
  (`Cadastros de Fornecedores.xlsx`: A2_NOME, A2_CGC) dá o CNPJ certo de quem **vende** à Autopel; ligar pelo nome do
  fornecedor das compras (`forn_raizes.py`). Só vale como dona da marca quando o fornecedor é o fabricante (revenda e
  distribuidor ficam como "outra empresa"). Nome igual com CNPJ diferente do escolhido: conferir na Receita antes de trocar.
  Nome com acento quebrado (`\ufffd`) casa com letra qualquer no lugar. Funcionários: faixa do LinkedIn por Jina (grátis).
- **CNPJ vindo de base de terceiros** (ex.: Neoway): validar o dígito verificador. Cerca de 28% vieram corrompidos;
  a razão social costuma estar certa e serve para corrigir.

---

## 🔗 Regras de cruzamento (validadas com o usuário)

Ordem de força: **CNPJ raiz (8 dígitos) / código de cliente > razão social igual > nome fantasia, produto
personalizado e domínio de e-mail**.

1. **Fortes** (CNPJ raiz, código de cliente, razão social normalizada sem LTDA/SA/EIRELI/ME/EPP, com `&` = `E`):
   valem em qualquer UF.
2. **Fracos** (nome do cliente, marca no fim da `DES_PROD` depois da medida tipo `80X40M`, domínio do e-mail no cadastro):
   - comparar o **núcleo** da marca (sem palavras de tipo nas pontas: SUPERMERCADO, ATACADO, COMERCIO…);
   - aceitar marca **colada ou separada** ("SUPER X" = "SUPERX", só com prefixos SUPER/HIPER/MINI/MEGA/MAXI);
   - "SUPER X" nunca vira só "X", senão casa com outra empresa que só tenha o "X";
   - **mesma UF** (lista de supermercados) ou **UF listada pelo sistema** (IRTT);
   - marca com 5+ letras;
   - marca **comum ou franquia** (no nome de mais de 5 empresas do cadastro) exige UF **e** a frase completa da
     bandeira. Marca exclusiva vale em qualquer lugar;
   - bandeira com "supermercado/atacado/hiper" no nome só aceita comprador supermercadista; revenda fica fora.
3. Empresa achada por um vínculo fraco → a data e o vendedor vêm da **última venda para a raiz do CNPJ dela**
   (qualquer produto).
4. Um fraco só **substitui** um forte se for mais recente **e** o próprio comprador tiver o nome da rede.
5. **Vendedor**:
   - "vendedor da última venda" = `NOME_VENDEDOR` do dia (empate → maior valor);
   - "vendedor da carteira" = vendedor do **cadastro** (Clientes - SQL) do cliente que comprou por último. Se não houver,
     usar a raiz e depois os códigos de cliente;
   - ignorar carteiras que não são pessoas: INATIVOS, CLIENTE SEM COMPRA, RD/REPRESENTANTE, AUTOPEL - VENDA ENCERRADA,
     código 000000.
6. Sempre **conferir** contra o que já existe na planilha (datas do CRM, "dias sem comprar", "Vendedor principal") e
   explicar as divergências.
7. **Razão social igual não vence CNPJ:** se a linha tem CNPJ válido (dígito verificador) e achado na Receita, e o
   comprador é de **outra raiz**, é homônimo e o vínculo cai. Já vimos 24 casos em farmácias. Exceção: CNPJ da linha
   corrompido (base de terceiros), em que o comprador tem o CNPJ verdadeiro.
8. **Relatório "ultimo fat" do TOTVS** (`ultimo fat (dd.mm.aa).xlsx`: por cliente, DT_FAT, vendedor e grupo):
   - usar a data **só depois do fim das bases de faturamento**. Antes disso vale a data das bases: ~54 raízes tinham
     nota anterior que não aparece nas bases de venda (regra de 23/10; no status de 16/11 o ultimo fat vale sempre, porque
     as bases já cobrem até a véspera e o CRM usa a mesma data — ver STATUS AUTOPEL);
   - a coluna E "Descrição" é o **grupo do cliente** (ex.: o grupo de uma rede de farmácias). Ligar grupo → rede por um
     **mapa curado**: os CNPJs dos clientes do grupo caem nas linhas da rede **e** o nome bate; na dúvida, a cidade/UF
     decide. Grupos têm sufixo de vendedor/região ("GRUPO X - FULANO"). Mapa de farmácias:
     `avulsos/farmacias/final/grupos_redes.json`, local e fora do git.
9. **Cliente achado por código ou por grupo do cadastro** (IRTT, 23/10/2026):
   - **código**: cai se não tem relação de nome (bandeira, grupo, razão indicada) **e** é de outro segmento. Sem relação de
     nome, só vale comprador do **segmento principal** da bandeira (supermercado → SUPERMERCADISTA). REDE DE LOJAS sozinho
     deixava passar loja de roupas para supermercado;
   - **grupo do cadastro**: vale só com o CNPJ da bandeira, o nome da bandeira no cliente, ou um grupo com o nome da
     bandeira + segmento compatível + cliente que não seja distribuidor (franqueado). O grupo pode ser uma central de
     compras ("REDE BRASIL") ou incluir uma empresa vendida (Sendas em "PAO DE ACUCAR");
   - CNPJ validado de **outro** grupo nunca vale;
   - **marca colada** só com nome de mais de uma palavra: "DROGAL" colado batia em "DROGA LIDER".

Armadilhas reais já vistas:
- drogaria e supermercado com o mesmo nome;
- sobrenomes (LOPES, ALMEIDA) e palavras comuns (VERDE, MODELO, TORRE) casando com qualquer cliente;
- loja de calçados com o mesmo nome de supermercado;
- código de cliente reaproveitado por outra empresa;
- lista de códigos do IRTT cortada com "…";
- bandeira "contida" no nome de outra empresa ("Drogaria Rosário" × "Farmácia N. S. do Rosário", "Araujo" ×
  "Araujo & Tomaz"). Exigir **núcleo igual**, e em rede com CNPJ próprio só aceitar comprador do próprio grupo.

**Associações e franquias de farmácia** (Farmarcas, Farmácias Associadas, Agafarma…):
- cada associada é uma empresa;
- a base leva **uma linha para a rede** (CNPJ da associação, quando existir) e as associadas nas suas próprias linhas,
  com a coluna "Rede/associação";
- a Receita só identifica a associada que leva a bandeira no nome, então manter ao lado o nº de lojas da pesquisa;
- a rede-mãe (ex.: Farmarcas) herda a compra mais recente das suas bandeiras.
- **Potencial (caixas) numa base-universo:** a linha da associação/franquia e a da rede-mãe ficam com 0 loja,
  porque toda associada já é uma linha, com ou sem a bandeira no nome. A associação com CNPJ próprio fica só com as lojas
  da sua raiz, e a rede com várias raízes conta o nº considerado uma vez só. Conferir a soma de lojas contra o
  universo (~120,7 mil farmácias ativas).
- Premissa de caixas/mês por loja: supermercados A 20, B 15, C 10, D 8; farmácias A 17, B 12, C 7, D 4.

**Aba "SUPERMERCADOS (reuniao)" do MAPA MERCADO** (decisões de 22/10/2026):
- vale o cálculo das colunas AI/AJ. As colunas N–T são um modelo antigo, que o usuário mandou esquecer;
- **uma linha por empresa.** É duplicidade: mesma raiz de CNPJ, mesma posição no ranking (regra da aba) ou bandeira
  da mesma rede. Fica a linha do ranking, com o nº de lojas da empresa e a compra mais recente. Nome igual com CNPJ
  diferente é outra empresa e fica. A aba junta o Ranking ABRAS (sem CNPJ) e uma lista de leads (com CNPJ), e a mesma
  rede aparece nas duas;
- a coluna AO guarda a fonte do nº de lojas e a unificação;
- empresa do ranking sem CNPJ localizado: mínimo de 1 loja, com a nota. Associação (ex.: rede de associados) e
  minimercado autônomo ficam com 0, com a nota;
- a aba "TAB DIN. SUPERMERCADOS final" (do usuário) usa esta aba: atualizar as tabelas dela depois de mexer.

**Aba "FARMACIA VF"** (23/10/2026):
- o cabeçalho está na linha 6, e as linhas 1–4 têm os parâmetros de caixas por porte (desde 16/11, U1:V4 = a 17, b 12, c 7, d 4;
  antes W1:X4);
- a X é `=SE(W="A";$X$1;…)*H`, mas nas 112 linhas de rede/associação o `*H` é trocado pelo nº de lojas sem contagem
  dupla (decisão do usuário; `resumos/vf_excecoes.ps1`, coluna V desde 16/11, valores no `MAPA MERCADO (MARCOS).xlsx`).
  Total 667.594 (reaplicado em 16/11). Se o usuário arrastar a fórmula de novo, as
  exceções somem e o total vai para 1.092.584: perguntar antes de reaplicar;
- a aba "I.R.T.T.__Por bandeira (FINAL)" tem a F como fórmula de status, a AG com o vendedor do CLIENTES e a AH com a
  UF sede; os resumos dela estão em "I.R.T. T. resumo".

**Abas "ALIMENTACAO FINAL", "REDE DE LOJAS FINAL" e "CONSTRUÇÃO FINAL"** (03/11/2026; `avulsos/mapa_final/`):
- uma linha por rede (bandeira), com o grupo administrador numa coluna. Linha de grupo da origem (ex.: "GRUPO TRIGO
  (Spoleto / …)") vira nota nas marcas, para não contar as lojas duas vezes;
- **CNPJ da rede** = operadora das lojas próprias, franqueadora ou dona da marca (CNAE 7740-3/00, holding, indústria),
  ou o CNPJ da origem quando confere (existe, ativo e com o nome). **Nunca franqueado.** Sem certeza, fica em branco
  ("CNPJ NÃO CONFIRMADO"). Conferir o dígito verificador **e** a existência: a aba "ALIMENTAÇÃO (...)", da linha 97
  em diante, tem CNPJs e até redes inventados;
- regra automática para escolher o CNPJ erra muito: o script mostra os candidatos e a decisão é feita à mão, em
  `dados/dec_*.json`;
- complementos: ranking ANAMACO, aba IRTT e redes regionais achadas na Receita por CNAE. Os cortes estão no LEIA-ME
  da pasta;
- na Receita, "ativa" não quer dizer loja aberta (Ricardo Eletro, Saraiva, Mappin). A matriz pode não ser a 0001;
- o CNPJ da Rede Graal que estava na aba IRTT não é da rede;
- Pizza Hut = IMC (master franqueada). KFC = Horizonte Restaurantes (jun/2026). Domino's = Vinci.
- **Níveis do CNPJ** (2ª rodada):
  - confirmado;
  - provável (conferir);
  - "franqueadora não achada": o CNPJ de **uma unidade** vai na coluna de referência, nunca como CNPJ da rede;
  - não confirmado;
  - rede não encontrada.
- **Contagem de lojas pelo nome**: nome completo + CNAE do segmento. "LOJAS X" → "X" só com 2+ palavras: "REZENDE"
  pegava 2 mil empresas. Nome genérico espalhado por todas as UFs (Constrular) não é rede.
- **Região** = UF da sede (Receita > pesquisa > aba de origem > UF com mais lojas), nunca a UF da unidade de referência.
  A aba "MAIORES POR REGIÃO" (top 30 Brasil, top 20 por região) é gerada pelo `grava_abas.py`.
- **CNPJ de uma unidade** (franqueadora não achada) vai também na coluna F, como o usuário fez à mão em 03/11; a G avisa
  "CNPJ DE UMA UNIDADE DA REDE". A aba **R_E_S_U_M_O** (racional e fontes) é regravada pelo `grava_abas.py` (`resumo.py`).
- **Aba POSTOS GAS & CONVENIENCIA FINAL** (`redes_postos.py` → `build_postos.py`, decisões em `dados/dec_postos.json`):
  - redes de postos e de conveniência vêm da Receita por CNAE (4731-8/00 e 4729-6/02);
  - nº de postos das bandeiras vem da ANP (Anuário, tabela 3.17, dados abertos em `dados/anp_dl/`).
  - O nº de uma distribuidora é de postos **com a bandeira**, não de postos próprios. Fecombustíveis e ABIEPS não listam redes.
- **Abas PET SHOP  FINAL (dois espaços no nome) e ESTACIONAMENTO FINAL** (05/11/2026; `redes_pet_estac.py` →
  `build_pet_estac.py` → `grava_pet_estac.py`, decisões em `dados/mk_dec_pet_estac.py`):
  - as abas FINAL antigas têm colunas **U–W do usuário** (STATUS RECEITA, PORTE, STATUS AUTOPEL). **Nunca regravá-las com
    `grava_abas.py`**: aba nova se grava sozinha, e na MAIORES POR REGIÃO e na R_E_S_U_M_O só se acrescenta no fim;
  - pet = pet shop, veterinária, banho e tosa, hotel e farmácia veterinária. Ficam fora agropecuária, cooperativa e loja
    rural (CNAE 4771-7/04 sem nome de pet), hospital universitário e franqueado;
  - estacionamento = CNAE 5223-1/00, sem pátio de veículos apreendidos, guincho ou transportadora. Grupos numa linha
    só: Indigo (com a antiga PareBem), Estapar (com a marca Riopark), Netpark (3 empresas);
  - as redes pet que já estavam na REDE DE LOJAS FINAL aparecem nas duas abas: ao somar, contar uma vez;
  - IPB, ABINPET, ANCLIVEPA, ABRAPARK e Sindepark não publicam lista de redes. ABLA e ABRASE não são entidades do setor
    pet;
  - **aba OUTROS FINAL** (`build_outros.py` → `grava_outros.py`, decisões em `dados/mk_dec_outros.py`): as empresas da aba
    de pesquisa sem aba de mapeamento (beleza, óticas, serviços), com SEGMENTO (PESQUISA) e SUBSEGMENTO nas colunas X–Y.
    A escolha automática do CNPJ exige CNAE do subsegmento e descarta associação de franqueados;
  - corte regional "top N com X+": ao excluir uma candidata, entra outra. Buscar na Receita todas as candidatas acima do
    corte mínimo de uma vez (`q16`), e não só as N primeiras.

**Aba FULLFILMIT_INDUSTRIA FINAL** (19/11/2026; `mapa_final/industria/`, roteiro na sessão de 19/11):
- grandes indústrias: pneus, FMCG, farma/médica, eletro/linha branca, têxtil/calçados, automotivo, química/embalagens,
  móveis/construção, óleo/lubrificantes e marcas com selo Procel/Conpet/ENCE. Layout das abas FINAL (cabeçalho na linha 6,
  A–AA); a E é o nº de **unidades** (estabelecimentos ativos de todas as raízes da linha);
- universo = Receita por CNAE + corte por capital + listas com nome (Exame Melhores e Maiores 2026, ANFAVEA, ANIP, ELETROS,
  PBE) + líderes de capital fechado. Decisões à mão em `mapa_final/dados/dec_industria.py` (local, tem raízes de CNPJ);
- porte pela receita da Exame (A ≥ 1 bi, B ≥ 300 mi, C ≥ 20 mi) ou, sem ela, pelo capital social (A ≥ 500 mi, B ≥ 100 mi,
  C ≥ 10 mi), com nota;
- STATUS pelo motor de 16/11 com a **família IND** (`motor.py` COMPAT, `coleta.py` FINAIS). Revisar os fracos à mão
  (exclusões no `status_autopel/dados/manuais.json`). A IND **não cria nome ambíguo** para as outras abas (NATURA);
- **ampliação (19/11, 2º pedido)** com `amplia_industria.py`: 3 maiores por UF e segmento (capital >= R$ 10 mi, matriz com
  CNAE industrial), cooperativas grandes (capital >= R$ 5 mi ou 4+ unidades industriais; fora as em liquidação/falidas/SCP) e
  associadas da ABIA, ABRAFATI e ABRAMAT (nome → raiz conferido à mão em `ASSOC_RAIZ`/`ASSOC_FORA`). Cooperativa: porte pela
  receita (Forbes Agro100/OCB, `RECEITA_EXTRA`) ou pelo nº de unidades industriais, porque o capital (quotas) não mede o
  tamanho. O `grava_industria.py` regrava a aba e troca os blocos que ele mesmo pôs na MAIORES POR REGIÃO e na R_E_S_U_M_O.

**Revisão do STATUS de 19/11/2026 (caso "Koni Store")** (`status_autopel/`, sessão de 19/11):
- rodar com os relatórios do dia: `atualiza_clientes.py` (Clientes, Ultimo faturamento, FAT do mês e Pedidos abertos da pasta
  `CSV\` do TOTVS sobre o `clientes.pkl` de 16/11). Pedido em aberto não conta como compra;
- **mesma marca = um status**: mesmo CNPJ e o nome de uma no começo da outra (4+ letras: "KONI" x "KONI STORE") ou só uma
  palavra de formato a mais (`FORMATO`: PIZZARIA, CLUBE, LOJAS, DROGARIA…; HIPER/ELETRO/MINI não, "ELETRO MATEUS" é outra marca);
- **CNPJ de uma unidade** (coluna H das FINAL, ou G = "CNPJ DE UMA UNIDADE"/"FRANQUEADORA NÃO ACHADA") vai em `raizes_ref`:
  vale como vínculo, mas não trava a junção com a mesma rede (a franqueadora nas listas da Alessandra);
- linha de grupo "X (A / B / C)" não empresta à marca o nome de **outra marca com linha própria** (`alheios` no `avalia.py`);
  o CNPJ da linha de grupo continua valendo para a marca;
- `manuais.json`: `produtos` (nome da rede → texto do produto depois da medida, sem travas) e exclusões valem também para
  código e grupo do IRTT;
- **conferir sempre** com `auditoria.py` (conflitos de status na mesma raiz/nome e pistas fracas não aceitas) e
  `conferencia_1911.py` (planilha para o usuário). Gravar só as diferenças: `prepara_gravacao.py` → `so_diferencas.py` →
  `grava_celulas.ps1` (célula por célula, abas com filtro);
- as listas da Alessandra/TOP 50 e a VF mudaram em 17/11 (cabeçalho na linha 6/8, VF com 2 colunas na frente): `coleta.py` e
  `prepara_gravacao.py` leem pelo cabeçalho e param no fim da tabela (o usuário põe dinâmicas embaixo dos dados);
- **CNPJ das listas da Alessandra conferido na Receita** (`mapa_final/raiz_receita.py`, várias raízes de uma vez): em 17/11 a
  AZZAS 2154 ficou com o CNPJ do Magazine Luiza. Conferir razão e fantasia contra o nome da linha antes de gravar CNPJ.

**STATUS AUTOPEL refeito em 16/11/2026** (`avulsos/status_autopel/`; o de 05/11 errou redes grandes):
- **a compra de qualquer cliente ligado à rede conta**: franqueado, associada, distribuidor da rede, cliente no grupo com o
  nome da rede, comprador de produto personalizado (nome da rede logo depois da medida, ex. "80X40M <REDE>");
- todos os caminhos juntos (CNPJ, códigos/grupos do IRTT, razão, associadas da FARMACIA VF, `grupos_redes.json`, grupo
  do cliente, nome, e-mail, produto). As travas contra falso vínculo estão no `motor.py`;
- **validação com o CRM (16/11, 2ª rodada):** `crm_compara.py` compara com o arquivo do CRM. Travas novas no `motor.py`
  (grupo igual respeita CNPJ de outra rede, ramo, segmento e UF; nome curto igual e posto só na mesma UF; razão igual com
  outra raiz = homônimo; código de operador logístico só nas lojas com o nome da rede). Ligação curada da Alessandra:
  nome igual ou palavra própria, nunca "PARK"/"POSTO". Vínculos e exclusões manuais e marcas que **não herdam** a compra
  de outra marca do grupo (decisão do usuário) em `status_autopel/dados/manuais.json` (local);
- **revisão final (16/11, 3ª rodada):**
  - a "última compra" é a **compra mais recente** entre os vínculos (cliente e vendedor dela);
  - loja sem segmento (endereço de entrega "E001") herda o segmento das outras lojas do código;
  - estacionamento e posto exigem a mesma UF nos vínculos fracos;
  - nome genérico revisado à mão só vale por vínculo forte (`so_fortes` no `manuais.json`);
  - **marca não herda de outra marca do grupo** (decisão do usuário): no cluster com várias marcas, cada marca das abas
    FINAL/IRTT é avaliada só com as linhas dela e a linha do grupo (Alessandra/TOP 50) fica com o grupo. A FARMACIA VF não
    se separa (rede herda das associadas). Marcas do mesmo CNPJ ficam juntas;
  - regra 9 em todos os grupos do IRTT (exceções conferidas em `grupos_ok`). Código que o IRTT repete em várias bandeiras
    (distribuidor ou holding do grupo) só vale com o nome ou o CNPJ da bandeira no cliente;
  - conferir com `revisao_fontes.py` (vendedor = CADASTRO DE CLIENTES.RLT; data contra o ultimo fat);
- **revisão de certeza (16/11, 4ª rodada):**
  - **compra = nota com valor > 0** (devolução/valor zero não conta; o ultimo fat só tem valor > 0);
  - bandeira nacional de combustível (Shell, Ipiranga, Petrobras…) vale em qualquer UF; o grupo do cadastro pode vir
    cortado ("POSTOS SHEL");
  - marcas do mesmo CNPJ: a compra pelo CNPJ vale para todas, o produto com o nome de uma é só dela;
  - conferir sempre com `confere_bruto.py` (arquivos brutos, ~12 min, sozinho na máquina), `confere_compradores.py`
    (maiores compradores → mapa) e `confere_final.py` (dinâmicas, textos, organograma, células de erro);
  - a data do ultimo fat que não está nas bases vale (notas de outros canais e de antes de 2020; o CRM usa a mesma);
- **resumos com texto fixo** ("FARMACIA VF RESUMO", "… port A e B", "I.R.T. T. resumo") não acompanham a dinâmica:
  depois de mudar status, reescrever os números do texto (`grava_status.ps1` aceita o tipo `n`, número). **Não renomear o
  título da coluna AG da IRTT**: uma cache de dinâmica usa o campo;
- **revisar à mão toda rede cujo status depende só de nome/e-mail/produto e toda rede que perdeu o ATIVO**
  (`revisa.py`) antes de entregar; planilha de conferência para o usuário aprovar antes de gravar (`conferencia.py`).
- gravação (16/11): `prepara_gravacao.py` → `grava_status.ps1` (cópia, Excel) → `confere_gravacao.py`. **Aba com filtro
  ligado (IRTT): gravar célula por célula** (em bloco, o Excel pula as linhas ocultas e desloca tudo);
- **layout novo:** as 6 abas FINAL têm Y "ÚLTIMA COMPRA AUTOPEL", Z "VENDEDOR (CADASTRO)" e AA "COMO FOI ACHADO";
  **FARMACIA VF sem as colunas I e J** (fica a H, considerado; todo script lê a aba pelo cabeçalho); o STATUS AUTOPEL dela está na **N**, com
  ATIVO / INATIVO / NÃO É CLIENTE; a fórmula de caixas usa U e V1:V4. Os scripts acham as colunas pelo cabeçalho.

**CNPJ e caixas nas listas da Alessandra Dayan** (17/11/2026; `mapa_final/cnpj_alessandra*.py` → `top50_cnpj_caixas.ps1` →
`confere_top50.py`, roteiro no LEIA-ME da pasta):
- "Alessandra Dayan VF" e as 11 "(TOP 50)": cabeçalho na linha 6, tabela a/b/c/d nas linhas 1–4 (I letra, J valor; na VF a K
  = supermercado), I "CNPJ" (matriz da marca) e J "Total de caixas/ mês" (supermercado 20/15/10/8; o resto 17/12/7/4).
  Na VF, desde 17/11 o quadro é do usuário, por segmento (F1:P5, letras E2:E5, cabeçalho na linha 8), e a J usa
  ÍNDICE/CORRESP pelo SEGMENTO e pela letra do PORTE;
- CNPJ = o CONFIRMADO da aba FINAL ligada ou o da linha de rede da FARMACIA VF / SUPERMERCADOS (reuniao) / IRTT; PROVÁVEL
  só com a razão da marca e com comentário "CNPJ provável (conferir)". Unidade de franquia, NÃO CONFIRMADO, farmácia
  avulsa com o mesmo nome e empresa de outra UF ficam em branco. A matriz pode não ser a 0001 (Grupo Mateus);
- a BrasilAPI às vezes diz "não encontrado" para CNPJ que existe: conferir no CNPJ.ws ou no CNPJá aberto
  (`open.cnpja.com/office/<14 dígitos>`, 5 por minuto, traz o QSA) antes de tirar;
- **Nomes e LinkedIn de compras/diretoria** (17/11): busca pública `site:br.linkedin.com/in "<marca>" + cargos` pelo Firecrawl
  (os buscadores por script não trazem LinkedIn). Apollo, Lusha e ZoomInfo do usuário não buscam pessoas (plano). **E-mail de decisor já mapeado** (15/12): o Lusha Free (40 créditos/mês) acha pelo link (`prospecting_contact_search` com `linkedinUrls`, 1 crédito por 25) e revela o e-mail por 1 crédito (`waterfallEnabled: false`); o Apollo Free bloqueia enriquecimento pela automação, mas **pela tela** (usuário logado no navegador embutido, busca de pessoas → "Access email") revela com 1 crédito e limite de 10 ("Email enrichment N / 10"); o ZoomInfo acha a pessoa mas não libera o e-mail. Revelar só quem está na rede certa. Só vale cargo
  atual; resultado em tsv local (tem nomes) e planilha por `contatos_linkedin_planilha.py`. Rede pequena quase não tem perfil.
  Rede pequena: sócios do QSA (`socios_receita_qsa.py`) e busca "<rede>" + comprador. Link `google.com/goto` → `curl -w %{redirect_url}`.
- **Busca de pessoas no LinkedIn pela conta do usuário** (24/11; `mapa_final/linkedin_lote.py` + `linkedin_funcoes.txt`):
  a conta gratuita tem **limite mensal de pesquisas** (~250; depois só 3 cartões por busca, volta no dia 1º). Ir devagar
  (12 por lote, 7–14 s entre buscas: 24 seguidas derrubaram a sessão). Gravar cada lote em disco: o localStorage some quando a sessão cai.
  A aba **Pessoas** da empresa (`/company/<slug>/people/`, achar o slug pela busca de empresas) lista funcionários mesmo com o
  limite. Sem crédito do Firecrawl, o WebSearch com `allowed_domains: ["linkedin.com"]` também traz perfis públicos (cargo
  só pelo trecho: marcar "[aproximado]"). Navegação automática seguida derrubou a sessão 3 vezes e abriu "Verificação de segurança" (25/11): parar e deixar
  o usuário resolver; nunca contornar. Filtro da VF (drogarias): `mapa_final/filtro_vf.ps1`.
- **Decisores de uma lista de redes** (07/12; `mapa_final/decisores_planilha.py`): RESUMO rede × cargo + DECISORES com
  nível de confiança. Em 07/12 o login do LinkedIn **não ficou salvo** no navegador embutido (voltava ao login): usar a busca
  pública com cargos amplos (comprador, suprimentos, logística, sócio) + "CEO da <rede>" em notícias/QSA. Na 3ª tentativa
  funcionou: o usuário entra pelo painel e as trocas de página são feitas **por `location.href` via JavaScript** (a navegação
  da ferramenta derrubava a sessão); busca `/search/results/people/?keywords="<rede>" <cargo>`, uma palavra de cargo por vez.
  **Entrega no MAPA** (pedido do usuário, sem arquivo separado): aba "DECISORES DD.MM.AAAA" com Nome | Cargo | LinkedIn por
  nível (CEO, diretoria, gerência, coordenação), feita com `decisores_mapa.py` → `decisores_grava.ps1`. Complemento de 08/12 pelas
  redes visíveis num filtro da VF: `decisores_mapa.py` com o TSV de redes → `decisores_anexa.ps1` (acrescenta no fim da aba; o filtro
  da VF não se mexe). Aba de **uma** rede (ex.: DROGAL, 08/12): `decisores_aba_rede.ps1` com o TSV nivel|nome|cargo|link|fonte|ja_no_mapa. Conferir a empresa atual de cada pessoa (coluna opcional `conferencia` → H; `-Substituir` regrava a aba) pelo buscador, uma busca por nome + rede: o **Jina Reader** (`r.jina.ai`) só lê o 1º perfil do LinkedIn e depois cai no login (08/12).
  Melhor (14/12): `firecrawl_scrape` do perfil com `formats: ["summary"]` (quase sempre 0 crédito) diz o cargo e a empresa
  **de hoje**; o trecho do buscador mostra experiência antiga como atual. Depois de gravar abas pelo Excel, conferir com
  `mapa_final/difere_abas.py ORIGINAL COPIA` (abas antigas célula a célula, filtro e ocultas da VF, macro, dinâmicas).
  **A VF filtrada esconde redes**: antes de dizer que uma rede "não está no MAPA", olhar as linhas ocultas.
  **Ampliar decisores de uma rede grande** (14/12): `people_company_search` do Firecrawl com o domínio da rede e cargos
  específicos ("gerente de compras", "compras indiretas", "gerente de centro de distribuição"; ~1 crédito por pessoa),
  depois tirar quem já está na aba e regravar com `decisores_aba_rede.ps1 -Substituir`. O Jina não serve (login/chave).
- **Contatos dentro do MAPA** (23/11; `contatos_mapa.py` → `grava_contatos.ps1`): Alessandra Dayan VF P:AD (5 cargos × Nome/
  LinkedIn/Cargo, cabeçalho do usuário em P7:AD8, filtro mantido) e AB:AP nas ESTACIONAMENTO/POSTOS FINAL (cabeçalho copiado
  da VF para AB5:AP6). Sem arquivo e sem aba novos (pedido do usuário).
- **Aba "evolução 2026"** (01/12; `organograma/evolucao_2026.py` + `evolucao_crm.py` → `evolucao_monta.py` → `evolucao_grava.ps1`):
  por pessoa e mês, clientes por status (no/fora do segmento, aderência pela exportação da carteira do CRM), vendas faturadas e
  pedidos (Pedidos emitidos, pela carteira do cliente: a nota sai no nome do diretor), leads, ligações e comentários (CRM, só
  foto do mês corrente: o CRM não guarda histórico; rodar todo mês). O CRM abre logado no Chrome do usuário (Claude in Chrome).
- **Aba TRACKING** (01/12; `avulsos/tracking/`: `vendas_base.py` → `tabelas.py` → `tracking_grava.ps1`): painel com 15 dinâmicas e
  28 segmentações sobre as abas TRACKING VENDAS / CLIENTES / LEADS (racional da "2024 vs 2025 (Visao Cliente)" do TRACKING
  AUTOPEL v3 + carteira por status + leads do CRM). Dinâmica pelo COM: valor com nome diferente do campo; `NumberFormat` do campo
  de valor em português; filtro de página precisa de 2 linhas livres acima; `RowGrand` = coluna de total.
- **Aba CONSUMO (HISTORICO)** (02/12; nível EMPRESA = raiz do CNPJ da nota, porte e médias por empresa; `avulsos/tracking/consumo_base.py` → `consumo_grava.ps1 -Ate DD/MM/AAAA`): quantidade (QUANT)
  por segmento › macro (BOBINAS/ETIQUETAS/TAG pelo começo da DESC_FAMILIA) › micro família, dos 4 arquivos "faturamento 2025/2026",
  com base na aba CONSUMO (BASE). Período comparável **pelo dia** (1º/jan até a última data de 2026). Quantidade na unidade de venda.
  Cliente como último nível, porte = curva ABC do valor no segmento (80/15/5), média mês (2025 ÷ 12, 2026 ÷ meses até a data) e
  tabela pronta de média por cliente (`medias.tsv`: a dinâmica não conta clientes distintos).
- **Antes de gravar no MAPA, compará-lo com a última cópia gravada** (01/12 ele voltou sozinho à versão da manhã às 18:33).
- mexeu nas TOP 50: rodar `org_dados` → `org_impressao` → `org_detalhe.py` → `org_detalhe.ps1` (a CONFIG DETALHE guarda a
  linha do cabeçalho) e o teste da macro.

**Caixas por mês nas abas FINAL** (06/11/2026; `mapa_final/caixas_final.ps1`):
- desde 06/11, as 7 abas FINAL têm **o cabeçalho na linha 6**, como a FARMACIA VF;
- nas linhas 1–4 fica a tabela a/b/c/d (17/12/7/4, copiada da FARMACIA VF W1:X4): a letra na W (OUTROS: Y) e o valor na
  coluna nova;
- coluna nova "Total de caixas/ mês" (X; OUTROS: Z) = valor da 1ª letra do PORTE × N(Nº DE LOJAS);
- os scripts acham o cabeçalho sozinhos (`linha_cab`), e o `org_dados.py` lê a W na linha 6;
- **não ler as abas FINAL pela linha 1**.

**STATUS RECEITA / PORTE / STATUS AUTOPEL** (colunas U–W das abas FINAL e ao lado das tabelas da Alessandra Dayan,
05/11/2026; `mapa_final/status_*.py`):
- **STATUS AUTOPEL** (regra do usuário):
  - ATIVO = última compra há menos de 360 dias (contados do dia);
  - INATIVO = comprou há mais tempo **ou** está cadastrado no TOTVS sem nota;
  - NÃO É CLIENTE = nem cadastro nem compra.
  - "LEAD NO CRM" e "INATIVANDO" eram do CRM e saíram.
- **Datas:** bases de faturamento + o `Ultimo faturamento - SQL.csv` **do dia**, da pasta de relatórios TOTVS (`CSV\`,
  atualizado diariamente, como o `Clientes - SQL.csv`).
- **Vínculos** além das regras gerais:
  - grupo do cadastro (Descrição) com o mesmo núcleo da rede;
  - parênteses sem "+" no nome não viram nome de busca;
  - grupo administrador só é nome de busca se tiver uma rede só;
  - produto personalizado comprado por quem revende papel (distribuidor, logística, suprimentos) não vale;
  - comprador disputado por 2 redes vale para a da mesma UF.
- **PORTE:**
  - o valor que o usuário já gravou fica;
  - senão, o faturamento do IRTT por bandeira (o "valor do GRUPO" só vale para a linha que é o grupo inteiro);
  - senão, nº de lojas × média por loja do tipo: franquia R$ 1,49 mi (ABF), lojas e construção R$ 7,42 mi (IRTT), posto
    R$ 15 mi (ANP), estacionamento R$ 2,26 mi (Estapar), minimercado autônomo R$ 0,13 mi (Market4U).
- Revisar à mão os vínculos fracos e os status que mudaram antes de gravar. A planilha de conferência (data, vínculo,
  cliente) vai para a pasta do usuário, fora do git.
- **Alessandra Dayan:**
  - desde 05/11, cada tabela tem STATUS RECEITA, PORTE e STATUS AUTOPEL logo depois da BASE;
  - as tabelas a partir de CONVENIÊNCIA andaram 2, 4, 6 e 8 colunas;
  - os endereços "Alessandra Dayan: XX" da coluna ORIGEM foram atualizados. O de-para está em
    `dados/alessandra_refs_0511.json`, e o `alessandra_cruzamento.json` ainda usa os endereços antigos;
  - **endereço de célula escrito em texto não anda sozinho**: antes de inserir colunas, procurar referências em texto.

**Aba "ORGANOGRAMA"** (04/11/2026; `avulsos/organograma/`, "constante organograma"):
- a equipe e a carteira vêm das telas do CRM, transcritas em `dados/equipe.json` (local, com nomes);
- potencial = linhas com STATUS AUTOPEL diferente de ATIVO (coluna W das abas FINAL, coluna N da FARMACIA VF). É do
  segmento: não somar entre pessoas. Desde 16/11 são 3 métricas: **POTENCIAL REDES** (linhas), **POTENCIAL PDV** (soma
  do nº de lojas) e **POTENCIAL Nº DE CAIXAS** (soma do total de caixas/mês; associações da VF sem contagem dupla);
- gravada pelo Excel (COM) numa cópia. Conferir as outras abas célula a célula; nos nomes definidos só entra a área de
  impressão.
- **a aba ORGANOGRAMA do arquivo tem um layout anterior ao do `org_layout.py`** (resumo e legenda depois das caixas).
  **Desde 16/11 a aba foi regravada pelo `org_layout.py` (3 métricas) e o `org_potencial.py` não acha mais o cabeçalho.**
  Para atualizar o potencial depois de mudar status: `org_dados` → `org_layout` → `org_impressao` → `org_detalhe` e, numa cópia,
  `org_detalhe.ps1` → `org_grava.ps1` (layout) → `org_grava.ps1` (impressão); conferir com `org_confere.py` (30/11);
- potencial desde 05/11: também POSTOS E CONVENIENCIAS, ESTACIONAMENTOS e PET SHOP (coluna W das abas FINAL novas);
- **duplo clique nos números da impressão** (06/11): o MAPA virou **MAPA MERCADO V2.xlsm**. A macro (`organograma/vba_*.txt`)
  monta a aba DETALHE na hora, e nenhuma lista fica guardada no arquivo. Detalhes no LEIA-ME da pasta:
  - carteira pelo CSV do dia do TOTVS;
  - potencial pelas abas;
  - significado de cada número na aba oculta CONFIG DETALHE;
  - a DETALHE é apagada ao abrir e ao fechar, sem marcar o arquivo como alterado.
- **Carteira pelo arquivo do CRM** (10/11/2026; `org_carteira.py`):
  - entrada: `carteira-AAAA-MM-DD-HHMMSS.xlsx` baixado do CRM, uma linha por loja (Vendedor, Status, Aderência);
  - contar por vendedor + código de cliente do TOTVS (pelo CNPJ). Supervisão = soma da equipe; diretoria = tudo menos
    a carteira "INATIVOS";
  - o nome do vendedor no CRM é o **nome reduzido** do TOTVS (coluna "Nome Reduzid" do Ultimo faturamento).
- **Linha "Ale Dayan" nas caixas** (10/11; o usuário recusou os quadros separados): as 11 abas "<SEGMENTO> (TOP 50)"
  (cabeçalho na linha 6 desde 17/11, antes na 3; EMPRESA e STATUS AUTOPEL):
  - em cada caixa de vendedor, venda interna e representante, 3 números: ativos (verde), inativos (amarelo) e não é
    cliente (cinza), somando as listas dos segmentos da pessoa (mapa `ALE_SEG` no `org_impressao.py`; Cosméticos = Beleza);
  - a legenda fica só na última folha de cada equipe, por falta de espaço;
  - as abas são achadas pelo nome com os espaços normalizados.
- **Divisão de segmentos por equipe** (11/11; `org_divisao.py` + `dados/divisao_<SUP>.json`, local):
  - troca nome, perfil e segmentos de quem está na lista e cria os vendedores novos com carteira zero;
  - quem não está na lista (venda interna, representantes) e a outra equipe ficam como estão;
  - "REDE SMART" é grupo de clientes do CRM (supermercados), não segmento, e não tem lista de potencial;
  - o "no segmento" continua sendo a Aderência do CRM (decisão do usuário);
  - com caixas novas, a aba ORGANOGRAMA é regravada inteira pelo `org_layout.py` (e não pelo `org_potencial.py`);
  - a impressão tem no máximo 8 caixas e 13 linhas de carteira por folha: hoje são **8 folhas**.
- **Carteira do CRM = TOTVS:**
  - um cliente por **vendedor + código de cliente**; status pela nota mais recente das lojas do código (ativo ≤ 290 dias,
    perdendo ≤ 365);
  - no segmento = segmento do cliente entre os segmentos do vendedor;
  - bate quase exato por pessoa. Supervisão = soma da equipe; diretoria = diretores no TOTVS (aproximado);
- a aba **"ORGANOGRAMA impressao"** tem as mesmas informações em 7 folhas A4 paisagem a 100% (a 7ª, segmentos ×
  responsáveis, desde 05/11):
  - **Verdana, tamanho 10 ou maior, sem itálico** (pedido do usuário);
  - a equipe maior ocupa 2 folhas, e a carteira tem uma folha por equipe;
  - quebras manuais e todas as alturas fixas, estimadas pela largura das letras;
  - é feita por `org_impressao.py`, com o mesmo `org_grava.ps1`;
  - conferir com `org_png.ps1` (imagem de cada folha) e `org_confere.py`.
  - **largura real da Verdana** (`verdana10.txt`, de `mede_verdana.ps1`) com 10% de folga. O script para se uma palavra
    não couber na célula;
  - a impressora daqui só imprime ~757 pt de largura. A aba tem 740 pt (colunas de 16 px e folgas de 5 px). Conferir
    `PageSetup.Pages.Count` (11 desde 17/11, paginação pela altura real) e `VPageBreaks.Count` = 0 pelo COM.
  - **resumo do estudo para a diretoria** (17/11): folhas 10 e 11, a partir da linha 183 (método, premissas de caixas,
    regra do status, fontes por dado e cuidados). Texto fixo no `org_impressao.py`: mudou premissa ou fonte, trocar ali.

---

## 🛒 Planilha de compras ("Relatorio Revenda atualizado.xlsx", 23/10/2026)

- Fica em `Planejamento comercial_AUTOPEL\2026\COMPRAS\`. Na mesma pasta há um `Relatorio Revenda atualizado....xlsx`
  (com reticências), que o usuário deixa aberto: não confundir os dois.
- Aba "Geral (arq. …)" = tabela `Table1`:
  - **A–X vêm do TOTVS e não se alteram.** As outras colunas são fórmulas;
  - quase todas as ~65 dinâmicas do arquivo (abas "(vf)", PLANO de AÇAO, dinamicas…) usam a cache da Table1.
- Conta do TOTVS: `Comprar (F) = PontoPedido (E) − (Disponível O − VendProt P + Comprado R)`:
  - positivo = falta, negativo = sobra;
  - PontoPedido = 2 meses de MedContr (I); PontoPedido 0 = não ter estoque;
  - a coluna O pode vir com a vírgula perdida (quantidade fracionada): o saldo confiável é E − F.
- Programação do trimestre nas colunas **"Compra mês vigente / próximo mês / mês subsequente"** (AT/AV/AX qtd,
  AU/AW/AY R$; até 23/10 se chamavam "GPT previsao OUTUBRO/NOVEMBRO/DEZEMVRO"):
  - cada mês volta o saldo ao PontoPedido e desconta 1 MedContr entre um mês e o seguinte;
  - com PontoPedido 0 só compra no mês vigente, e só o que já foi vendido sem estoque;
  - GROK e deepSEAK são cópias antigas;
  - **renomear coluna da Table1 tira o campo das dinâmicas.** Para trocar nome sem perder campo nem formatação:
    `avulsos/compras/renomeia_previsao.py` (coluna da tabela + `cacheField` da cache, juntos, no XML) e depois
    `renomeia_previsao.ps1` (atualiza e devolve as larguras); conferir com `confere_renomeia.py`.
- Tracking da aba dinamicas (AC:AJ):
  - R$ por mês = `SOMASES` na Table1 (todos os SKUs);
  - Marcas e SKUs = dinâmicas filtradas em Comprar > 0;
  - os dias anteriores são digitados pelo usuário.
- Colunas do usuário depois da CF (23/10): CG "PB" (refaz o Comprar) e CH "Coluna1" (PB = Comprar). As colunas da revisão
  vêm depois: CI Saldo hoje, CJ/CK Compra trimestre QTD/R$, CL Situacao compra. A tabela costuma estar **filtrada**
  (ex.: Coluna1 = VERDADEIRO).
- Reaplicar a revisão num arquivo do TOTVS:
  1. `revisa_relatorio_revenda.ps1` (tira e devolve o filtro);
  2. `renomeia_previsao.py` + `.ps1`;
  3. `devolve_layout.py` com o arquivo de partida como referência;
  4. conferir com `confere_revenda.py` e `confere_renomeia.py`.
- 5 SKUs com estoque fracionado vêm com o Disponível sem vírgula (`diagnostico_disponivel.py`).
- **Metodologia CLAUDE (26/10):**
  - colunas CM–CR (6 pedidas) e CS–DE (13 auxiliares) da Table1;
  - parâmetros na aba "param CLAUDE" (tabela `ParamClaude` e nomes `CLAUDE_*`);
  - análise na aba "analise compras CLAUDE";
  - revisão padrão: A 7 dias, B 15, C 30 (decisão do usuário em 26/10). Nível de serviço: A 95%, B 90%, C 80%.
  - Refazer 1 vez por mês com `avulsos/compras/claude/` (README no topo de cada script):
    1. `carrega_fotos`, `analisa_fotos`, `carrega_protheus`, `analisa_compras`, `extrai_demanda`;
    2. `gera_parametros`;
    3. `exporta_claude`;
    4. `grava_claude.ps1`;
    5. `devolve_layout`.
  - Conferir as colunas com `calcula_claude.py`.
  - Saúde do estoque (IQR, slow, phase out), triagem para e-commerce e concentração de clientes (26/10): seções 7–9 da
    análise e 9 colunas no fim da ParamClaude. Refazer com `saude_ecommerce.py` → `grava_saude.ps1` → `devolve_layout`
    (`--exceto` as 2 abas) → `confere_saude.py`. O comprometido (Reserva + VendProt) conta como saudável.
- Fontes de compras em `COMPRAS\IA (compras)`:
  - subpastas de `eu\`, uma por pessoa da equipe:
    - fotos diárias do Relatório de Revenda;
    - relatório do Protheus com MES_01..03, fornecedor e PEDIDO;
    - boletins de ruptura;
  - `TOTvS`: HistoricodeCompras (entradas desde 2018, sem número do PC) e OrdemCompra (PCs em aberto);
  - `PowerBI`: exportações e telas.
- MES_01 = mês anterior. O prazo real se mede pelas fotos: 1º dia em que o PEDIDO aparece → ULT_COMPRA quando ele
  some.
- **MRP em HTML** (`Downloads\Autopel_MRP_*.html`, feito fora daqui), explorado em 26/10:
  - o campo "Revisão" não muda a conta, a segurança entra duas vezes no alvo e as OCs não são descontadas por padrão;
  - o prazo é de 15 dias para todos, e a demanda vem das bases de faturamento parciais;
  - para abrir no navegador embutido, servir por `http.server` (`.claude/launch.json`, `mrp-html`);
  - detalhes na sessão `2026-10-26 - metodologia CLAUDE…`, 3ª parte.
- **Aba ATLxKALUNGxML** (13/11/2026; `avulsos/compras/kalunga/`): SKUs da Geral com família MACRO/MICRO e EAN da
  Kalunga. `cruza_kalunga.py` (vínculos já pesquisados > código do fabricante > texto) → `grava_atl.py` (XML da aba).
  A aba `kalunga_ean` tem o nome com acento quebrado (UTF-8 lido como latin-1). Família: a do produto Kalunga no site
  (`familias_site.py`, ~50 min, json fora do git) > a do produto parecido > a da descrição.
- **Refazer o Relatorio de Revenda sem o Power BI** (25/11; `avulsos/compras/reproduz_revenda.py`): a Geral sai só do
  EstoqueNecessidade (filial 05, ATIVO, RV/PA; MedContr = teto da média de MES_01..03; preços = teto a 2 casas). Só a
  **MedVenda** (e a Total Media) vem de fora; HistoricodeCompras e OrdemCompra não entram na Geral.
- **Gerar o Relatorio de Revenda sem o Power BI** (26/11; `avulsos/compras/gera_revenda.py`): só do EstoqueNecessidade, mesmo
  layout do Power BI (Geral + uma aba por comprador). MedVenda = MedContr e Total Media = MedContr × Ult.Preco (decisão do
  usuário: a MedVenda do Power BI é fixa e desatualizada). Confere com `--modelo` o relatório do Power BI.
- **Revisar a projeção de 3 meses com os números do dia** (só leitura): `avulsos/compras/revisa_projecao.py`. Mostra
  divergências, Comprado vencido ou sem data, rupturas que o Comprado já cobre e cenários (sessão de 05/11).
- Script: `avulsos/compras/revisa_relatorio_revenda.ps1` (+ `confere_revenda.py`). Sessão: `docs/sessoes/2026-10-23 -
  revisao do relatorio revenda (compras).md`.
- **Versão "(PEDIDOS PORTAIS)"** (08/12/2026; arquivo separado, **o original não leva essa conta**): a aba PEDIDOS PORTAIS
  (exportação do Power BI) alimenta a coluna DH "Ped_Portais" por PROCV do código. O pedido do portal sai do saldo
  (`CI − DH`) nas **três** fórmulas AT, AV e AX (mudar só a AT reduz os meses seguintes por engano). Em item com sobra,
  o próximo mês também sobe. Scripts: `avulsos/compras/pedidos_portais.ps1` → `devolve_layout.py` → `confere_portais.py`.
  - O "Comprar" do TOTVS/Power BI **não** considera os portais. **VendProt e Ped_Portais são informações distintas que se
    complementam** (confirmado pelo usuário em 08/12): descontar as duas está certo, não há contagem em dobro.
  - No Excel daqui a função é `MÁXIMO` (não `MÁX`).
  - **Mudou a conta de compra, conferir os filtros:** a PLANO de AÇAO filtra pela coluna auxiliar BJ e a contagem de SKUs
    pela BF, que olhavam o "Comprar." do TOTVS. Na versão dos portais olham a AT (`pedidos_portais_filtro.ps1`).
  - **Mudou a conta, atualizar também os textos** (LEIA-ME COMPRAS com a calculadora e o "como ler" da PROGRAMACAO
    TRIMESTRE): `pedidos_portais_textos.ps1`, uma vez por arquivo, depois dos outros dois.
  - **A PLANO de AÇAO tem anotações digitadas ao lado da dinâmica** (colunas R–V): ao mudar o filtro ou atualizar com
    produtos novos, elas ficam na linha antiga. O script as leva para o mesmo produto; depois de um "Atualizar Tudo" manual,
    avisar o usuário para conferir.

---

## ✅ ISO de compras (auditoria, desde 10/11/2026)

- Contexto da reunião de abertura em `docs/sessoes/2026-11-10 - ISO compras (transcricao da reuniao).md`: homologação de
  fornecedores (insumos e supply), controle de validade, riscos/oportunidades (MGR/MGO, 5W2H), manual de fornecedor,
  FSC em dezembro e ISO em dezembro/janeiro.
- **Transcrever áudio de reunião:** `avulsos/midia/transcreve.py` (faster-whisper `small`, local, ~1,3× o tempo real).
  Salvar a transcrição **fora** de `Bases Claude` (é `.txt` e entraria no git). Se o PC desligar, retomar com `--inicio`.

## 🎞️ Fotos, vídeos e apresentações (29/10/2026)

- **Paleta Autopel** (11/12): ciano 0290B7, turquesa 0682A5, médio 077B9D, petróleo 0D647F, títulos 115E7D, cinza 7D7D7D,
  branco. Atalhos: `/paleta-autopel` (skill de usuário) e cores de tema "Autopel" no Office (14/12). Slides novos num deck
  existente: pptxgenjs na paleta + `avulsos/apresentacoes/insere_slides.ps1` (PowerPoint COM).

- Aqui não há ffmpeg, Pillow, OpenCV nem python-pptx.
  - **Fotos:** folha de contato numerada só com as fotos únicas (`avulsos/midia/folha_contato.ps1`, System.Drawing).
  - **Vídeo:** servir a pasta com `avulsos/midia/serve_range.py` (entrada `videos-kh` em `.claude/launch.json`),
    abrir no navegador embutido e desenhar quadros a cada 5–6 s num `<canvas>`. Vídeo do LinkedIn: abrir a URL do mp4
    numa aba (o post tem tela de login por cima). O áudio não dá para ouvir: perguntar ao usuário o que é falado.
  - **PPTX:** texto direto do XML do zip e imagens dos slides pelo PowerPoint (COM `Slide.Export`), numa cópia.
- **Regravar vídeo no navegador** (ex.: tirar marca d'água translúcida, desfocar um logo):
  - WebGL + MediaRecorder em MP4 H.264, enviado por PUT ao `serve_range.py` (3º argumento = pasta de saída);
  - página modelo em `avulsos/midia/remove_marca.html`, local e fora do git;
  - com o painel do navegador oculto, `requestVideoFrameCallback` e `captureStream(30)` ficam lentos: usar laço por
    `MessageChannel` + `captureStream(0)` + `requestFrame()`;
  - detectar na GPU (`readPixels` de áreas pequenas), e não por canvas 2D (~55 ms num quadro 4K);
  - conferir o arquivo com `avulsos/midia/mp4info.py`.
- **`python -I` ignora os pacotes do usuário** (openpyxl, pandas). Usar só em script de biblioteca padrão que lê
  arquivo baixado.
- **No Git Bash, `python -c` não converte `/c/...`:** passar o caminho por `cygpath -m`.

---

## 🧰 Ferramentas da máquina (27/11/2026)

- **O usuário não é administrador do Windows.** Instalador que pede UAC (winget com MSI, como o `OpenJS.NodeJS.LTS`) fica
  parado esperando uma permissão que ninguém pode dar. Instalar **só para o usuário**: zip oficial extraído em
  `%LOCALAPPDATA%\Programs\...` e a pasta no PATH do usuário (`[Environment]::SetEnvironmentVariable(..., "User")`).
- **Python 3.12** (Microsoft Store) com pip; não há o launcher `py`.
- **Node.js 26 LTS + npm 11** em `%LOCALAPPDATA%\Programs\nodejs` (zip de nodejs.org, hash SHA-256 conferido contra o
  `SHASUMS256.txt`). Sessão já aberta não enxerga o PATH novo: abrir um terminal novo.
- Atualizar o Node: baixar o zip da versão nova, conferir o hash e trocar a pasta.

---

## 📝 Gravar em planilha do usuário

- **Sempre** fazer backup no scratchpad antes. Confirmar que o arquivo **não está aberto no Excel** (abrir `r+b`).
  Se estiver, pedir para fechar.
- **O MAPA MERCADO de trabalho é `COMERCIAL (NOVO)\MAPA MERCADO V2.xlsm` desde 06/11/2026** (macro do duplo clique na
  ORGANOGRAMA impressao; nomes escolhidos pelo usuário):
  - o .xlsx anterior virou `MAPA MERCADO (MARCOS).xlsx` (com a DETALHE fixa e os links de 06/11). Não gravar nele;
  - a gravação pelo XML (`gravar_coluna_xml.py`) e pelo Excel (COM) funciona igual no .xlsm;
  - nunca salvar pelo openpyxl: perderia a macro, as dinâmicas e o resto.
- Gravar **só** as colunas pedidas. Depois conferir célula a célula que as outras colunas e abas ficaram iguais.
- Pasta com **tabela dinâmica, gráfico ou segmentação** (ex.: MAPA MERCADO): **não salvar pelo openpyxl**. Gravar
  direto no XML da aba com `scripts cruzamento/avulsos/gravar_coluna_xml.py` e conferir que só a parte daquela aba mudou.
  - **Aba inteira nova** (dezenas de milhares de linhas): trocar o `<sheetData/>` da aba vazia (modelo em
    `avulsos/farmacias/grava_consolidado.py`, com cabeçalho congelado e filtro).
  - **Criar aba que não existe** (modelo em `avulsos/mapa_final/grava_abas.py`):
    - pôr no **fim** de `<sheets>`, porque `definedNames` usam `localSheetId` (a posição da aba);
    - nova parte `sheetN.xml`, a relação em `workbook.xml.rels` e o `Override` em `[Content_Types].xml`;
    - somar 1 nos dois contadores do `docProps/app.xml`.
  - O nome da aba pode ter aspas: no `workbook.xml` vem como `&quot;`.
- Ler com openpyxl `read_only` e gravar no mesmo processo: fechar o workbook (`wb.close()`) antes de trocar o arquivo.
  Senão o Windows nega o `os.replace`.
- Várias colunas (texto, número, data) de uma vez: `gravar_celulas` em `avulsos/gravar_coluna_xml.py`. Estilo de
  número novo entra no fim de `cellXfs`; aí `styles.xml` também muda, e é preciso avisar.
- **Criar tabela dinâmica:** pelo próprio Excel (COM, `avulsos/resumos/td_resumos.ps1`), numa cópia, depois de gravar
  os dados pelo XML. Depois conferir todas as outras abas célula a célula e recalcular cada célula das tabelas a partir
  dos dados.
  - Contar clientes por um campo sempre preenchido que **não** seja o campo da coluna (status). Senão o Excel tira o
    campo da coluna.
  - A fonte não pode ter cabeçalho vazio (ex.: coluna D da CONSOLIDADO): começar a faixa depois dela.
  - O Python daqui não tem `pywin32`: usar PowerShell.
  - **Formato de número pelo COM:** o Excel daqui lê `NumberFormat` em português, e `'#,##0'` aparece como `1416,0`.
    Montar com `$xl.International(4)` (milhar) e `International(3)` (decimal) e gravar em `NumberFormatLocal`.
  - Para ver como ficou (não há leitor de PDF aqui): `Range.CopyPicture` → colar num gráfico → `Chart.Export` PNG.
  - Atualizar dinâmica pelo COM reajusta as larguras: anotar antes e devolver só as **larguras**. Gravar `RowHeight`
    fixa a altura de linhas automáticas. Para devolver larguras e alturas exatamente como estavam, usar o XML
    (`avulsos/compras/devolve_layout.py REFERENCIA ENTRADA SAIDA`).
  - **Coluna nova em tabela com formatação até o fim da planilha:** `ListColumns.Add` falha. Escrever os cabeçalhos
    ao lado e usar `ListObject.Resize`.
  - **Matriz grande:** se `Range.Value2 = object[,]` der erro de conversão, usar `Range.Value`.
  - **.ps1 com acento** ("Nº", "CONSTRUÇÃO", "Área de Trabalho") tem de ser **UTF-8 com BOM**: sem ele, o PowerShell 5.1
  lê errado. O `ConvertFrom-Json` do 5.1 não lê JSON grande: passar dezenas de milhares de linhas por TSV.
- `Hyperlinks.Add` troca a fonte da célula pelo estilo "Hyperlink": refazer fonte, cor e sublinhado depois.
- **Macro sem o Excel:** a automação não pode gravar VBA ("Confiar no acesso ao modelo de objeto do projeto do VBA"
  desligada; não mudar). Montar o `vbaProject.bin` com `avulsos/vba_projeto.py` (MS-OVBA + MS-CFB) e pôr no .xlsm.
- **Testar macro** com `Application.Run` num Excel oculto próprio, dentro de um processo com tempo limite:
  - erro de compilação abre janela modal e trava;
  - encerrar só o PID desse Excel, achado pelo `Hwnd`; o usuário pode estar com outro Excel aberto.
- **Ler CSV grande em VBA:** binário + `MultiByteToWideChar` (UTF-8), cerca de 1 s para 84 MB. O
  `ADODB.Stream.ReadText` leva minutos.
- **No `BeforeSave` o Excel ignora, sem erro, exclusão de aba e `Cells.Clear`.** Só aceita gravar célula. Na pasta do
  OneDrive o salvamento automático também dispara o `BeforeSave`, e mexer no conteúdo ali estraga o que o usuário está
  vendo. Limpar no `Workbook_Open` e no `Workbook_BeforeClose`, devolvendo `ThisWorkbook.Saved` como estava.
- **PowerShell não diferencia maiúsculas:** `$J`/`$j`, `$V`/`$v`, `$T`/`$t` colidem. Usar nomes longos.
  - **Tabela com filtro ligado:** gravar `DataBodyRange.Formula` numa coluna nova pula as linhas ocultas. Guardar o
    filtro, `AutoFilter.ShowAllData()`, gravar e devolver o filtro no fim.
  - O Excel renumera estilos ao salvar: comparar formatação pelo conteúdo do estilo, não pelo índice
    (`compras/confere_renomeia.py`).
  - Refazer um resumo: `td_resumos.ps1 -Limpar` (apaga as tabelas e o conteúdo da aba antes).
- **Excluir linhas** de aba usada por tabela dinâmica: pelo Excel (`avulsos/resumos/ajusta_reuniao.ps1`), de baixo para
  cima. Depois conferir linha velha → linha nova (`confere_reuniao.py`). Para copiar formato, usar `Range.Copy(destino)`:
  `CutCopyMode` falha no PowerShell.
- Datas no formato `DD/MM/YYYY`. Copiar o estilo do cabeçalho vizinho.
- Se o nome da coluna que o usuário citou não bater com o pedido (ex.: pediu a data na "E", que se chama "Status"),
  perguntar antes de gravar.
- O usuário pode editar a planilha entre um pedido e outro (inserir coluna, apagar valores). Reler o arquivo atual
  antes de cada gravação; nunca regravar a partir de uma cópia antiga.
