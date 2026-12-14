# 2026-12-14 — "base FINAL": a lista de redes inativas aberta por cadastro do TOTVS (código + loja)

**Pedido:** reescrever a aba "danilo centurion (inativos)" (95 redes) na aba "base FINAL" da mesma planilha, com os dados
internos do TOTVS e **uma linha por loja do cadastro** (10 cadastros = 10 linhas). Manter o cabeçalho da base FINAL:
COD_CLIENT, LOJA, CNPJ, Grp.Vendas, GRUP VENDA, Nome, N Fantasia, COD. SEG, DESC. SEG, COD VEND., VENDEDOR, DT_FAT,
SITUAÇÃO, SIT DETALHADO (é o layout do relatório ULTIMO FATURAMENTO CLIENTE).

**Recapitulação pedida antes:** das 95 redes, 70 foram ligadas pelo CNPJ (raiz) e 25 por outros caminhos (nome do
cliente 15, nome fantasia 3+1, grupo do ERP 2, grupo do cliente 1, produto personalizado 2), como está na coluna AA.

**Scripts** (`avulsos/status_autopel/`):
1. `base_final_lojas.py LISTA.xlsx SAIDA.tsv DD/MM/AAAA [BASES.tsv]`: lojas de cada rede = raiz do CNPJ das colunas CNPJ e
   CNPJ DE REFERÊNCIA + razão citada na AA (e a raiz dela). Dados do Ultimo faturamento; o que faltar vem do Clientes - SQL
   (descrições pelos códigos). DT_FAT = última nota com valor > 0 da loja (Ultimo faturamento, FAT da semana, Pedidos
   emitidos faturados e bases de faturamento).
2. `ultima_nota_loja.py LOJAS.tsv SAIDA.tsv PASTA`: última nota por COD_CLI + COD_LOJA nas bases de faturamento (~8 min).
3. `grava_base_final.ps1 -Arq PLANILHA -Tsv base_final.tsv`: grava pelo Excel (COM), códigos como texto, DT_FAT como data,
   filtro em A1:O.

**Decisões do usuário:**
- SITUAÇÃO = ATIVO (nota há menos de 360 dias) ou INATIVO; SIT DETALHADO = "INATIVO (N dias sem comprar)" ou
  "CADASTRO SEM NOTA".
- Cadastro ligado a duas redes entra uma vez só (na primeira rede da lista).
- Coluna O "REDE (LISTA)" com o nome da rede da aba danilo centurion (A–N intactas).

**Resultado:** 389 linhas (389 código+loja únicos) para 89 redes; as outras 6 redes da lista só têm cadastros que já
entraram por outra rede (mesmo grupo: AMMO em Artex/MMartan; um grupo de moda em Capodarte/Pormenos/Tottal/Gang/Top Brands).
Todas INATIVO: 189 com nota antiga e 200 cadastros sem nota. Conferência célula a célula: 0 diferença; a aba da lista ficou
igual. Backup em scratchpad antes da gravação.

**Divergências com a coluna Y (ÚLTIMA COMPRA) da lista:** duas redes têm na Y uma data que nem o TOTVS nem as bases trazem
para as lojas delas (uma com 2021 na Y e 2020 nas notas; outra com 2018 na Y e nenhuma nota). Na base FINAL vale o que as
notas mostram.

**Lições:**
- **Código de cliente reaproveitado**: o mesmo código tinha lojas de uma rede de calçados e de um restaurante. Abrir "todas as
  lojas do código" puxava a outra empresa: a loja só entra pela raiz do CNPJ ou pela razão citada.
- **A pasta Legacy (RELATORIOS TOTVS) fica só na nuvem**: ler os xlsx fez o OneDrive baixar ~700 MB e a leitura parou.
  Usar as cópias locais `fat AAAA.N.xlsx` da pasta Bases Claude (as de 2026 da Legacy são parciais).
- `CutCopyMode = 0` falha no PowerShell (já estava no CLAUDE.md): não copiar coluna inteira pelo COM.

---

## 2ª parte — "100% de certeza" na SITUAÇÃO (M) e na DT_FAT (L)

**Pedido:** ter certeza da coluna M (situação) e da L (data do último faturamento), cruzando com todos os arquivos anexos
(CSV, Pedidos emitidos, produtos) e procurando o nome da rede na descrição do produto (ex.: "MILKYMOO" depois da medida).

**Scripts novos** (`avulsos/status_autopel/`):
- `termos_redes_inativos.py`: termos de busca de cada rede da lista (por linha), `norm`, `acha` e `depois_medida`.
- `certeza_base_final.py PLANILHA.xlsx BASES_LOJA.tsv PASTA_SAIDA DD/MM/AAAA`: para cada loja da base FINAL, a nota mais nova
  da loja, do CNPJ e da raiz em todas as fontes (Ultimo faturamento, FAT do mês, Pedidos emitidos faturados, bases); pedido
  em aberto à parte. Gera `certeza_lojas.tsv`, `certeza_produtos.tsv` (nome da rede no cadastro de produtos, no FAT, nos
  pedidos e na cache de descrição das bases) e `certeza_cadastros.tsv` (cadastros com o nome da rede que ficaram fora).
- `produto_rede_bases.py`: varredura completa das bases (`fat *.xlsx`) atrás do nome da rede na DES_PROD, com **todos** os
  compradores (a cache só guarda o último).
- `dados/base_final_extras.json` (local, fora do git, tem raízes): vínculos conferidos à mão por linha da lista; o
  `base_final_lojas.py` lê e acrescenta as lojas dessas raízes.

**Resultado:**
- Entraram 62 cadastros (389 → 451): franqueados e empresas do grupo com o nome da rede no cadastro (17 redes) e 2 compradores de
  produto personalizado (bobina com o nome da rede depois da medida). Saiu 1 que tinha entrado por engano: nome fantasia de
  rede de calçados num código cujo CNPJ (Receita) é de uma distribuidora de alimentos — **código reaproveitado**.
- **451 linhas** (90 redes), todas **INATIVO**: 223 com nota (a mais recente com 374 dias) e 228 cadastros sem nota.
- Conferência: 431 lojas batem direto; as outras 20 são endereços de entrega ou lojas que dividem o CNPJ com outra linha da
  base que já tem a nota mais nova (conferido: está na base com a mesma data). Gravação conferida célula a célula (0 diferença);
  a aba da lista ficou igual.
- Produto e cadastro com nome de rede fora da base: todos homônimos (bairros, drogarias, postos, shopping, hospital,
  supermercado, empresa de mesmo nome em outra UF — conferidos na Receita os que tinham nota nos últimos 360 dias) ou
  transportadora/distribuidor.
- Planilha de conferência para o usuário: `Downloads\conferencia base FINAL (14.12.2026).xlsx` (fora do git).

**Lições:**
- Nome fantasia do cadastro pode ser de uma empresa antiga do código: conferir a razão/CNPJ na Receita antes de ligar.
- Bairro com o nome da rede (Pompéia, Itapuã, Novo Mundo, Esplanada) gera muito homônimo recente (drogarias, Sesc,
  hospital): nunca aceitar por nome sem a razão ou o produto personalizado.
- `nohup ... &` dentro de um comando em segundo plano morreu junto com o shell: rodar o script direto com `run_in_background`.
