# Marcas que a Autopel compra → empresa, CNPJ e porte

Para medir potencial de venda às empresas donas das marcas compradas ("traz o nosso e retira o deles").
Entrada: planilha de compras com a dinâmica das marcas (aba `xx`) e a aba `Geral`.

Rodar na ordem. Tudo que é dado fica em `dados/` (local, fora do git).

1. `marcas.py` — por marca: consumo médio mensal, produtos e fornecedores (variáveis `AUTOPEL_POTENCIAL` e
   `AUTOPEL_HIST_COMPRAS`) → `dados/marcas.json`.
2. `busca_rfb.py` — empresas da Receita cuja razão contém a chave de cada marca (`dados/mapa.py`), ~12 min.
3. `busca_rfb2.py` — razões descobertas depois e nome fantasia igual à marca (`dados/extras.py`).
4. `busca_rfb3.py` — razões de fornecedores e raízes avulsas que faltaram.
4b. `forn_raizes.py CADASTRO.xlsx` — cruza os fornecedores com o cadastro de fornecedores do Protheus (CNPJ certo); somar as raízes a `RAIZES` em `dados/extras.py` e rodar o passo 4 de novo.
5. `candidatos.py INI FIM [N]` e `q.py TEXTO | r:RAIZ` — revisar à mão.
6. `dados/escolhas.py` — marca | raízes | confiança | funcionários | observação (decisão manual; tem CNPJ).
7. `gera.py SAIDA.xlsx` — planilha final (variável `AUTOPEL_TOTVS` = pasta CSV dos relatórios TOTVS).

Armadilhas:
- a marca quase nunca é a razão social: o fornecedor nas compras é a melhor pista;
- fábricas = estabelecimentos ativos com CNAE 10–33 (estimativa);
- funcionários não existe em dado aberto: só fonte pública, com a fonte escrita na célula.
