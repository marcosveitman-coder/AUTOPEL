# 2026-12-11 — Apresentação executiva de farmácias (Gamma)

**Pedido:** apresentação executiva sobre o mapeamento de farmácias, montada a partir das abas FARMACIA VF, DECISORES
07.12.2026, das 15 abas de rede, da TOTAL ASSOCIADAS e da Alessandra Dayan VF com o filtro atual (sem tirar o filtro).
Pontos pedidos: nº de farmácias, ativas × a trabalhar, associações × redes próprias e contatos por marca. Deveria ser feita
pelo Gamma, em duas versões: estilo ppt-estilo-marcos e estilo deck-estilo-marcos.

**Como os números foram tirados** (leitura de uma cópia do MAPA, sem gravar nada nele):
- FARMACIA VF: linhas por TIPO (rede própria, associação/franquia, farmácia) × STATUS AUTOPEL (coluna N), mais as caixas/mês
  (coluna V, valor em cache). Os totais batem com a "FARMACIA VF RESUMO": 91.191 linhas e 667.594 caixas/mês.
- Alessandra Dayan VF: só as linhas visíveis, lidas pelas linhas `hidden` do XML. O filtro (STATUS = INATIVO/NÃO É CLIENTE e
  SEGMENTO = DROGARIA) não foi tocado. As dinâmicas que ficam embaixo da tabela foram descartadas (só valem as linhas com B =
  REDE PRÓPRIA ou ASSOCIAÇÃO / FRANQUIA).
- Abas de rede: contatos por NÍVEL. Para os nomes principais, a diretoria vem primeiro e depois o FOCO AUTOPEL = SIM.
- Soma de lojas na VF: dá 148,9 mil, porque as associadas são contadas na associação e na linha própria. Na apresentação
  entrou o universo de ~120,7 mil lojas da Receita.

**Resultado:** o Gamma recusou as duas gerações ("Insufficient credits remaining", plano free, 0 crédito, máximo de
10 cards). O roteiro completo (9 slides, com fontes no rodapé) ficou em Downloads como
"roteiro apresentacao farmacias (11.12).md" (tem nomes de contatos e fica fora do git).

**Pendente:** gerar as duas versões quando houver crédito no Gamma (são 9 cards, dentro do limite de 10), ou montar o
PPTX local.

## 2ª parte — PPTX montado aqui (decisão do usuário: "Montar PPTX aqui")
- Gerador: `avulsos/apresentacoes/farmacias_deck.js` (pptxgenjs 3.12, instalado no scratchpad com npm; Node do usuário).
  Uso: `node farmacias_deck.js ppt|deck SAIDA.pptx`. Tem os nomes dos contatos e fica fora do git (o `.gitignore` não
  aceita `.js`).
- Versão **ppt-estilo-marcos**: verde-farmácia, 12 slides. Versão **deck-estilo-marcos**: amarelo, 14 slides, com mais os
  slides "Tudo começou..." (quadrinho de 3 cenas) e "DRIVE" (explosão + nuvem de perguntas + "AQUI É AUTOPEL").
- Fontes: Verdana; letra de mão = Segoe Print (Caveat e Permanent Marker não estão instaladas aqui). Bonecos, balões,
  explosão, nuvem, placa EM CONSTRUÇÃO e estrada com bandeiras foram feitos com formas do PowerPoint. As cenas levam o
  selo "cena ilustrativa".
- Conferência visual: `render.ps1` (PowerPoint COM, `Slide.Export` em PNG). Aqui não há LibreOffice nem python-pptx.
  Foram corrigidos: número grande estourando a caixa (agora a fonte se ajusta à largura), títulos em 2 linhas por cima da
  tabela, forma de explosão com o nome errado (`EXPLOSION1` no pptxgenjs) e texto saindo da nuvem.
- Entregas em `COMERCIAL (NOVO)\`: "FARMACIAS - apresentacao executiva (ppt-estilo-marcos).pptx" e "(deck-estilo-marcos).pptx".

## 3ª parte — nova versão sem a aba FARMACIA VF
- Mesmo pedido, sem a FARMACIA VF na lista de abas. Os números agora saem só da Alessandra Dayan VF filtrada (24 redes:
  16 associações e 8 redes próprias; 16 inativas e 8 não clientes; 9.008 lojas; 138.531 caixas/mês; 44 contatos) e das abas
  de decisores (34 redes: 17 próprias, 16 associações e 1 mista; 143 decisores; 176 contatos nas 15 abas; 151 associadas
  da Drogaria Total, 144 com sócio). O MAPA não mudou desde a leitura anterior (mesmo md5).
- Com o filtro atual não há rede ATIVA na lista: o slide de status diz isso.
- O Gamma recusou de novo (plano free, 0 crédito). O roteiro ficou em Downloads como
  "roteiro apresentacao farmacias SEM VF (11.12).md".
- PPTX montado aqui (decisão do usuário): `avulsos/apresentacoes/farmacias_semvf.js` (cópia do gerador anterior com os
  slides 2–5 refeitos: o que foi mapeado, ativos x a trabalhar só da lista filtrada, redes próprias x associações e os
  gigantes a reconquistar; contatos com a coluna Tipo no lugar do status, que vinha da FARMACIA VF). Lojas das abas de
  rede = coluna da DECISORES. Entregas em `COMERCIAL (NOVO)\`: "FARMACIAS REDES E DECISORES - apresentacao executiva
  (ppt-estilo-marcos).pptx" (12 slides) e "(deck-estilo-marcos).pptx" (14 slides). Conferidas em imagem.

## 4ª parte — identidade visual da Autopel
- O usuário editou o deck amarelo (13 slides, capa nova com o logo) e pediu a identidade da Autopel com a paleta do site:
  azul ciano 0290B7, turquesa 0682A5, médio 077B9D, petróleo 0D647F, azul dos títulos 115E7D, cinza 7D7D7D e branco.
- `avulsos/apresentacoes/recolore_autopel.py ENTRADA SAIDA`: troca as cores no XML dos slides e gráficos, sem refazer o
  conteúdo do usuário. Amarelo → turquesa; marca-texto → ciano com texto branco; preto → petróleo; creme → branco; texto
  escuro → azul dos títulos; fontes → cinza; status ATIVO ciano, INATIVO petróleo, NÃO É CLIENTE cinza. Texto sobre forma
  ou célula azul vira branco (também caixa de texto por cima de forma azul, pela posição). Capa e "Obrigado" com o degradê
  do cabeçalho do site (ciano → médio → petróleo); faixas da estrada em branco.
- Entrega: "FARMACIAS REDES E DECISORES - apresentacao executiva (identidade Autopel).pptx" em `COMERCIAL (NOVO)\`; a
  versão do usuário ficou como estava. Conferida em imagem (13 slides).
