# Sessão 08/12/2026 — compra de 3 meses com os pedidos dos portais de clientes

Registro sem nomes de clientes, compradores ou portais (repositório público).

## Pedidos
1. Explicar o racional e as fórmulas da compra do mês vigente, próximo mês e mês subsequente, e dizer em que colunas estão
   (AT/AV/AX quantidade, AU/AW/AY R$; trimestre em CJ/CK).
2. No arquivo **"Relatorio Revenda atualizado (PEDIDOS PORTAIS).xlsx"** (criado pelo usuário, com a coluna DH "Ped_Portais"),
   considerar os pedidos dos portais nas colunas AT a AY, mantendo os 2 meses de estoque. **Nada no arquivo original.**
3. Confirmar o entendimento do usuário: "a correção deveria acontecer só no mês vigente".

## Resposta ao item 3
Só em parte:
- item **abaixo** do PontoPedido: só o mês vigente muda (sobe o tamanho do pedido do portal);
- item **com sobra**: o pedido do portal consome a sobra, e o próximo mês (às vezes o subsequente) também sobe;
- as fórmulas AV e AX precisam mudar de qualquer jeito: elas usam a compra do mês vigente. Mudando só a AT, o próximo mês
  entenderia que a quantidade do portal ficou em estoque e compraria a menos.

## Entrega
Só no arquivo (PEDIDOS PORTAIS), aba Geral:
- AT = `SE(PontoPedido=0; MÁXIMO(0; Portal−Saldo); MÁXIMO(0; PontoPedido−(Saldo−Portal)))`
- AV = `SE(PontoPedido=0; 0; MÁXIMO(0; PontoPedido−(Saldo−Portal+AT−MedContr)))`
- AX = `SE(PontoPedido=0; 0; MÁXIMO(0; PontoPedido−(Saldo−Portal+AT+AV−2×MedContr)))`

AU, AW, AY, CJ, CK, CL, as dinâmicas, a PLANO de AÇAO e a tabela de acompanhamento acompanham.

## Conferência
- Só as fórmulas de AT, AV e AX mudaram; o recálculo bate nas 4.279 linhas.
- 46 abas e 67 dinâmicas; larguras e alturas iguais; nenhum valor digitado mudou; abre no Excel.
- SKUs que mudaram: 442 no mês vigente, 491 no próximo, 238 no subsequente. Em R$: cerca de +41%, +27% e +7%.
- O arquivo original ficou com a mesma data e o mesmo tamanho.
- Arquivo final menor (31 → 25,5 MB) só pela compressão.

## O que a origem mostra (aba PEDIDOS PORTAIS)
- Um código por linha (o PROCV pega o total); 53 códigos da Geral não aparecem nela (ficam com 0).
- PontoPedido, MedContr, Reserva, Disponível e VendProt iguais aos da Geral: mesma foto.
- O "Comprar" dessa exportação **não** desconta os portais.
- Em 333 SKUs o total Ped_Portais é maior que a soma das 11 colunas por portal (nunca menor): há quantidade de uma origem
  que não aparece detalhada.

## Decisão do usuário
- **VendProt (coluna P) e Ped_Portais (coluna DH) são informações distintas que se complementam.** Não há contagem em dobro:
  a conta fica como foi gravada. (A dúvida surgiu porque em 28 SKUs os dois números são iguais.)

## 2ª parte: o filtro escondia os produtos dos portais (aprovado pelo usuário)
- A dinâmica da PLANO de AÇAO é filtrada pela coluna auxiliar "AUX plano de açao (comprar)", que olhava o "Comprar." do
  TOTVS. 193 produtos com compra no mês vigente só por causa dos portais ficavam escondidos.
- `pedidos_portais_filtro.ps1`: essa coluna (BJ) e a "AUX COMPRAR" (BF, contagem de SKUs do acompanhamento) passam a olhar
  a compra do mês vigente (AT). A ruptura continua igual. Atualização em duas voltas (a lista de marcas da aba consultas
  alimenta uma coluna da própria tabela).
- **Anotações digitadas ao lado da dinâmica** (coluna T, 7) não andam com a atualização: o script as leva para a linha do
  mesmo produto ou subtotal.
- Resultado: PLANO de AÇAO de 381 para 574 produtos; o mês vigente dela passa a ser igual ao total da Geral. No
  acompanhamento, Marcas 187 → 262 e SKUs 340 → 538; R$ e rupturas iguais.
- Conferência: só as fórmulas de BF e BJ mudaram; fora de dinâmica e fórmula, só as anotações mudaram de linha; 46 abas,
  67 dinâmicas, larguras e alturas iguais; abre no Excel.

## 3ª parte: revisão geral ("finalizou 100%? revise tudo")
Refeito do zero, sobre cópia do arquivo atual:
- uma única fórmula por coluna nas 4.279 linhas; recálculo independente (TOTVS + aba PEDIDOS PORTAIS) sem diferenças;
- todas as dinâmicas que mostram a compra de 3 meses batem célula a célula com a Geral;
- PLANO de AÇAO: 574 produtos, nenhum faltando, sobrando ou repetido; anotações ao lado do produto certo;
- acompanhamento por comprador igual ao recálculo; nenhuma célula de erro nova; arquivo original sem alteração.

Único problema achado: textos explicativos ainda descreviam a conta sem os portais. Corrigidos só no arquivo novo
(`pedidos_portais_textos.ps1`):
- LEIA-ME COMPRAS: linha nova "Pedidos dos portais (DH)" na calculadora (sem ela, um item mostrava "SOBRA: não comprar" e,
  logo abaixo, compra); fórmulas do trimestre com os portais; exemplos sem sinal fixo no texto;
- PROGRAMACAO TRIMESTRE: o "como ler" passa a citar os portais.
- Conferência: só essas duas abas mudaram; 46 abas, 67 dinâmicas, larguras e alturas iguais; abre no Excel.

## Avisos dados ao usuário
- Os dias anteriores do acompanhamento (digitados) são sem os portais: não comparar direto com hoje.
- A tabela de acompanhamento tem lista fixa de compradores e um deles, com 1 item, fica de fora (já era assim antes).
- Continuam olhando só o "Comprar" do TOTVS (não são listas de compra): as dinâmicas pequenas da Planilha2, a aba de
  ponto de pedido/inativação e as colunas AH, AI, AK, CF e CH.
- As colunas da metodologia CLAUDE (CM em diante) não consideram os portais.
- Anotações ao lado da PLANO de AÇAO não andam num "Atualizar Tudo" manual.

## Lições
- No Excel em português daqui a função é `MÁXIMO`; nas explicações anteriores foi escrito `MÁX`.
- `cd` numa chamada de Bash muda a pasta de trabalho da sessão: usar caminhos completos.
