# Aba TRACKING do MAPA MERCADO V2 — como atualizar

Painel com segmentação de dados (16 dinâmicas) no racional da aba "2024 vs 2025 (Visao Cliente)" do TRACKING AUTOPEL v3,
mais carteira de clientes por status, leads do CRM e atividade no CRM. Bases nas abas TRACKING VENDAS, TRACKING CLIENTES,
TRACKING LEADS e TRACKING CRM (tabelas do Excel), logo depois da aba TRACKING.

## Quando atualizar
- Toda vez que os relatórios do TOTVS forem atualizados (pasta `RELATORIOS TOTVS\CSV`) e, no fim de cada mês, também a foto do
  CRM (ligações e comentários só existem para o mês corrente na "Visão do gestor").

## Passo a passo
1. **CRM (fim do mês)**: exportar os leads ("Leads" → "Gerar Excel" → baixar em Exportações) e copiar da "Visão do gestor" as
   ligações e observações do mês por vendedor (código, nome, ligações, observações) para um TSV. Rodar na pasta
   `organograma/dados`:
   `python ../evolucao_crm.py "<leads.xlsx>" "<visao_gestor.tsv>" AAAA-MM "<saida.tsv>"` (com `AUTOPEL_ULTFAT_CSV`).
   O histórico de cada mês fica em `organograma/dados/evolucao_crm.json` (local).
2. **Vendas**: `python vendas_base.py "<pasta dos faturamento AAAA (...).xlsx>" "<CSV\FAT - SQL.csv>" "<vendas.pkl>"` (~15 min).
   Os arquivos "faturamento 2025/2026" saem do TOTVS (198 - FATURAMENTO EQUIPE); o FAT do mês completa os dias seguintes.
3. **Bases**: na pasta `organograma/dados`:
   `python ../../tracking/tabelas.py "<vendas.pkl>" "<pasta CSV>" "<carteira CRM.xlsx>" "<leads CRM.xlsx>" "<pasta saída>" AAAA-MM-DD`
   (a carteira do CRM dá a Aderência no/fora do segmento: exportar de novo quando possível).
4. **Gravar**: com o MAPA **fechado**, copiar o MAPA para o rascunho e rodar
   `powershell -File tracking_grava.ps1 -Arquivo "<cópia.xlsm>" -Pasta "<pasta saída>" -Ate "DD/MM/AAAA"` (~10 min; refaz as
   5 abas TRACKING*, sem tocar nas outras).
5. **Conferir** antes de trocar o original: o MAPA não mudou desde a cópia; nenhuma outra aba mudou; totais da dinâmica 1 =
   base; teste da macro do duplo clique (`organograma/org_detalhe_teste.ps1` + `org_detalhe_esperado.py`). Depois trocar.

## Regras
- Período comparável: de 1º/jan até a última data com faturamento, a mesma nos dois anos.
- Vendedor (carteira) = vendedor do cadastro de hoje (nome do organograma quando a pessoa está nele); Vendedor da nota =
  NOME_VENDEDOR da nota (quase sempre um diretor). O TOTVS não guarda a carteira de cada mês.
- Status do cliente: como o CRM (ativo até 290 dias, perdendo até 365, a trabalhar). Movimento 2025→2026: mantido, novo (sem
  compra antes de 2025), recuperado (comprou antes de 2025), perdido.
- Lead ligado ao TOTVS pelo CNPJ (ou a raiz) e, sem CNPJ, pelo nome igual (razão ou fantasia, sem LTDA/ME/EPP), na mesma UF,
  com 2+ palavras ou 8+ letras e um único código de cliente.
- Código de cliente e CNPJ gravados como texto (senão o Excel tira o zero à esquerda).
