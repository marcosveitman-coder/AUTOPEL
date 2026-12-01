"""Junta as partes do TOTVS (evolucao_2026.py) e do CRM (evolucao_crm.py) numa tabela para a aba "evolução 2026" (01/12/2026).
Ordem das linhas: TOTAL, depois cada supervisor seguido da sua equipe; em cada pessoa, os indicadores na ordem do pedido.
Saída: TSV com a matriz inteira (título, notas, cabeçalho e dados) para o evolucao_grava.ps1.
Uso (na pasta dados): python ../evolucao_monta.py "<totvs.tsv>" "<crm.tsv>" "<saida.tsv>" "DD/MM/AAAA" """
import sys, json, collections as C

TOT, CRM, SAI, DIA = sys.argv[1:5]
EQ = json.load(open('equipe.json', encoding='utf8'))['pessoas']
linhas = C.defaultdict(dict)
for arq in (TOT, CRM):
    for l in open(arq, encoding='utf-8'):
        c = l.rstrip('\n').split('\t')
        linhas[c[0]][c[4]] = c
ORDEM = ['Clientes ativos – no segmento', 'Clientes perdendo – no segmento', 'Clientes a trabalhar – no segmento',
         'Clientes ativos – fora do segmento', 'Clientes perdendo – fora do segmento', 'Clientes a trabalhar – fora do segmento',
         'Leads – no segmento', 'Leads – fora do segmento', 'Vendas (R$ faturado)', 'Nº de pedidos emitidos', 'Ligações',
         'Comentários (observações)']
MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ']
pessoas = ['TT']
for s in [p for p in EQ if p['sup'] == 'TT']:
    pessoas.append(s['id'])
    pessoas += [p['id'] for p in EQ if p['sup'] == s['id']]
nome = {p['id']: p for p in EQ}
out = [['EVOLUÇÃO 2026 POR VENDEDOR – mês a mês'] + [''] * 15,
       [f'Posição de {DIA}. Clientes: carteira de hoje (vendedor + código de cliente, como o CRM), status pela compra mais recente até o fim '
        'de cada mês (ativo ≤ 290 dias, perdendo ≤ 365, a trabalhar depois disso ou sem compra); no/fora do segmento pela Aderência do CRM.'] + [''] * 15,
       ['Vendas: itens faturados (nota fiscal, valor > 0) pela data de faturamento; pedidos: nº de pedidos emitidos no mês; os dois dos clientes da '
        'carteira da pessoa (relatórios Pedidos emitidos do TOTVS). Dezembro vai até hoje.'] + [''] * 15,
       ['Leads, ligações e comentários: o CRM não guarda histórico por mês (a Visão do gestor só mostra o mês corrente e a exportação de leads '
        'não tem data): entram a partir de dezembro/2026, como foto do mês. Supervisor = soma da equipe; TOTAL = soma das duas equipes.'] + [''] * 15,
       ['EQUIPE', 'PESSOA', 'PERFIL', 'INDICADOR'] + MESES]
for pid in pessoas:
    if pid not in linhas: continue
    p = nome[pid]
    sup = nome[p['sup']]['nome'] if p['sup'] in nome and p['sup'] != 'TT' else ('' if pid == 'TT' else p['nome'])
    rot = 'TOTAL (duas equipes)' if pid == 'TT' else p['nome']
    for ind in ORDEM:
        c = linhas[pid].get(ind)
        if not c: continue
        vals = (c[5:] + [''] * 12)[:12]
        out.append([sup or rot, rot, p['perfil'], ind] + vals)
with open(SAI, 'w', encoding='utf-8-sig') as f:
    for x in out: f.write('\t'.join(x) + '\r\n')
print(len(out), 'linhas')
