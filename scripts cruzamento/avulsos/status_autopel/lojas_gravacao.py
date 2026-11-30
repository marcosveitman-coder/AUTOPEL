"""Revisão do STATUS da REDE DE LOJAS FINAL (30/11/2026) — passo 5: TSV para o grava_celulas.ps1 (aprovado pelo usuário).
Grava só as linhas em que o status ou a data mudaram: W (STATUS AUTOPEL), Y (ÚLTIMA COMPRA AUTOPEL) e, quando a rede não tinha
vínculo antes, AA (COMO FOI ACHADO). As colunas são achadas pelo cabeçalho (linha 6) e cada linha é conferida pelo nome (B).
Uso: python lojas_gravacao.py "<prefixo dos TSVs>" "<MAPA atual>" "<saida.tsv>" """
import sys
import openpyxl
from openpyxl.utils import get_column_letter as L

PRE, MAPA, SAI = sys.argv[1:4]
ABA = 'REDE DE LOJAS FINAL'
redes = [l.rstrip('\n').split('\t') for l in open(PRE + '_redes.tsv', encoding='utf-8')]
vinc = [l.rstrip('\n').split('\t') for l in open(PRE + '_vinculos.tsv', encoding='utf-8')]
TIPO = {'FANT': 'nome fantasia', 'GRUPO': 'grupo do cliente', 'PROD': 'produto personalizado', 'HIST': 'produto personalizado',
        'CNPJ': 'CNPJ (raiz)', 'RAZAO': 'razão social', 'ATUAL': 'vínculo anterior'}
wb = openpyxl.load_workbook(MAPA, read_only=True)
R = list(wb[ABA].iter_rows(min_row=1, max_row=400, max_col=27, values_only=True))
wb.close()
h = [str(x or '').strip() for x in R[5]]
cW, cY, cAA = (L(h.index(k) + 1) for k in ['STATUS AUTOPEL', 'ÚLTIMA COMPRA AUTOPEL', 'COMO FOI ACHADO'])
out = []
for x in redes:
    i, nome, st0, d0, st, d = int(x[0]), x[1], x[2], x[3], x[4], x[5]
    if st0 == st and d0 == d: continue
    assert R[i - 1][1] == nome, (i, R[i - 1][1], nome)
    if st != st0: out.append((ABA, cW, i, 's', st))
    if d != d0: out.append((ABA, cY, i, 'd', d))
    if not st0 or st0 == 'NÃO É CLIENTE':
        v = next((v for v in vinc if v[0] == x[0]), None)
        txt = f'{TIPO.get(v[2], v[2])}: {v[5]}' + ('' if v[11] else ' (cadastro sem nota)') + ' – conferido à mão (30/11)'
        out.append((ABA, cAA, i, 's', txt))
with open(SAI, 'w', encoding='utf-8-sig', newline='') as f:
    for y in out: f.write('\t'.join(map(str, y)) + '\r\n')
print(len(out), 'células', 'colunas', cW, cY, cAA)
