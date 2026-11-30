"""Revisão do STATUS da REDE DE LOJAS FINAL (30/11/2026) — passo 4: planilha de conferência para o usuário aprovar.
Abas: MUDANÇAS (status ou data diferentes do MAPA), TODAS AS REDES, VÍNCULOS (todos os vínculos aceitos, com o cliente).
Entrada: os TSVs do lojas_compara.py (<prefixo>_redes.tsv e <prefixo>_vinculos.tsv). Saída: xlsx (fora do git: tem clientes).
Uso: python lojas_conferencia.py "<prefixo>" "<saida.xlsx>" """
import sys, ast
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

PRE, SAI = sys.argv[1:3]
redes = [l.rstrip('\n').split('\t') for l in open(PRE + '_redes.tsv', encoding='utf-8')]
vinc = [l.rstrip('\n').split('\t') for l in open(PRE + '_vinculos.tsv', encoding='utf-8')]
NOME = {'CNPJ': 'CNPJ (raiz)', 'RAZAO': 'razão social igual', 'ATUAL': 'vínculo já conferido na aba', 'FANT': 'nome fantasia / razão',
        'GRUPO': 'grupo do cliente', 'PROD': 'produto personalizado', 'HIST': 'produto personalizado (bases antigas)'}
wb = openpyxl.Workbook()
H = ['Linha', 'Rede', 'STATUS no MAPA', 'Última compra no MAPA', 'STATUS revisado', 'Última compra revisada', 'Como foi achado',
     'Cliente da última compra', 'Nome fantasia do cliente', 'Detalhe', 'Vínculos (quantidade por tipo)', 'O que muda']
cab = Font(bold=True, color='FFFFFF')
fundo = PatternFill('solid', fgColor='1F4E78')


def aba(ws, linhas):
    ws.append(H)
    for c in ws[1]: c.font, c.fill, c.alignment = cab, fundo, Alignment(wrap_text=True, vertical='top')
    for x in linhas:
        tipos = ', '.join(f'{NOME.get(k, k)}: {v}' for k, v in ast.literal_eval(x[10]).items())
        muda = []
        if x[2] != x[4]: muda.append(f'status {x[2]} → {x[4]}')
        if x[3] != x[5]: muda.append(f'data {x[3] or "(vazia)"} → {x[5] or "(vazia)"}')
        ws.append([int(x[0]), x[1], x[2], x[3], x[4], x[5], NOME.get(x[6], x[6]), x[7], x[8], x[9], tipos, '; '.join(muda)])
    for col, w in zip('ABCDEFGHIJKL', [7, 30, 16, 14, 16, 14, 24, 40, 32, 45, 50, 40]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = ws.dimensions


ws = wb.active
ws.title = 'MUDANÇAS'
aba(ws, [x for x in redes if x[2] != x[4] or x[3] != x[5]])
aba(wb.create_sheet('TODAS AS REDES'), redes)
wv = wb.create_sheet('VÍNCULOS')
wv.append(['Linha', 'Rede', 'Tipo', 'Código', 'Loja', 'Cliente (razão)', 'Nome fantasia', 'CNPJ', 'Segmento', 'Grupo do cliente', 'Detalhe',
           'Última compra do cliente'])
for c in wv[1]: c.font, c.fill = cab, fundo
for x in vinc: wv.append([int(x[0]), x[1], NOME.get(x[2], x[2])] + x[3:])
for col, w in zip('ABCDEFGHIJKL', [7, 28, 26, 9, 6, 40, 32, 16, 18, 28, 45, 14]):
    wv.column_dimensions[col].width = w
wv.freeze_panes = 'C2'
wv.auto_filter.ref = wv.dimensions
wb.save(SAI)
print('mudanças', sum(1 for x in redes if x[2] != x[4] or x[3] != x[5]), 'vínculos', len(vinc))
