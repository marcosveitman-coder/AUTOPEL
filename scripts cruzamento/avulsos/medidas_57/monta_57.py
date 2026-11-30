"""Faturamento das bobinas 57x16..57x24 (30/11/2026) — passo 2: monta a planilha.
Junta os pkl do extrai_57.py, pega o nome fantasia no cadastro do TOTVS (Clientes - SQL.csv, por código + loja;
sem fantasia no cadastro, ou fantasia que é um endereço → razão social da nota; ponto final e espaços repetidos
saem do nome) e grava uma aba RESUMO, uma aba por medida (fantasia × 2025 × 2026,
soma da VLR_TOTAL) e uma aba DETALHE com as linhas usadas.
Uso: python monta_57.py "<Clientes - SQL.csv>" <saida.xlsx> [--vendedor <COD_VENDEDOR>] <x57_1.pkl> [<x57_2.pkl> ...]
--vendedor: só as notas com esse COD_VENDEDOR (vendedor da nota)."""
import sys, re, csv, pickle, datetime as dt, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

CLI, SAI, PKLS = sys.argv[1], sys.argv[2], sys.argv[3:]
VEND = None
if PKLS and PKLS[0] == '--vendedor':
    VEND, PKLS = PKLS[1], PKLS[2:]
MEDS = ['57X16', '57X18', '57X20', '57X22', '57X24']
ANOS = [2025, 2026]
csv.field_size_limit(10 ** 8)

f = open(CLI, encoding='utf-8-sig', errors='replace'); next(f)
r = csv.reader(f, delimiter=';'); h = [x.strip() for x in next(r)]
iC, iL, iN, iF = h.index('Codigo'), h.index('Loja'), h.index('Nome'), h.index('N Fantasia')
fant = {}
for x in r:
    if len(x) < len(h) - 1: continue
    fant[(x[iC].strip(), x[iL].strip())] = (x[iF].strip(), x[iN].strip())


def data(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v).strip()[:10]
    return dt.date(int(s[6:10]), int(s[3:5]), int(s[:2]))


linhas = []
for p in PKLS:
    linhas += pickle.load(open(p, 'rb'))['linhas']
tab = {m: collections.defaultdict(lambda: {a: 0.0 for a in ANOS}) for m in MEDS}
det, sem_cad, vnomes, n_end = [], 0, collections.Counter(), 0
# tipo de logradouro como palavra solta seguido, mais adiante, de um número ("AV DR X 3333", "GETNET - RUA Y 383")
TIPO = re.compile(r'(\s+(LTDA|S\.?\s?A|S/A|EIRELI|ME|EPP)\.?)+$')
ENDERECO = re.compile(r'(^|[\s\-])(AV|AVENIDA|RUA|ESTRADA|EST|RODOVIA|ROD|VIA|ALAMEDA|TRAVESSA|PRACA)\.?\s+\S.*\d')
for x in linhas:
    d = data(x['emissao'])
    if d.year not in ANOS: continue
    if VEND and x.get('vend') != VEND: continue
    fa, rz = fant.get((x['cli'], x['loja']), ('', ''))
    if not fa and not rz: sem_cad += 1
    if ENDERECO.search(fa.upper()):  # fantasia com endereço (decisão do usuário, 30/11) → razão social
        fa = ''
        n_end += 1
    nome = re.sub(r'\s+', ' ', (fa or x['cliente'] or rz).upper()).strip().rstrip('.').strip()
    nome = TIPO.sub('', nome).strip(' .-') or nome  # sem LTDA/S.A/EIRELI/ME/EPP no fim: fantasia e razão da mesma empresa juntam
    v = float(x['vlr'] or 0)
    vnomes[x.get('vendnome', '')] += 1
    tab[x['med']][nome][d.year] += v
    det.append([x['med'], d, d.year, nome, x['cliente'], x['cli'], x['loja'], x['cnpj'], x['prod'], v])

vnome = vnomes.most_common(1)[0][0] if vnomes else ''
wb = Workbook()
B = Font(bold=True); BW = Font(bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor='1F4E78')
TOT = PatternFill('solid', fgColor='D9E1F2'); MOEDA = '"R$" #,##0.00'; fina = Side(style='thin', color='BFBFBF')


def cab(ws, linha, cols):
    for i, c in enumerate(cols, 1):
        cel = ws.cell(linha, i, c); cel.font = BW; cel.fill = FILL; cel.alignment = Alignment(horizontal='center')


res = wb.active; res.title = 'RESUMO'
res['A1'] = 'Faturamento (VLR_TOTAL) dos produtos com 57x16 / 57x18 / 57x20 / 57x22 / 57x24 na DES_PROD'; res['A1'].font = Font(bold=True, size=12)
res['A3'] = ('Só COD_VENDEDOR ' + VEND + ' (' + vnome + ')') if VEND else ''
res['A2'] = 'Bases: faturamento 2025 (jan_jun), 2025 (jul_dez), 2026 (jan_jul), 2026 (ago_ontem, até 18/11/2026). Devoluções/valores negativos somados como vêm.'
cab(res, 4, ['MEDIDA', 'FATURAMENTO 2025', 'FATURAMENTO 2026', 'TOTAL', 'CLIENTES (FANTASIA)'])
lin = 5
for m in MEDS:
    t = tab[m]
    res.cell(lin, 1, m.replace('X', 'x'))
    res.cell(lin, 2, f"='{m.replace('X','x')}'!B{len(t)+2}"); res.cell(lin, 3, f"='{m.replace('X','x')}'!C{len(t)+2}")
    res.cell(lin, 4, f'=B{lin}+C{lin}'); res.cell(lin, 5, len(t)); lin += 1
res.cell(lin, 1, 'TOTAL 5 MEDIDAS').font = B
for c in 'BCD':
    res[f'{c}{lin}'] = f'=SUM({c}5:{c}{lin-1})'
for c in range(1, 6): res.cell(lin, c).fill = TOT; res.cell(lin, c).font = B
for rr in res.iter_rows(min_row=5, max_row=lin, min_col=2, max_col=4):
    for c in rr: c.number_format = MOEDA
for c, w in zip('ABCDE', [20, 20, 20, 20, 20]): res.column_dimensions[c].width = w

# CLIENTES: uma linha por nome fantasia, soma das 5 medidas + abertura por medida
wc = wb.create_sheet('CLIENTES')
cols = ['NOME FANTASIA', 'FATURAMENTO 2025', 'FATURAMENTO 2026', 'TOTAL 2025+2026']
for m in MEDS:
    cols += [f"{m.replace('X','x')} 2025", f"{m.replace('X','x')} 2026"]
cab(wc, 1, cols)
todos = sorted({n for m in MEDS for n in tab[m]},
               key=lambda n: -sum(tab[m][n][a] for m in MEDS if n in tab[m] for a in ANOS))
for i, nome in enumerate(todos, 2):
    wc.cell(i, 1, nome)
    s = {a: sum(tab[m][nome][a] for m in MEDS if nome in tab[m]) for a in ANOS}
    wc.cell(i, 2, round(s[2025], 2)); wc.cell(i, 3, round(s[2026], 2)); wc.cell(i, 4, f'=B{i}+C{i}')
    for k, m in enumerate(MEDS):
        v = tab[m][nome] if nome in tab[m] else {2025: 0, 2026: 0}
        wc.cell(i, 5 + 2 * k, round(v[2025], 2) or None); wc.cell(i, 6 + 2 * k, round(v[2026], 2) or None)
n = len(todos) + 2
wc.cell(n, 1, 'TOTAL').font = B
for c in range(2, len(cols) + 1):
    L = get_column_letter(c)
    wc.cell(n, c, f'=SUM({L}2:{L}{n-1})')
for c in range(1, len(cols) + 1): wc.cell(n, c).fill = TOT; wc.cell(n, c).font = B
for rr in wc.iter_rows(min_row=2, max_row=n, min_col=2, max_col=len(cols)):
    for c in rr: c.number_format = MOEDA
wc.column_dimensions['A'].width = 45
for c in range(2, len(cols) + 1): wc.column_dimensions[get_column_letter(c)].width = 17
wc.freeze_panes = 'B2'; wc.auto_filter.ref = f'A1:{get_column_letter(len(cols))}{n-1}'
print('CLIENTES', len(todos))

for m in MEDS:
    ws = wb.create_sheet(m.replace('X', 'x'))
    cab(ws, 1, ['NOME FANTASIA', 'FATURAMENTO 2025', 'FATURAMENTO 2026'])
    itens = sorted(tab[m].items(), key=lambda kv: -(kv[1][2025] + kv[1][2026]))
    for i, (nome, v) in enumerate(itens, 2):
        ws.cell(i, 1, nome); ws.cell(i, 2, round(v[2025], 2)); ws.cell(i, 3, round(v[2026], 2))
    n = len(itens) + 2
    ws.cell(n, 1, 'TOTAL').font = B
    ws.cell(n, 2, f'=SUM(B2:B{n-1})'); ws.cell(n, 3, f'=SUM(C2:C{n-1})')
    for c in range(1, 4): ws.cell(n, c).fill = TOT; ws.cell(n, c).font = B
    for rr in ws.iter_rows(min_row=2, max_row=n, min_col=2, max_col=3):
        for c in rr: c.number_format = MOEDA
    ws.column_dimensions['A'].width = 45; ws.column_dimensions['B'].width = 20; ws.column_dimensions['C'].width = 20
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = f'A1:C{n-1}'

wd = wb.create_sheet('DETALHE')
cab(wd, 1, ['MEDIDA', 'EMISSAO', 'ANO', 'NOME FANTASIA', 'CLIENTE (RAZÃO NA NOTA)', 'COD_CLI', 'COD_LOJA', 'CNPJ', 'DES_PROD', 'VLR_TOTAL'])
for i, rw in enumerate(sorted(det, key=lambda z: (z[0], z[1])), 2):
    for j, v in enumerate(rw, 1): wd.cell(i, j, v)
    wd.cell(i, 2).number_format = 'DD/MM/YYYY'; wd.cell(i, 10).number_format = MOEDA
for c, w in zip('ABCDEFGHIJ', [9, 12, 7, 40, 45, 9, 9, 20, 60, 16]): wd.column_dimensions[c].width = w
wd.freeze_panes = 'A2'; wd.auto_filter.ref = f'A1:J{len(det)+1}'
wb.save(SAI)

print('linhas', len(det), 'sem cadastro', sem_cad, 'fantasia com endereco', n_end)
g = {a: 0.0 for a in ANOS}
for m in MEDS:
    s = {a: sum(v[a] for v in tab[m].values()) for a in ANOS}
    for a in ANOS: g[a] += s[a]
    print(m, 'clientes', len(tab[m]), '2025', round(s[2025], 2), '2026', round(s[2026], 2))
print('TOTAL', round(g[2025], 2), round(g[2026], 2), round(g[2025] + g[2026], 2))
