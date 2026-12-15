"""Farmácias inativas / não clientes com decisores (15/12/2026) — passo 1: extrai do MAPA e confere o status no TOTVS do dia.
Uso (numa pasta de trabalho fora do git): AUTOPEL_TOTVS=<pasta RELATORIOS TOTVS> python inativas_extrai.py "<MAPA MERCADO V2.xlsm>" DD/MM/AAAA
Gera mapa.pkl (drogarias da Alessandra Dayan VF, aba DECISORES, abas por rede) e alvo.pkl (redes INATIVO/NÃO É CLIENTE,
raízes, nº de lojas, última compra pela raiz no Ultimo faturamento e pela FARMACIA VF).
Depois: inativas_junta.py → inativas_planilha.py <saida.xlsx>."""
import sys, os, re, pickle, datetime as dt
from openpyxl import load_workbook
MAPA, HOJE = sys.argv[1], dt.datetime.strptime(sys.argv[2], '%d/%m/%Y').date()
CSV = os.path.join(os.environ.get('AUTOPEL_TOTVS') or sys.exit('defina AUTOPEL_TOTVS'), 'CSV')
def raiz(c): c = re.sub(r'\D', '', str(c or '')); return c[:8] if len(c) >= 8 else None
def le(nome):
    t = open(os.path.join(CSV, nome), encoding='utf-8-sig', errors='replace').read().splitlines()
    return [c.strip() for c in t[1].split(';')], [l.split(';') for l in t[2:] if l.strip()]
wb = load_workbook(MAPA, read_only=True, data_only=True)
ws = wb['Alessandra Dayan VF']; vf = []
for i, r in enumerate(ws.iter_rows(min_row=9, max_row=558, max_col=30, values_only=True), 9):   # cabeçalho na linha 8
    if r[3] and r[10] == 'DROGARIA':
        vf.append((i, r[1], r[3], r[4], r[5], r[9], r[11], [(r[j], r[j + 1], r[j + 2]) for j in (15, 18, 21, 24, 27) if r[j]]))
dec = list(wb['DECISORES 07.12.2026'].iter_rows(min_row=7, max_col=17, values_only=True))
ABAS = ['DROGAL', 'Drogarias Nissei', 'REDE D1000 (PROFARMA)', 'DROGARIA VENANCIO', 'DROGÃO SUPER', 'DROGARIA MODERNA',
        'DROGARIA MINAS BRASIL', 'REDEPHARMA', 'A NOSSA DROGARIA', 'FARMACIA SANTA LUCIA', 'FARMACIAS VALE VERDE', 'CLAMED',
        'FARMÁCIAS SÃO JOÃO', 'DROGARIA ARAUJO']
abas = {n: list(wb[n].iter_rows(max_col=9, values_only=True)) for n in ABAS if n in wb.sheetnames}
pickle.dump({'vf': vf, 'dec': dec, 'abas': abas}, open('mapa.pkl', 'wb'))
alvo = {}
for (i, tipo, nome, uf, lojas, st, cnpj, cont) in vf:
    if st in ('INATIVO', 'NÃO É CLIENTE'):
        alvo[nome] = {'tipo': tipo, 'uf': uf, 'lojas': lojas, 'st_mapa': st, 'raizes': {raiz(cnpj)} - {None}}
# redes da aba DECISORES que não estão na Alessandra Dayan VF: linhas "Rede (CNPJ próprio)" da FARMACIA VF
EXT = {'DROGÃO SUPER': 'DROGÃO SUPER', 'DROGARIA MODERNA': 'DROGARIA MODERNA', 'DROGARIA MINAS BRASIL': 'DROGARIA MINAS BRASIL',
       'REDEPHARMA': 'REDEPHARMA', 'A NOSSA DROGARIA': 'A NOSSA DROGARIA', 'FARMÁCIA VALE VERDE': 'FARMÁCIAS VALE VERDE'}
fvf = list(wb['"FARMACIA VF"'].iter_rows(min_row=7, values_only=True))   # cabeçalho na linha 6
for r in fvf:
    if r[2] != 'Rede (CNPJ próprio)': continue
    nomes = ' '.join(str(x) for x in r[1:6] if x).upper(); k = None
    for p, c in EXT.items():
        if p in nomes: k = c
    if 'SANTA LUCIA' in nomes and 'DROGARIAS SANTA LUCIA' in nomes: k = 'FARMÁCIA SANTA LÚCIA'
    if not k or k in alvo and alvo[k].get('ok'): continue
    a = alvo.setdefault(k, {'tipo': 'REDE PRÓPRIA', 'uf': r[8], 'lojas': 0, 'st_mapa': r[13], 'raizes': set(), 'extra': 1})
    if raiz(r[6]): a['raizes'].add(raiz(r[6]))
    a['lojas'] = (a['lojas'] or 0) + int(r[7] or 0)
cab, rows = le('Ultimo faturamento - SQL.csv'); ic, idt, iv = cab.index('CNPJ'), cab.index('DT_FAT'), cab.index('VLR_TOTAL')
ult = {}
for l in rows:
    if len(l) <= iv: continue
    try: v = float(l[iv].replace('.', '').replace(',', '.')); t = l[idt].strip()[:10]
    except ValueError: continue
    try: d = dt.datetime.strptime(t, '%d/%m/%Y').date() if '/' in t else dt.date.fromisoformat(t)
    except ValueError: continue
    z = raiz(l[ic])
    if z and v > 0 and (z not in ult or d > ult[z]): ult[z] = d   # compra = nota com valor > 0
cabc, rc = le('Clientes - SQL.csv'); icc = [i for i, c in enumerate(cabc) if 'CNPJ' in c][0]
cad = {raiz(l[icc]) for l in rc if len(l) > icc}
porraiz, porrede = {}, {}
for r in fvf:
    d = r[12].date() if isinstance(r[12], dt.datetime) else None
    if raiz(r[6]): porraiz.setdefault(raiz(r[6]), []).append(d)
    if r[1] and r[2] in ('Associação / franquia', 'Rede (CNPJ próprio)'): porrede.setdefault(str(r[1]).upper()[:12], []).append(d)
for k, a in alvo.items():
    ds = [ult[z] for z in a['raizes'] if z in ult]; u = max(ds) if ds else None
    a['ult_raiz'] = u
    a['st_raiz'] = 'ATIVO' if u and (HOJE - u).days < 360 else ('INATIVO' if u or any(z in cad for z in a['raizes']) else 'NÃO É CLIENTE')
    a['ult_vf'] = max([d for z in a['raizes'] for d in porraiz.get(z, []) if d], default=None)
    a['ult_vf_rede'] = max([d for d in porrede.get(k.upper()[:12], []) if d], default=None)
    if a['st_raiz'] == 'ATIVO': print('ATENÇÃO: ficou ATIVO no TOTVS de hoje:', k, u)
pickle.dump(alvo, open('alvo.pkl', 'wb')); print(len(alvo), 'redes inativas / não clientes')
