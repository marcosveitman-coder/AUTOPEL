"""Conferência de certeza da aba "base FINAL" (14/12/2026): DT_FAT (L) e SITUAÇÃO (M) contra todas as fontes.

1. Por loja (código + loja), por CNPJ completo e por raiz: a nota mais nova em
   - Ultimo faturamento (VLR > 0), FAT - SQL.csv (notas do mês), Pedidos emitidos (pedido com nota e data de faturamento,
     VLR > 0; a TES vai junto para separar bonificação/remessa), bases de faturamento (ultima_nota_bases.tsv por loja e o
     cache por raiz do extract.py);
   - Pedidos abertos só como aviso (pedido em aberto não é compra).
2. Nome da rede na DESCRIÇÃO DO PRODUTO (produto personalizado, ex. "BOBINA ... 80X40M <REDE>"): cadastro de produtos,
   FAT do mês, Pedidos emitidos, Pedidos abertos e o cache de descrições das bases (última venda por descrição e UF).
3. Cadastros com o nome da rede (razão ou fantasia) que NÃO estão na base FINAL: Clientes, Ultimo faturamento, FAT,
   Pedidos emitidos e o cache de clientes das bases.
Uso: python certeza_base_final.py PLANILHA.xlsx BASES_LOJA.tsv PASTA_SAIDA DD/MM/AAAA
Saídas (com nomes de clientes; fora do git): certeza_lojas.tsv, certeza_produtos.tsv, certeza_cadastros.tsv."""
import csv, glob, os, pickle, re, sys, unicodedata, datetime as dt, collections
import openpyxl

PLAN, BASES_LOJA, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
HOJE = dt.datetime.strptime(sys.argv[4], '%d/%m/%Y').date()
TOT = os.environ.get('AUTOPEL_TOTVS') or sys.exit('defina AUTOPEL_TOTVS = pasta RELATORIOS TOTVS')
AGG = os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Temp', 'cruzamento_supermercados', 'agg')

from termos_redes_inativos import TERMOS, norm, acha, depois_medida


def ler(path):
    with open(path, encoding='utf-8-sig', errors='replace', newline='') as f:
        r = csv.reader(f, delimiter=';'); next(r, None); next(r, None)
        for lin in r: yield [c.strip() for c in lin]


def data(s):
    if isinstance(s, (dt.datetime, dt.date)): return s.date() if isinstance(s, dt.datetime) else s
    s = str(s or '').strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%Y%m%d'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None


def valor(s):
    s = str(s or '').strip(); s = s.replace('.', '').replace(',', '.') if ',' in s else s
    try: return float(s)
    except ValueError: return 0.0


dig = lambda s: re.sub(r'\D', '', str(s or ''))

# --- planilha
wb = openpyxl.load_workbook(PLAN, read_only=True, data_only=True)
bf = list(wb['base FINAL'].iter_rows(values_only=True))
lista = list(wb['danilo centurion (inativos)'].iter_rows(values_only=True)); wb.close()
base = [r for r in bf[1:] if r and r[0]]
rede_lin = {r[1]: i for i, r in enumerate(lista[1:], 2) if r[1]}
nossas = {(r[0], r[1]) for r in base}
cnpjs_nossos = {dig(r[2]) for r in base if len(dig(r[2])) == 14}
raizes_nossas = {dig(r[2])[:8] for r in base if len(dig(r[2])) == 14}

# --- notas: (fonte, data, cod, loja, cnpj, cliente, produto, valor, obs)
notas = []
for l in ler(os.path.join(TOT, 'CSV', 'Ultimo faturamento - SQL.csv')):
    if len(l) >= 26 and valor(l[25]) > 0 and data(l[24]):
        notas.append(('ultimo fat', data(l[24]), l[0], l[1], dig(l[2]), l[5], '', valor(l[25]), 'NF ' + l[23]))
fat_mes = []
for l in ler(os.path.join(TOT, 'CSV', 'FAT - SQL.csv')):
    if len(l) >= 20:
        fat_mes.append(l)
        if valor(l[19]) > 0 and data(l[1]):
            notas.append(('FAT mês', data(l[1]), l[2], l[3], dig(l[6]), l[13], l[16], valor(l[19]), 'NF ' + l[11]))
ped = []
for p in glob.glob(os.path.join(TOT, 'Pedidos emitidos', '*.csv')):
    for l in ler(p):
        if len(l) < 34: continue
        ped.append(l)
        d = data(l[27])
        if l[28] and d and d.year > 1900 and valor(l[26]) > 0:
            notas.append(('pedido faturado', d, l[10], l[11], dig(l[12]), l[13], l[20], valor(l[26]), 'TES ' + l[32] + ' ' + l[33]))
abertos = []
for l in ler(os.path.join(TOT, 'CSV', 'Pedidos abertos - SQL.csv')):
    if len(l) >= 26: abertos.append(l)
bases_loja = {}
with open(BASES_LOJA, encoding='utf-8') as f:
    for r in csv.DictReader(f, delimiter='\t'): bases_loja[(r['COD_CLIENT'], r['LOJA'])] = data(r['ULTIMA_NOTA_BASES'])
root, desc, cli = {}, {}, {}
for pk in glob.glob(os.path.join(AGG, '*.pkl')):
    d = pickle.load(open(pk, 'rb'))
    for nome, dst in (('root', root), ('cli', cli), ('desc', desc)):
        for k, v in d[nome].items():
            if k not in dst or v[0] > dst[k][0]: dst[k] = v
dint = lambda i: dt.date(i // 10000, i // 100 % 100, i % 100)

# --- 1. por loja / CNPJ / raiz
por_loja, por_cnpj, por_raiz = {}, {}, {}
def mx(dic, k, nota):
    if k and (k not in dic or nota[1] > dic[k][1]): dic[k] = nota
for n in notas:
    mx(por_loja, (n[2], n[3]), n); mx(por_cnpj, n[4] if len(n[4]) == 14 else '', n); mx(por_raiz, n[4][:8] if len(n[4]) == 14 else '', n)
for k, d in bases_loja.items():
    if d: mx(por_loja, k, ('bases (loja)', d, k[0], k[1], '', '', '', 0, ''))
for rz, v in root.items():
    mx(por_raiz, rz, ('bases (raiz)', dint(v[0]), '', '', v[3], v[2], '', 0, ''))
aberto_loja = collections.defaultdict(list)
for l in abertos: aberto_loja[(l[1], l[2])].append(l[11] + ' ' + l[12])

with open(os.path.join(OUT, 'certeza_lojas.tsv'), 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['COD', 'LOJA', 'CNPJ', 'REDE', 'L gravado', 'M gravado', 'nota mais nova (loja)', 'fonte', 'nota mais nova (CNPJ)',
                'fonte CNPJ', 'cliente CNPJ', 'nota mais nova (raiz)', 'fonte raiz', 'cliente raiz', 'pedido aberto', 'confere'])
    probl = 0
    for r in base:
        k = (r[0], r[1]); c = dig(r[2]); L = data(r[11]); M = r[12]
        nl, nc, nr = por_loja.get(k), por_cnpj.get(c), por_raiz.get(c[:8])
        dl = nl[1] if nl else None
        m_cert = 'ATIVO' if dl and (HOJE - dl).days < 360 else 'INATIVO'
        ok = (dl == L) and (m_cert == M)
        avisos = []
        if nc and (dl is None or nc[1] > dl): avisos.append('CNPJ tem nota mais nova em outro código')
        if nr and nr[1] and (HOJE - nr[1]).days < 360: avisos.append('RAIZ com compra < 360 dias')
        if not ok or avisos: probl += 1
        w.writerow([r[0], r[1], r[2], r[14], L or '', M, dl or '', nl[0] if nl else '', nc[1] if nc else '', nc[0] if nc else '',
                    (nc[5] + f' ({nc[2]}/{nc[3]})') if nc else '', nr[1] if nr else '', nr[0] if nr else '',
                    (nr[5] + (f' ({nr[2]}/{nr[3]})' if nr[2] else '')) if nr else '', ' | '.join(aberto_loja.get(k, [])),
                    'OK' if ok and not avisos else 'VER: ' + ('; '.join(([] if ok else ['L/M diferente']) + avisos))])
print('lojas:', len(base), 'a ver:', probl)

# --- 2. nome da rede na descrição do produto
achados = []
def prod(fonte, d, desc_, cod, loja, cnpj, cliente, vl, obs):
    tail = depois_medida(desc_)
    for n in acha(desc_):
        onde = 'depois da medida' if tail and n in acha(tail) else 'na descrição'
        achados.append([n, lista[n - 1][1], fonte, d or '', desc_, onde, cod, loja, cnpj, cliente, vl, obs])
for l in ler(os.path.join(TOT, 'produtos', 'PROTUDOS TOTVS - SQL.csv')):
    if len(l) >= 2: prod('cadastro de produtos', '', l[1], l[0], '', '', '', '', 'ATIVO=' + (l[11] if len(l) > 11 else ''))
for l in fat_mes: prod('FAT mês', data(l[1]), l[16], l[2], l[3], l[6], l[13], l[19], 'NF ' + l[11])
for l in ped: prod('pedido emitido' + (' (faturado)' if l[28] else ' (sem nota)'), data(l[27]) if l[28] else data(l[4]),
                   l[20], l[10], l[11], l[12], l[13], l[26], 'TES ' + l[33])
for l in abertos: prod('pedido aberto', data(l[11]), l[22], l[1], l[2], l[4], l[5], l[25], 'pedido ' + l[12])
for (dsc, uf), v in desc.items(): prod('bases (última venda da descrição na UF)', dint(v[0]), dsc, '', uf, v[3], v[2], '', 'seg ' + str(v[4]))
with open(os.path.join(OUT, 'certeza_produtos.tsv'), 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['linha lista', 'rede', 'fonte', 'data', 'descrição', 'onde', 'cod/produto', 'loja/UF', 'cnpj', 'cliente', 'valor', 'obs'])
    w.writerows(sorted(achados, key=lambda a: (a[0], str(a[3]))))
print('produtos com nome de rede:', len(achados), collections.Counter(a[1] for a in achados).most_common(40))

# --- 3. cadastros com o nome da rede fora da base FINAL
cads = {}
for l in ler(os.path.join(TOT, 'CSV', 'Clientes - SQL.csv')):
    if len(l) >= 6: cads[(l[0], l[1])] = (l[2], l[3], dig(l[4]))
for l in ler(os.path.join(TOT, 'CSV', 'Ultimo faturamento - SQL.csv')):
    if len(l) >= 7: cads.setdefault((l[0], l[1]), (l[5], l[6], dig(l[2])))
fora = []
for k, (nome, fant, c) in cads.items():
    if k in nossas: continue
    for n in set(acha(nome) + acha(fant)):
        nl = por_loja.get(k)
        fora.append([n, lista[n - 1][1], k[0], k[1], c, nome, fant, nl[1] if nl else '', nl[0] if nl else '',
                     'mesma raiz da base' if c[:8] in raizes_nossas else ''])
for (nome, uf), v in cli.items():
    if dig(v[3]) in cnpjs_nossos: continue
    for n in acha(nome):
        fora.append([n, lista[n - 1][1], '(bases)', uf, v[3], nome, '', dint(v[0]), 'bases (cliente+UF)', ''])
with open(os.path.join(OUT, 'certeza_cadastros.tsv'), 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['linha lista', 'rede', 'cod', 'loja/UF', 'cnpj', 'razão', 'fantasia', 'nota mais nova', 'fonte', 'obs'])
    w.writerows(sorted(fora, key=lambda a: (a[0], str(a[7]))))
print('cadastros com nome de rede fora da base:', len(fora), collections.Counter(a[1] for a in fora).most_common(60))
