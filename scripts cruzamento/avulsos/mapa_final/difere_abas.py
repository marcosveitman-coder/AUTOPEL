# Confere uma cópia do MAPA gravada pelo Excel contra o original (14/12/2026):
#  - lista de abas: as antigas na mesma ordem, e quais são novas;
#  - valores célula a célula de todas as abas antigas (openpyxl read_only; fórmulas comparadas como texto);
#  - filtro (autoFilter) e linhas ocultas de uma aba com filtro (padrão: "Alessandra Dayan VF"), pelo XML;
#  - macro (vbaProject.bin), nº de tabelas dinâmicas e caches, nomes definidos.
# Uso: python difere_abas.py ORIGINAL.xlsm COPIA.xlsm ["Aba com filtro"]
import re, sys, zipfile
from openpyxl import load_workbook

orig, copia = sys.argv[1], sys.argv[2]
aba_filtro = sys.argv[3] if len(sys.argv) > 3 else 'Alessandra Dayan VF'


def abas_xml(caminho):
    """nome da aba -> parte XML (pelo workbook.xml e suas relações)."""
    z = zipfile.ZipFile(caminho)
    wb = z.read('xl/workbook.xml').decode('utf-8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    alvo = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels)}
    alvo.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
    res = []
    for m in re.finditer(r'<sheet [^>]*?name="([^"]*)"[^>]*?r:id="([^"]+)"', wb):
        nome = m.group(1).replace('&quot;', '"').replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>').replace('&apos;', "'")
        t = alvo[m.group(2)].lstrip('/')
        res.append((nome, t if t.startswith('xl/') else 'xl/' + t))
    return z, wb, res


za, wba, la = abas_xml(orig)
zb, wbb, lb = abas_xml(copia)
na, nb = [n for n, _ in la], [n for n, _ in lb]
novas = [n for n in nb if n not in na]
print('abas: original', len(na), '| cópia', len(nb), '| novas:', novas, '| sumiram:', [n for n in na if n not in nb])
print('abas antigas na mesma ordem:', [n for n in nb if n in na] == na, '| novas no fim:', nb[len(na):] == novas)

# filtro e linhas ocultas da aba com filtro
pa, pb = dict(la)[aba_filtro], dict(lb)[aba_filtro]
xa, xb = za.read(pa).decode('utf-8'), zb.read(pb).decode('utf-8')
fa, fb = re.search(r'<autoFilter.*?(?:/>|</autoFilter>)', xa, re.S), re.search(r'<autoFilter.*?(?:/>|</autoFilter>)', xb, re.S)
oa = re.findall(r'<row r="(\d+)"[^>]*?hidden="1"', xa)
ob = re.findall(r'<row r="(\d+)"[^>]*?hidden="1"', xb)
print(f'{aba_filtro}: filtro igual = {bool(fa and fb and fa.group(0) == fb.group(0))} | ocultas {len(oa)} x {len(ob)} | mesmas linhas = {oa == ob}')

# macro, dinâmicas, nomes definidos
ma = za.read('xl/vbaProject.bin') if 'xl/vbaProject.bin' in za.namelist() else None
mb = zb.read('xl/vbaProject.bin') if 'xl/vbaProject.bin' in zb.namelist() else None
print('macro (vbaProject.bin) igual:', ma is not None and ma == mb)
for pref in ('xl/pivotTables/pivotTable', 'xl/pivotCache/pivotCacheDefinition', 'xl/slicers/slicer'):
    print(pref.split('/')[-1], sum(n.startswith(pref) for n in za.namelist()), 'x', sum(n.startswith(pref) for n in zb.namelist()))
da = re.findall(r'<definedName [^>]*>.*?</definedName>', wba, re.S)
db = re.findall(r'<definedName [^>]*>.*?</definedName>', wbb, re.S)
print('nomes definidos:', len(da), 'x', len(db), '| iguais:', da == db, '| diferentes:', [d[:120] for d in db if d not in da][:5])

# valores célula a célula das abas antigas
A = load_workbook(orig, read_only=True, data_only=False)
B = load_workbook(copia, read_only=True, data_only=False)
dif_total = 0
for nome in na:
    ra = [tuple(c for c in r) for r in A[nome].iter_rows(values_only=True)]
    rb = [tuple(c for c in r) for r in B[nome].iter_rows(values_only=True)]
    # tira linhas e colunas vazias do fim (o Excel pode mudar a dimensão)
    def limpa(rows):
        rows = [list(r) for r in rows]
        while rows and all(v is None for v in rows[-1]):
            rows.pop()
        return [tuple(r[:max([i + 1 for i, v in enumerate(r) if v is not None] or [0])]) for r in rows]
    ra, rb = limpa(ra), limpa(rb)
    n = 0
    for i in range(max(len(ra), len(rb))):
        x = ra[i] if i < len(ra) else ()
        y = rb[i] if i < len(rb) else ()
        if x != y:
            for j in range(max(len(x), len(y))):
                vx = x[j] if j < len(x) else None
                vy = y[j] if j < len(y) else None
                if vx != vy:
                    if n < 3:
                        print(f'  DIFERENÇA {nome} linha {i + 1} col {j + 1}: {vx!r} -> {vy!r}')
                    n += 1
    dif_total += n
    if n:
        print(f'aba {nome}: {n} células diferentes')
print('abas antigas conferidas:', len(na), '| células diferentes:', dif_total)
for nome in novas:
    rows = [r for r in B[nome].iter_rows(values_only=True)]
    print(f'aba nova {nome}: {len(rows)} linhas, {len(rows) - 5} pessoas')
A.close(); B.close()
