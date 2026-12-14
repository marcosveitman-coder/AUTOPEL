"""Todas as vendas das bases de faturamento com o nome de uma rede da lista na descrição do produto (DES_PROD),
com todos os compradores (o cache do extract.py só guarda o último comprador por descrição e UF). 14/12/2026.
Uso: python produto_rede_bases.py SAIDA.tsv [PASTA_BASES]   (padrão: as cópias locais "fat *.xlsx" da pasta Bases Claude)
Saída: uma linha por rede + cliente/loja + descrição, com a nota mais nova, nº de notas e valor (VLR > 0)."""
import csv, glob, os, sys, datetime as dt
from multiprocessing import Pool
import openpyxl
from termos_redes_inativos import acha, depois_medida

PASTA = sys.argv[2] if len(sys.argv) > 2 else os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..', '..'))


def data(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v or '').strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None


def num(v):
    if isinstance(v, (int, float)): return float(v)
    s = str(v or '').strip(); s = s.replace('.', '').replace(',', '.') if ',' in s else s
    try: return float(s)
    except ValueError: return 0.0


def cod(v, n):
    s = str(v if v is not None else '').strip()
    if s.endswith('.0'): s = s[:-2]
    return s.zfill(n) if s.isdigit() else s


def trabalho(arq):
    res, cache = {}, {}
    wb = openpyxl.load_workbook(arq, read_only=True, data_only=True)
    for ws in wb.worksheets:
        if '2025.2' in os.path.basename(arq) and ws.title.lower().startswith('planilha1'): continue
        it = ws.iter_rows(values_only=True); cab = None
        for _ in range(5):
            r = next(it, None)
            if r and 'COD_CLI' in [str(c or '').strip() for c in r]: cab = [str(c or '').strip() for c in r]; break
        if not cab: continue
        ix = {n: (cab.index(n) if n in cab else None) for n in ('EMISSAO', 'COD_CLI', 'COD_LOJA', 'VLR_TOTAL', 'DES_PROD', 'CNPJ', 'CLIENTE', 'SEGMENTO')}
        g = lambda r, n: r[ix[n]] if ix[n] is not None and ix[n] < len(r) else None
        for r in it:
            desc = str(g(r, 'DES_PROD') or '').strip()
            if not desc: continue
            if desc not in cache:
                redes = acha(desc); tail = depois_medida(desc)
                cache[desc] = [(n, 'depois da medida' if tail and n in acha(tail) else 'na descrição') for n in redes]
            if not cache[desc] or num(g(r, 'VLR_TOTAL')) <= 0: continue
            d = data(g(r, 'EMISSAO'))
            for n, onde in cache[desc]:
                k = (n, cod(g(r, 'COD_CLI'), 6), cod(g(r, 'COD_LOJA'), 4), desc)
                v = res.get(k)
                if v is None: res[k] = [d, 1, num(g(r, 'VLR_TOTAL')), str(g(r, 'CNPJ') or ''), str(g(r, 'CLIENTE') or ''), str(g(r, 'SEGMENTO') or ''), onde]
                else:
                    v[1] += 1; v[2] += num(g(r, 'VLR_TOTAL'))
                    if d and (v[0] is None or d > v[0]): v[0] = d
    wb.close()
    return arq, res


if __name__ == '__main__':
    arqs = sorted(glob.glob(os.path.join(PASTA, 'fat *.xlsx')), key=os.path.getsize, reverse=True)
    final = {}
    with Pool(4) as p:
        for arq, res in p.imap_unordered(trabalho, arqs):
            print(os.path.basename(arq), len(res), 'combinações', flush=True)
            for k, v in res.items():
                f = final.get(k)
                if f is None: final[k] = v
                else:
                    f[1] += v[1]; f[2] += v[2]
                    if v[0] and (f[0] is None or v[0] > f[0]): f[0] = v[0]
    with open(sys.argv[1], 'w', encoding='utf-8', newline='') as s:
        w = csv.writer(s, delimiter='\t', lineterminator='\n')
        w.writerow(['linha lista', 'COD_CLI', 'COD_LOJA', 'DES_PROD', 'ultima nota', 'notas', 'valor', 'CNPJ', 'CLIENTE', 'SEGMENTO', 'onde'])
        for k, v in sorted(final.items()):
            w.writerow([k[0], k[1], k[2], k[3], v[0].strftime('%d/%m/%Y') if v[0] else '', v[1], round(v[2], 2)] + v[3:])
    print(len(final), 'combinações rede x cliente x produto')
