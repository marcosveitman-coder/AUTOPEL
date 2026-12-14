"""Última nota (valor > 0) por cliente + loja nas bases de faturamento (pasta Legacy do TOTVS), só para uma lista de lojas.
Uso: python ultima_nota_loja.py LOJAS.tsv SAIDA.tsv [PASTA_BASES]
PASTA_BASES: a pasta Legacy fica só na nuvem (OneDrive baixa ~700 MB e trava a leitura); prefira as cópias locais
"fat AAAA.N.xlsx" da pasta Bases Claude (14/12/2026).
LOJAS.tsv: colunas COD_CLIENT e LOJA (cabeçalho na 1ª linha), como a saída do base_final_lojas.py.
Lê as abas pelo cabeçalho (EMISSAO, COD_CLI, COD_LOJA, VLR_TOTAL); pula a aba Planilha1 do 2025.2 (cópia de dezembro)."""
import csv, glob, os, sys, datetime as dt
from multiprocessing import Pool
import openpyxl

PASTA = sys.argv[3] if len(sys.argv) > 3 else os.path.join(os.environ.get('AUTOPEL_TOTVS', ''), 'Legacy')


def data(v):
    if isinstance(v, (dt.datetime, dt.date)): return v if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v.date()
    s = str(v or '').strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None


def num(v):
    if isinstance(v, (int, float)): return float(v)
    s = str(v or '').strip()
    s = s.replace('.', '').replace(',', '.') if ',' in s else s
    try: return float(s)
    except ValueError: return 0.0


def cod(v, n):
    s = str(v if v is not None else '').strip()
    if s.endswith('.0'): s = s[:-2]
    return s.zfill(n) if s.isdigit() else s


def trabalho(arg):
    arq, alvo = arg
    res, n = {}, 0
    wb = openpyxl.load_workbook(arq, read_only=True, data_only=True)
    for ws in wb.worksheets:
        if '2025.2' in os.path.basename(arq) and ws.title.lower().startswith('planilha1'): continue
        it = ws.iter_rows(values_only=True)
        cab = None
        for _ in range(5):
            r = next(it, None)
            if r and 'COD_CLI' in [str(c or '').strip() for c in r]:
                cab = [str(c or '').strip() for c in r]; break
        if not cab: continue
        iE, iC, iL, iV = cab.index('EMISSAO'), cab.index('COD_CLI'), cab.index('COD_LOJA'), cab.index('VLR_TOTAL')
        for r in it:
            n += 1
            k = (cod(r[iC], 6), cod(r[iL], 4))
            if k not in alvo or num(r[iV]) <= 0: continue
            d = data(r[iE])
            if d and (k not in res or d > res[k]): res[k] = d
    wb.close()
    return arq, n, res


if __name__ == '__main__':
    with open(sys.argv[1], encoding='utf-8') as f:
        alvo = {(r['COD_CLIENT'], r['LOJA']) for r in csv.DictReader(f, delimiter='\t')}
    arqs = glob.glob(os.path.join(PASTA, 'fat *.xlsx')) or glob.glob(os.path.join(PASTA, '*.xlsx'))
    arqs = sorted(arqs, key=os.path.getsize, reverse=True)
    final = {}
    with Pool(4) as p:
        for arq, n, res in p.imap_unordered(trabalho, [(a, alvo) for a in arqs]):
            print(os.path.basename(arq), n, 'linhas', len(res), 'lojas achadas', flush=True)
            for k, d in res.items():
                if k not in final or d > final[k][0]: final[k] = (d, os.path.basename(arq))
    with open(sys.argv[2], 'w', encoding='utf-8', newline='') as s:
        w = csv.writer(s, delimiter='\t', lineterminator='\n')
        w.writerow(['COD_CLIENT', 'LOJA', 'ULTIMA_NOTA_BASES', 'ARQUIVO'])
        for k, (d, a) in sorted(final.items()): w.writerow([k[0], k[1], d.strftime('%d/%m/%Y'), a])
    print(len(final), 'lojas com nota nas bases')
