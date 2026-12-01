"""TRACKING do MAPA (01/12/2026) — passo 1: base de vendas 2025 e 2026 por cliente (código), mês, semana e família.
Fontes: os arquivos "faturamento AAAA (...).xlsx" do TOTVS (198 - FATURAMENTO EQUIPE) de 2025 e 2026 e o "FAT - SQL.csv" do mês
corrente (o arquivo "ago_ontem" vai até a véspera de quando foi gerado; o que vier depois sai do FAT do mês, sem repetir dias).
Soma o VLR_TOTAL de todas as notas (venda menos devolução, como o TRACKING AUTOPEL v3). Pedidos = nº de pedidos distintos.
Família pela descrição: BOBINA / ETIQUETA / TAG / VOLANTE; o resto é SUPRIMENTOS.
Saída: pickle {(ano, mes, semana_iso ou 0, cod_cli, familia): [valor, set(pedidos), {vendedor da nota: valor}]} + a última data.
Vendedor da nota = NOME_VENDEDOR (a nota sai quase toda no nome de um diretor; serve de visão alternativa à carteira).
Uso: python vendas_base.py "<pasta dos faturamentos>" "<FAT - SQL.csv>" "<saida.pkl>" """
import sys, os, re, csv, glob, pickle, datetime as dt
from multiprocessing import Pool
import openpyxl

PASTA, FATCSV, SAI = sys.argv[1:4]
csv.field_size_limit(10 ** 8)


def data(v):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = str(v or '').strip()[:10]
    try: return dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
    except Exception: return None


def num(v):
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).strip().replace('.', '').replace(',', '.'))
    except Exception: return 0.0


def familia(desc):
    d = str(desc or '').strip().upper()
    for f in ('BOBINA', 'ETIQUETA', 'TAG', 'VOLANTE'):
        if d.startswith(f): return f
    return 'SUPRIMENTOS'


def soma(agg, d, cli, ped, desc, v, vend=''):
    sem = d.isocalendar()[1] if d.year == 2026 else 0
    k = (d.year, d.month, sem, cli, familia(desc))
    a = agg.setdefault(k, [0.0, set(), {}])
    a[0] += v
    if ped: a[1].add(ped)
    vend = str(vend or '').strip()
    a[2][vend] = a[2].get(vend, 0.0) + v


def le_xlsx(arq):
    agg, ult = {}, None
    ws = openpyxl.load_workbook(arq, read_only=True).active
    it = ws.iter_rows(values_only=True)
    for r in it:
        if r and 'EMISSAO' in [str(x or '').strip() for x in r]: h = [str(x or '').strip() for x in r]; break
    ix = {k: h.index(k) for k in ['EMISSAO', 'COD_CLI', 'PEDIDO', 'DES_PROD', 'VLR_TOTAL', 'NOME_VENDEDOR']}
    for r in it:
        if not r: continue
        d = data(r[ix['EMISSAO']])
        if not d or d.year not in (2025, 2026): continue
        soma(agg, d, str(r[ix['COD_CLI']] or '').strip(), str(r[ix['PEDIDO']] or '').strip(), r[ix['DES_PROD']], num(r[ix['VLR_TOTAL']]), r[ix['NOME_VENDEDOR']])
        ult = d if not ult or d > ult else ult
    return os.path.basename(arq), agg, ult


if __name__ == '__main__':
    arqs = sorted(glob.glob(os.path.join(PASTA, 'faturamento 2025*.xlsx')) + glob.glob(os.path.join(PASTA, 'faturamento 2026*.xlsx')))
    with Pool(4) as p: res = p.map(le_xlsx, arqs)
    agg, ultimo = {}, None
    for nome, a, ult in res:
        print(nome, len(a), 'chaves, última data', ult, flush=True)
        ultimo = ult if not ultimo or ult > ultimo else ultimo
        for k, v in a.items():
            b = agg.setdefault(k, [0.0, set(), {}]); b[0] += v[0]; b[1] |= v[1]
            for vv, x in v[2].items(): b[2][vv] = b[2].get(vv, 0.0) + x
    # FAT do mês: só os dias depois do último dia dos arquivos
    f = open(FATCSV, encoding='utf-8-sig', errors='replace'); next(f)
    r = csv.reader(f, delimiter=';'); h = [x.strip() for x in next(r)]
    ix = {k: h.index(k) for k in ['EMISSAO', 'COD_CLI', 'PEDIDO', 'DES_PROD', 'VLR_TOTAL', 'NOME_VENDEDOR']}
    n, fim = 0, ultimo
    for x in r:
        if len(x) < len(h) - 1: continue
        d = data(x[ix['EMISSAO']])
        if not d or d <= ultimo: continue
        soma(agg, d, x[ix['COD_CLI']].strip(), x[ix['PEDIDO']].strip(), x[ix['DES_PROD']], num(x[ix['VLR_TOTAL']]), x[ix['NOME_VENDEDOR']]); n += 1
        fim = d if d > fim else fim
    print('FAT do mês: itens depois de', ultimo, '=', n, '| dados até', fim)
    pickle.dump(dict(agg=agg, ate=fim), open(SAI, 'wb'))
    print('chaves', len(agg))
