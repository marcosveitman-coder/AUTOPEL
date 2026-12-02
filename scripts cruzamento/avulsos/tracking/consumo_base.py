"""Aba CONSUMO (HISTORICO) do MAPA (02/12/2026) — passo 1: quantidade vendida por segmento e família de produto.
Fontes (pedido do usuário): "faturamento 2025 (jan_jun)", "faturamento 2025 (jul_dez)", "faturamento 2026 (jan_jul)" e
"faturamento 2026 (ago_ontem)" (198 - FATURAMENTO EQUIPE), colunas pelo cabeçalho: EMISSAO, SEGMENTO, Estado, DESC_FAMILIA
(coluna AC, a micro família) e QUANT (coluna R), mais VLR_TOTAL.
Macro família pela DESC_FAMILIA: começa com BOBINA → BOBINAS, ETIQUETA → ETIQUETAS, TAG → TAG; o resto fica fora.
Soma tudo (venda e devolução). Saída: TSV com ano, mês, período comparável (até a última data de 2026, a mesma em 2025),
segmento, UF, macro, micro, quantidade, valor e nº de notas.
Uso: python consumo_base.py "<pasta dos faturamentos>" "<saida.tsv>" """
import sys, os, glob, datetime as dt
from multiprocessing import Pool
import openpyxl

PASTA, SAI = sys.argv[1:3]
ARQS = ['faturamento 2025 (jan_jun).xlsx', 'faturamento 2025 (jul_dez).xlsx', 'faturamento 2026 (jan_jul).xlsx',
        'faturamento 2026 (ago_ontem).xlsx']
MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ']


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


def macro(fam):
    f = fam.upper()
    if f.startswith('BOBINA'): return 'BOBINAS'
    if f.startswith('ETIQUETA'): return 'ETIQUETAS'
    if f.startswith('TAG'): return 'TAG'
    return None


def le(arq):
    agg, ult, lidas = {}, None, 0
    ws = openpyxl.load_workbook(arq, read_only=True).active
    it = ws.iter_rows(values_only=True)
    for r in it:
        if r and 'EMISSAO' in [str(x or '').strip() for x in r]: h = [str(x or '').strip() for x in r]; break
    ix = {k: h.index(k) for k in ['EMISSAO', 'SEGMENTO', 'Estado', 'DESC_FAMILIA', 'QUANT', 'VLR_TOTAL', 'NTA_FISCAL']}
    for r in it:
        if not r: continue
        d = data(r[ix['EMISSAO']])
        if not d: continue
        fam = str(r[ix['DESC_FAMILIA']] or '').strip()
        mc = macro(fam)
        lidas += 1
        if not mc: continue
        k = (d.year, d.month, d.day, str(r[ix['SEGMENTO']] or '').strip() or 'SEM SEGMENTO', str(r[ix['Estado']] or '').strip(), mc, fam)
        a = agg.setdefault(k, [0.0, 0.0, set()])
        a[0] += num(r[ix['QUANT']]); a[1] += num(r[ix['VLR_TOTAL']]); a[2].add(str(r[ix['NTA_FISCAL']] or '').strip())
        ult = d if not ult or d > ult else ult
    return os.path.basename(arq), agg, ult, lidas


if __name__ == '__main__':
    with Pool(4) as p: res = p.map(le, [os.path.join(PASTA, a) for a in ARQS])
    agg, ate = {}, None
    for nome, a, ult, lidas in res:
        print(nome, 'linhas', lidas, '| chaves', len(a), '| última data', ult, flush=True)
        ate = ult if not ate or ult > ate else ate
        for k, v in a.items():
            b = agg.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
    # período comparável pelo dia: (mês, dia) até a última data de 2026, igual nos dois anos
    lim = (ate.month, ate.day)
    final = {}
    for (a, m, dia, seg, uf, mc, fam), v in agg.items():
        k = (a, m, (m, dia) <= lim, seg, uf, mc, fam)
        b = final.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
    with open(SAI, 'w', encoding='utf-8') as f:
        f.write('\t'.join(['ANO', 'MÊS', 'MÊS/ANO', 'PERÍODO COMPARÁVEL', 'SEGMENTO', 'UF', 'MACRO FAMÍLIA', 'MICRO FAMÍLIA',
                           'QUANTIDADE', 'VALOR (R$)', 'NOTAS']) + '\n')
        for (a, m, cp, seg, uf, mc, fam), (q, v, nf) in sorted(final.items()):
            f.write('\t'.join([str(a), str(m), f'{m:02d}-{MESES[m - 1]}', 'SIM' if cp else 'NÃO', seg, uf, mc, fam,
                               f'{q:.2f}', f'{v:.2f}', str(len(nf))]) + '\n')
    print('dados até', ate, '| chaves', len(final))
    tot = {}
    for (a, m, cp, seg, uf, mc, fam), (q, v, nf) in final.items():
        if cp: tot[(a, mc)] = tot.get((a, mc), 0) + q
    print('período comparável (1º/jan até', lim, '):', {k: round(v) for k, v in sorted(tot.items())})
