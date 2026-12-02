"""Aba CONSUMO (HISTORICO) do MAPA (02/12/2026) — passo 1: quantidade vendida por segmento, família de produto e cliente.
Fontes (pedido do usuário): "faturamento 2025 (jan_jun)", "faturamento 2025 (jul_dez)", "faturamento 2026 (jan_jul)" e
"faturamento 2026 (ago_ontem)" (198 - FATURAMENTO EQUIPE), colunas pelo cabeçalho: EMISSAO, SEGMENTO, Estado, COD_CLI, CLIENTE,
DESC_FAMILIA (coluna AC, a micro família) e QUANT (coluna R), mais VLR_TOTAL.
Macro família pela DESC_FAMILIA: começa com BOBINA → BOBINAS, ETIQUETA → ETIQUETAS, TAG → TAG; o resto fica fora da base
(mas entra no valor total do cliente, que dá o porte).
PORTE DO CLIENTE (2º pedido de 02/12) = curva ABC dentro do segmento pelo valor total comprado (todos os produtos, 2025 + 2026):
A = clientes que somam os primeiros 80% do valor do segmento, B = os 15% seguintes, C = os 5% finais.
MÉDIA MÊS = quantidade ÷ meses do ano com dados (2025: 12; 2026: de 1º/jan até a última data, em fração de mês).
Soma tudo (venda e devolução). Saídas:
  - base TSV: ano, mês, período comparável, segmento, porte, UF, macro, micro, cliente, quantidade, média mês, valor, notas;
  - médias TSV: por segmento × porte × macro e ano, nº de clientes e média mensal por cliente (a dinâmica não conta clientes
    distintos sem o modelo de dados, por isso esta tabela sai pronta).
Uso: python consumo_base.py "<pasta dos faturamentos>" "<base.tsv>" "<medias.tsv>" """
import sys, os, datetime as dt
from multiprocessing import Pool
import openpyxl

PASTA, SAI, SAI_MED = sys.argv[1:4]
ARQS = ['faturamento 2025 (jan_jun).xlsx', 'faturamento 2025 (jul_dez).xlsx', 'faturamento 2026 (jan_jul).xlsx',
        'faturamento 2026 (ago_ontem).xlsx']
MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ']
MACROS = ['BOBINAS', 'ETIQUETAS', 'TAG']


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
    agg, tot, nomes, ult, lidas = {}, {}, {}, None, 0
    ws = openpyxl.load_workbook(arq, read_only=True).active
    it = ws.iter_rows(values_only=True)
    for r in it:
        if r and 'EMISSAO' in [str(x or '').strip() for x in r]: h = [str(x or '').strip() for x in r]; break
    ix = {k: h.index(k) for k in ['EMISSAO', 'SEGMENTO', 'Estado', 'COD_CLI', 'CLIENTE', 'DESC_FAMILIA', 'QUANT', 'VLR_TOTAL', 'NTA_FISCAL']}
    for r in it:
        if not r: continue
        d = data(r[ix['EMISSAO']])
        if not d: continue
        lidas += 1
        seg = str(r[ix['SEGMENTO']] or '').strip() or 'SEM SEGMENTO'
        cli = str(r[ix['COD_CLI']] or '').strip()
        v = num(r[ix['VLR_TOTAL']])
        tot[(seg, cli)] = tot.get((seg, cli), 0.0) + v
        nomes[cli] = (d, str(r[ix['CLIENTE']] or '').strip()) if cli not in nomes or d >= nomes[cli][0] else nomes[cli]
        fam = str(r[ix['DESC_FAMILIA']] or '').strip()
        mc = macro(fam)
        if not mc: continue
        k = (d.year, d.month, d.day, seg, str(r[ix['Estado']] or '').strip(), mc, fam, cli)
        a = agg.setdefault(k, [0.0, 0.0, set()])
        a[0] += num(r[ix['QUANT']]); a[1] += v; a[2].add(str(r[ix['NTA_FISCAL']] or '').strip())
        ult = d if not ult or d > ult else ult
    return os.path.basename(arq), agg, tot, nomes, ult, lidas


if __name__ == '__main__':
    with Pool(4) as p: res = p.map(le, [os.path.join(PASTA, a) for a in ARQS])
    agg, tot, nomes, ate = {}, {}, {}, None
    for nome, a, t, nm, ult, lidas in res:
        print(nome, 'linhas', lidas, '| chaves', len(a), '| última data', ult, flush=True)
        ate = ult if not ate or ult > ate else ate
        for k, v in a.items():
            b = agg.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
        for k, v in t.items(): tot[k] = tot.get(k, 0.0) + v
        for c, (d, n) in nm.items():
            if c not in nomes or d >= nomes[c][0]: nomes[c] = (d, n)
    # porte: curva ABC por segmento pelo valor total comprado (todos os produtos)
    porte, por_seg = {}, {}
    for (seg, cli), v in tot.items(): por_seg.setdefault(seg, []).append((v, cli))
    for seg, lst in por_seg.items():
        lst.sort(reverse=True)
        total = sum(v for v, _ in lst if v > 0) or 1.0
        acum = 0.0
        for v, cli in lst:
            antes = acum / total
            acum += max(v, 0.0)
            porte[(seg, cli)] = 'A' if antes < 0.80 else ('B' if antes < 0.95 else 'C')
    ROT = {'A': 'A (80% do valor do segmento)', 'B': 'B (15% seguintes)', 'C': 'C (5% finais)'}
    lim = (ate.month, ate.day)
    meses = {2025: 12.0, 2026: (ate - dt.date(2026, 1, 1)).days / 365.0 * 12 + 12 / 365.0}
    final = {}
    for (a, m, dia, seg, uf, mc, fam, cli), v in agg.items():
        k = (a, m, (m, dia) <= lim, seg, ROT[porte[(seg, cli)]], uf, mc, fam, cli)
        b = final.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
    with open(SAI, 'w', encoding='utf-8') as f:
        f.write('\t'.join(['ANO', 'MÊS', 'MÊS/ANO', 'PERÍODO COMPARÁVEL', 'SEGMENTO', 'PORTE DO CLIENTE', 'UF', 'MACRO FAMÍLIA',
                           'MICRO FAMÍLIA', 'CLIENTE', 'QUANTIDADE', 'MÉDIA MÊS', 'VALOR (R$)', 'NOTAS']) + '\n')
        for (a, m, cp, seg, pt, uf, mc, fam, cli), (q, v, nf) in sorted(final.items()):
            rot = f'{cli} - {nomes.get(cli, (None, ""))[1]}'.replace('\t', ' ')
            f.write('\t'.join([str(a), str(m), f'{m:02d}-{MESES[m - 1]}', 'SIM' if cp else 'NÃO', seg, pt, uf, mc, fam, rot,
                               f'{q:.2f}', f'{q / meses[a]:.4f}', f'{v:.2f}', str(len(nf))]) + '\n')
    print('dados até', ate, '| meses 2026', round(meses[2026], 2), '| linhas', len(final))
    # médias por cliente: segmento × porte × macro × ano
    med = {}
    for (a, m, cp, seg, pt, uf, mc, fam, cli), (q, v, nf) in final.items():
        for p_ in (pt, 'TODOS'):
            x = med.setdefault((seg, p_, mc, a), [0.0, set()]); x[0] += q; x[1].add(cli)
    segs = sorted({k[0] for k in med})
    with open(SAI_MED, 'w', encoding='utf-8') as f:
        cab = ['SEGMENTO', 'PORTE DO CLIENTE']
        for mc in MACROS:
            cab += [f'{mc} | Clientes 2025', f'{mc} | Clientes 2026', f'{mc} | Média mês por cliente 2025',
                    f'{mc} | Média mês por cliente 2026', f'{mc} | Var. %']
        f.write('\t'.join(cab) + '\n')
        for seg in segs:
            for p_ in ['TODOS'] + [ROT[x] for x in 'ABC']:
                if not any((seg, p_, mc, a) in med for mc in MACROS for a in (2025, 2026)): continue
                lin = [seg, 'TODOS OS PORTES' if p_ == 'TODOS' else p_]
                for mc in MACROS:
                    vals = []
                    for a in (2025, 2026):
                        q, cs = med.get((seg, p_, mc, a), [0.0, set()])
                        vals.append((len(cs), q / meses[a] / len(cs) if cs else None))
                    (c5, m5), (c6, m6) = vals
                    var = (m6 / m5 - 1) if m5 and m6 is not None and m5 > 0 else None
                    lin += [str(c5), str(c6), '' if m5 is None else f'{m5:.4f}', '' if m6 is None else f'{m6:.4f}',
                            '' if var is None else f'{var:.6f}']
                f.write('\t'.join(lin) + '\n')
    print('médias: segmentos', len(segs))
    tot_c = {}
    for (a, m, cp, seg, pt, uf, mc, fam, cli), (q, v, nf) in final.items():
        if cp: tot_c[(a, mc)] = tot_c.get((a, mc), 0) + q
    print('período comparável (1º/jan até', lim, '):', {k: round(v) for k, v in sorted(tot_c.items())})
