"""Aba CONSUMO (HISTORICO) do MAPA (02/12/2026) — passo 1: quantidade vendida por segmento, família de produto e cliente.
Fontes (pedido do usuário): "faturamento 2025 (jan_jun)", "faturamento 2025 (jul_dez)", "faturamento 2026 (jan_jul)" e
"faturamento 2026 (ago_ontem)" (198 - FATURAMENTO EQUIPE), colunas pelo cabeçalho: EMISSAO, SEGMENTO, Estado, COD_CLI, CLIENTE,
DESC_FAMILIA (coluna AC, a micro família) e QUANT (coluna R), mais VLR_TOTAL.
Macro família pela DESC_FAMILIA: começa com BOBINA → BOBINAS, ETIQUETA → ETIQUETAS, TAG → TAG; o resto fica fora da base
(mas entra no valor total do cliente, que dá o porte).
EMPRESA (4º pedido de 02/12) = raiz do CNPJ da nota (8 dígitos): junta os códigos do TOTVS da mesma empresa (uma rede grande tem
dezenas de códigos). Sem CNPJ de 14 dígitos (CPF ou vazio), a empresa é o próprio código. Nome = a razão social com mais valor.
PORTE DO CLIENTE (2º pedido de 02/12) = curva ABC dentro do segmento pelo valor total comprado (todos os produtos, 2025 + 2026),
por EMPRESA: A = empresas que somam os primeiros 80% do valor do segmento, B = os 15% seguintes, C = os 5% finais.
MÉDIA MÊS = quantidade ÷ meses do ano com dados (2025: 12; 2026: de 1º/jan até a última data, em fração de mês).
Soma tudo (venda e devolução). Saídas:
  - base TSV: ano, mês, período comparável, segmento, porte, UF, macro, micro, empresa, cliente, quantidade, média mês, valor, notas;
  - médias TSV: por segmento × porte × macro e ano, nº de empresas e média mensal por empresa (a dinâmica não conta empresas
    distintas sem o modelo de dados, por isso esta tabela sai pronta).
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


def empresa(cnpj, cli):
    d = ''.join(ch for ch in str(cnpj or '') if ch.isdigit())
    return ('R' + d[:8]) if len(d) == 14 else ('C' + cli)


def macro(fam):
    f = fam.upper()
    if f.startswith('BOBINA'): return 'BOBINAS'
    if f.startswith('ETIQUETA'): return 'ETIQUETAS'
    if f.startswith('TAG'): return 'TAG'
    return None


def le(arq):
    agg, tot, nomes, ult, lidas, enome = {}, {}, {}, None, 0, {}
    ws = openpyxl.load_workbook(arq, read_only=True).active
    it = ws.iter_rows(values_only=True)
    for r in it:
        if r and 'EMISSAO' in [str(x or '').strip() for x in r]: h = [str(x or '').strip() for x in r]; break
    ix = {k: h.index(k) for k in ['EMISSAO', 'SEGMENTO', 'Estado', 'COD_CLI', 'CLIENTE', 'DESC_FAMILIA', 'QUANT', 'VLR_TOTAL', 'NTA_FISCAL', 'CNPJ']}
    for r in it:
        if not r: continue
        d = data(r[ix['EMISSAO']])
        if not d: continue
        lidas += 1
        seg = str(r[ix['SEGMENTO']] or '').strip() or 'SEM SEGMENTO'
        cli = str(r[ix['COD_CLI']] or '').strip()
        v = num(r[ix['VLR_TOTAL']])
        emp = empresa(r[ix['CNPJ']], cli)
        tot[(seg, emp)] = tot.get((seg, emp), 0.0) + v
        nm = str(r[ix['CLIENTE']] or '').strip()
        nomes[cli] = (d, nm) if cli not in nomes or d >= nomes[cli][0] else nomes[cli]
        x = enome.setdefault(emp, {}); x[nm] = x.get(nm, 0.0) + v
        fam = str(r[ix['DESC_FAMILIA']] or '').strip()
        mc = macro(fam)
        if not mc: continue
        k = (d.year, d.month, d.day, seg, str(r[ix['Estado']] or '').strip(), mc, fam, emp, cli)
        a = agg.setdefault(k, [0.0, 0.0, set()])
        a[0] += num(r[ix['QUANT']]); a[1] += v; a[2].add(str(r[ix['NTA_FISCAL']] or '').strip())
        ult = d if not ult or d > ult else ult
    return os.path.basename(arq), agg, tot, nomes, ult, lidas, enome


if __name__ == '__main__':
    with Pool(4) as p: res = p.map(le, [os.path.join(PASTA, a) for a in ARQS])
    agg, tot, nomes, ate, enome = {}, {}, {}, None, {}
    for nome, a, t, nm, ult, lidas, en in res:
        print(nome, 'linhas', lidas, '| chaves', len(a), '| última data', ult, flush=True)
        ate = ult if not ate or ult > ate else ate
        for k, v in a.items():
            b = agg.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
        for k, v in t.items(): tot[k] = tot.get(k, 0.0) + v
        for e, dn in en.items():
            x = enome.setdefault(e, {})
            for n, v in dn.items(): x[n] = x.get(n, 0.0) + v
        for c, (d, n) in nm.items():
            if c not in nomes or d >= nomes[c][0]: nomes[c] = (d, n)
    # porte: curva ABC por segmento pelo valor total comprado (todos os produtos)
    porte, por_seg = {}, {}
    for (seg, emp), v in tot.items(): por_seg.setdefault(seg, []).append((v, emp))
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
    # rótulo da empresa: razão com mais valor + raiz + nº de códigos que compraram as 3 famílias
    cods = {}
    for k in agg: cods.setdefault(k[7], set()).add(k[8])
    erot = {}
    for e, cs in cods.items():
        nm = max(enome.get(e, {'': 0}).items(), key=lambda t: (t[1], t[0]))[0]
        if e.startswith('R'): r_ = f'raiz {e[1:]}' + (f', {len(cs)} códigos' if len(cs) > 1 else '')
        else: r_ = f'sem CNPJ, cód. {e[1:]}'
        erot[e] = f'{nm} ({r_})'.replace('	', ' ')
    for (a, m, dia, seg, uf, mc, fam, emp, cli), v in agg.items():
        k = (a, m, (m, dia) <= lim, seg, ROT[porte[(seg, emp)]], uf, mc, fam, emp, cli)
        b = final.setdefault(k, [0.0, 0.0, set()]); b[0] += v[0]; b[1] += v[1]; b[2] |= v[2]
    with open(SAI, 'w', encoding='utf-8') as f:
        f.write('\t'.join(['ANO', 'MÊS', 'MÊS/ANO', 'PERÍODO COMPARÁVEL', 'SEGMENTO', 'PORTE DO CLIENTE', 'UF', 'MACRO FAMÍLIA',
                           'MICRO FAMÍLIA', 'EMPRESA', 'CLIENTE', 'QUANTIDADE', 'MÉDIA MÊS', 'VALOR (R$)', 'NOTAS']) + '\n')
        for (a, m, cp, seg, pt, uf, mc, fam, emp, cli), (q, v, nf) in sorted(final.items()):
            rot = f'{cli} - {nomes.get(cli, (None, ""))[1]}'.replace('\t', ' ')
            f.write('\t'.join([str(a), str(m), f'{m:02d}-{MESES[m - 1]}', 'SIM' if cp else 'NÃO', seg, pt, uf, mc, fam, erot[emp], rot,
                               f'{q:.2f}', f'{q / meses[a]:.4f}', f'{v:.2f}', str(len(nf))]) + '\n')
    print('dados até', ate, '| meses 2026', round(meses[2026], 2), '| linhas', len(final), '| empresas', len(cods),
          '| empresas com 2+ códigos', sum(1 for cs in cods.values() if len(cs) > 1))
    # médias por cliente: segmento × porte × macro × ano
    med = {}
    for (a, m, cp, seg, pt, uf, mc, fam, emp, cli), (q, v, nf) in final.items():
        for p_ in (pt, 'TODOS'):
            x = med.setdefault((seg, p_, mc, a), [0.0, set()]); x[0] += q; x[1].add(emp)
    segs = sorted({k[0] for k in med})
    with open(SAI_MED, 'w', encoding='utf-8') as f:
        cab = ['SEGMENTO', 'PORTE DO CLIENTE']
        for mc in MACROS:
            cab += [f'{mc} | Empresas 2025', f'{mc} | Empresas 2026', f'{mc} | Média mês por empresa 2025',
                    f'{mc} | Média mês por empresa 2026', f'{mc} | Var. %']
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
    for (a, m, cp, seg, pt, uf, mc, fam, emp, cli), (q, v, nf) in final.items():
        if cp: tot_c[(a, mc)] = tot_c.get((a, mc), 0) + q
    print('período comparável (1º/jan até', lim, '):', {k: round(v) for k, v in sorted(tot_c.items())})
