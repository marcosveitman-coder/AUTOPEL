"""Confere a versao PEDIDOS PORTAIS contra o arquivo de partida.

    python confere_portais.py ANTES.xlsx DEPOIS.xlsx

- Geral: so as formulas de AT, AV e AX mudaram, e o valor de cada linha bate com o recalculo (Saldo - Ped_Portais);
- outras abas: nenhuma formula mudou e nenhum valor digitado mudou (so celulas de dinamica ou de formula);
- larguras de coluna, alturas de linha, numero de abas e de dinamicas iguais.
Mostra os totais antes e depois (quantidade e R$).
"""
import collections
import re
import sys
import zipfile

import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl, range_boundaries

n = lambda x: float(x) if isinstance(x, (int, float)) and not isinstance(x, bool) else 0.0


def le(arq, valores):
    wb = openpyxl.load_workbook(arq, read_only=True, data_only=valores)
    out = {}
    for aba in wb.sheetnames:
        cel = {}
        ws = wb[aba]
        ws.reset_dimensions()
        espalha = []                      # formulas de matriz (FILTER, UNIQUE...): a area toda e resultado de formula
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            for j, v in enumerate(row, 1):
                if v is not None and v != '':
                    if getattr(v, 'ref', None) and getattr(v, 'text', None) is not None:
                        espalha.append((v.ref, v.text))
                        v = 'Formula ' + v.text
                    cel[(i, j)] = v if isinstance(v, (str, int, float, bool)) else str(v)
        for ref, texto in espalha:
            c1, l1, c2, l2 = range_boundaries(ref)
            for i in range(l1, l2 + 1):
                for j in range(c1, c2 + 1):
                    cel[(i, j)] = 'Formula ' + texto
        out[aba] = cel
    wb.close()
    return out


def pacote(arq):
    """abas -> parte; areas de dinamica por aba; larguras e alturas por aba."""
    z = zipfile.ZipFile(arq)
    wb = z.read('xl/workbook.xml').decode('utf-8')
    rel = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rm = {re.search(r'Id="([^"]+)"', e).group(1): re.search(r'Target="([^"]+)"', e).group(1)
          for e in re.findall(r'<Relationship [^>]+>', rel)}
    abas = {nm.replace('&amp;', '&'): 'xl/' + rm[r].replace('/xl/', '') for nm, r in
            re.findall(r'<sheet name="([^"]+)" sheetId="\d+"(?: state="\w+")? r:id="(rId\d+)"', wb)}
    din, larg, alt = {}, {}, {}
    for aba, p in abas.items():
        x = z.read(p).decode('utf-8')
        larg[aba] = {(m.group(1), m.group(2)): round(float(m.group(3)), 2) for m in
                     re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', x)}
        alt[aba] = {m.group(1): m.group(2) for m in re.finditer(r'<row r="(\d+)"[^>]*? ht="([\d.]+)"', x)}
        pr = p.replace('worksheets/', 'worksheets/_rels/') + '.rels'
        areas = []
        if pr in z.namelist():
            for alvo in re.findall(r'Target="[^"]*pivotTables/(pivotTable\d+\.xml)"', z.read(pr).decode('utf-8')):
                t = z.read('xl/pivotTables/' + alvo).decode('utf-8')
                c1, l1, c2, l2 = range_boundaries(re.search(r'<location ref="([^"]+)"', t).group(1))
                pag = re.search(r'rowPageCount="(\d+)"', t)
                areas.append((l1 - (int(pag.group(1)) + 1 if pag else 0), c1, l2, c2))
        din[aba] = areas
    return abas, din, larg, alt


def main(antes, depois):
    ab_a, din_a, larg_a, alt_a = pacote(antes)
    ab_d, din_d, larg_d, alt_d = pacote(depois)
    print('abas:', len(ab_a), '->', len(ab_d), '| dinamicas:', sum(map(len, din_a.values())), '->', sum(map(len, din_d.values())))
    fa, fd, va, vd = le(antes, False), le(depois, False), le(antes, True), le(depois, True)
    GERAL = next(a for a in ab_a if a.startswith('Geral (arq.') and a.endswith(')'))

    # Geral
    g_fa, g_fd, g_va, g_vd = fa[GERAL], fd[GERAL], va[GERAL], vd[GERAL]
    mudou_f = collections.Counter(gl(k[1]) for k in set(g_fa) | set(g_fd) if g_fa.get(k) != g_fd.get(k))
    print('Geral: colunas com formula/valor digitado diferente:', dict(mudou_f))
    mudou_v = collections.Counter(gl(k[1]) for k in set(g_va) | set(g_vd)
                                  if g_va.get(k) != g_vd.get(k) and not (abs(n(g_va.get(k)) - n(g_vd.get(k))) < 1e-6 and isinstance(g_va.get(k), (int, float))))
    print('Geral: colunas com resultado diferente:', dict(sorted(mudou_v.items(), key=lambda kv: ci(kv[0]))))
    linhas = [i for i in range(3, 5000) if (i, 2) in g_vd and (i, ci('AT')) in g_fd]
    erros, tot = 0, collections.Counter()
    for i in linhas:
        v = lambda c, base=g_vd: n(base.get((i, ci(c))))
        ponto, media, saldo, portal = v('E'), v('I'), v('CI') - 0, v('DH')
        s = saldo - portal
        if ponto == 0:
            esp = (max(0, -s), 0, 0)
        else:
            a = max(0, ponto - s)
            b = max(0, ponto - (s + a - media))
            esp = (a, b, max(0, ponto - (s + a + b - 2 * media)))
        if any(abs(e - v(c)) > 0.01 for e, c in zip(esp, ('AT', 'AV', 'AX'))):
            erros += 1
        for c in ('AT', 'AU', 'AV', 'AW', 'AX', 'AY'):
            tot[c, 'antes'] += n(g_va.get((i, ci(c))))
            tot[c, 'depois'] += v(c)
    print(f'Recalculo: {len(linhas)} linhas, {erros} diferentes')
    for c in ('AT', 'AU', 'AV', 'AW', 'AX', 'AY'):
        print(f'  {c}: {tot[c, "antes"]:>14,.0f} -> {tot[c, "depois"]:>14,.0f}')

    # outras abas
    ruins, resumo = [], {}
    for aba in ab_a:
        if aba == GERAL:
            continue
        areas = din_a[aba] + din_d[aba]
        na_din = lambda k: any(l1 <= k[0] <= l2 and c1 <= k[1] <= c2 for l1, c1, l2, c2 in areas)
        dif = 0
        for k in set(va[aba]) | set(vd[aba]) | set(fa[aba]) | set(fd[aba]):
            formula_mudou = fa[aba].get(k) != fd[aba].get(k)
            x, y = va[aba].get(k), vd[aba].get(k)
            valor_mudou = x != y and not (isinstance(x, (int, float)) and isinstance(y, (int, float)) and abs(x - y) < 1e-6)
            if not (formula_mudou or valor_mudou):
                continue
            dif += 1
            eh_formula = str(fd[aba].get(k, '')).startswith('=') or 'Formula' in str(fd[aba].get(k, ''))
            if not na_din(k) and (formula_mudou and not eh_formula or valor_mudou and not eh_formula):
                ruins.append((aba, f'{gl(k[1])}{k[0]}', x, y))
        if dif:
            resumo[aba] = dif
    print('Abas com resultado diferente (dinamicas e formulas):', resumo)
    print('Celulas fora de dinamica e de formula que mudaram:', len(ruins))
    for r in ruins[:15]:
        print('  ', r)

    dl = {a: sum(1 for k in set(larg_a[a]) | set(larg_d[a]) if larg_a[a].get(k) != larg_d[a].get(k)) for a in ab_a}
    da = {a: sum(1 for k in set(alt_a[a]) | set(alt_d[a]) if alt_a[a].get(k) != alt_d[a].get(k)) for a in ab_a}
    print('larguras diferentes:', {a: q for a, q in dl.items() if q})
    print('alturas diferentes:', {a: q for a, q in da.items() if q})


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
