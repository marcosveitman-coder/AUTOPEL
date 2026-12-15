"""Segunda busca, rápida: nomes descobertos depois (razão social) e nome fantasia igual à marca.

Usa pré-filtro na linha crua, sem separar as colunas de quem não interessa.
"""
import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import os, glob, zipfile, io, csv, re, pickle, collections as C
from multiprocessing import Pool
import busca_rfb as b1
import extras

DIR = b1.DIR
EXTRA = {b1.norm(k): k for ks in extras.RAZOES.values() for k in ks}
RE_EXTRA = re.compile(r'\b(?:' + '|'.join(re.escape(k) for k in EXTRA) + r')\b')
FANT = {b1.norm(f): marca for marca, fs in extras.FANTASIAS.items() for f in fs}


def linhas(p):
    with zipfile.ZipFile(p) as z:
        with z.open(z.namelist()[0]) as f:
            for ln in io.TextIOWrapper(f, 'latin-1', newline=''):
                yield ln


def campos(ln):
    return next(csv.reader([ln], delimiter=';'))


def emp(p):
    out = {}
    for ln in linhas(p):
        if not RE_EXTRA.search(ln):
            continue
        r = campos(ln)
        hit = tuple(EXTRA[m] for m in set(RE_EXTRA.findall(b1.norm(r[1]))))
        if hit:
            out[r[0]] = (r[1], r[2], r[4], r[5], hit)
    return out


RZ = None


def init(s):
    global RZ
    RZ = s


def novo():
    return dict(ativos=0, fil=0, ind=0, ufs=C.Counter(), ind_ufs=C.Counter(), ind_cnae=C.Counter(), matriz=None, fant=set())


def est(p):
    out, fant = {}, []
    for ln in linhas(p):
        quer = ln[1:9] in RZ
        if not quer:
            fim = ln.find('"', 28)
            nome = ln[28:fim]
            if len(nome) < 2 or nome not in FANT:
                continue
        r = campos(ln)
        ativa = r[5] == '02'
        if not quer:
            if ativa:
                fant.append((FANT[r[4]], r[0] + r[1] + r[2], r[3], r[4], r[19], r[20], r[11], r[27].lower()))
            continue
        o = out.get(r[0])
        if o is None:
            o = out[r[0]] = novo()
        if ativa:
            o['ativos'] += 1
            o['ufs'][r[19]] += 1
            if r[3] == '2':
                o['fil'] += 1
            if b1.industrial(r[11]):
                o['ind'] += 1
                o['ind_ufs'][r[19]] += 1
                o['ind_cnae'][r[11]] += 1
        if r[3] == '1':
            o['matriz'] = (r[0] + r[1] + r[2], r[4], r[5], r[19], r[20], r[11], r[27].lower(), r[10])
        if r[4] and len(o['fant']) < 6 and ativa:
            o['fant'].add(r[4])
    return out, fant


if __name__ == '__main__':
    E1, S1 = pickle.load(open('rfb.pkl', 'rb'))
    with Pool(4) as pool:
        E = {}
        for d in pool.map(emp, sorted(glob.glob(os.path.join(DIR, 'Empresas*.zip')))):
            E.update(d)
    E = {k: v for k, v in E.items() if k not in E1}
    print('empresas novas', len(E), flush=True)
    with Pool(4, initializer=init, initargs=(set(E),)) as pool:
        S, F = {}, []
        for d, fant in pool.map(est, sorted(glob.glob(os.path.join(DIR, 'Estabelecimentos*.zip')))):
            F += fant
            for k, v in d.items():
                o = S.get(k)
                if o is None:
                    S[k] = v
                    continue
                for c in ('ativos', 'fil', 'ind'):
                    o[c] += v[c]
                for c in ('ufs', 'ind_ufs', 'ind_cnae'):
                    o[c].update(v[c])
                o['matriz'] = o['matriz'] or v['matriz']
                o['fant'] |= v['fant']
    pickle.dump((E, S, F), open('rfb2.pkl', 'wb'))
    print('estabelecimentos ok', len(S), 'fantasias', len(F))
