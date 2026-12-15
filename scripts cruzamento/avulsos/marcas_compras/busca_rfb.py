import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import sys, os, glob, zipfile, io, csv, re, pickle, collections as C, unicodedata
from multiprocessing import Pool
import mapa
DIR = max(glob.glob(r'C:\dados_receita\*'))
TAB = str.maketrans('ÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇÑ','AAAAAEEEEIIIIOOOOOUUUUCN')
NAO = re.compile(r'[^A-Z0-9]+')
def norm(s): return NAO.sub(' ', s.upper().translate(TAB)).strip()

def indice():
    idx = C.defaultdict(list)
    for marca, v in mapa.carrega().items():
        for k in v['chaves']:
            w = tuple(norm(k).split())
            idx[w[0]].append((w, k))
    return idx
IDX = indice()

def emp(p):
    out = {}
    with zipfile.ZipFile(p) as z:
        with z.open(z.namelist()[0]) as f:
            for r in csv.reader(io.TextIOWrapper(f, 'latin-1'), delimiter=';'):
                w = norm(r[1]).split()
                hit = set()
                for i, t in enumerate(w):
                    for seq, k in IDX.get(t, ()):
                        if tuple(w[i:i+len(seq)]) == seq: hit.add(k)
                if hit: out[r[0]] = (r[1], r[2], r[4], r[5], tuple(hit))
    return out

RZ = None
def init(s):
    global RZ; RZ = s

def industrial(c):
    return c[:2].isdigit() and 10 <= int(c[:2]) <= 33

def est(p):
    out = {}
    with zipfile.ZipFile(p) as z:
        with z.open(z.namelist()[0]) as f:
            for r in csv.reader(io.TextIOWrapper(f, 'latin-1'), delimiter=';'):
                if r[0] not in RZ: continue
                o = out.get(r[0])
                if o is None: o = out[r[0]] = dict(ativos=0, fil=0, ind=0, ufs=C.Counter(), ind_ufs=C.Counter(), ind_cnae=C.Counter(), matriz=None, fant=set())
                ativa = r[5] == '02'
                if ativa:
                    o['ativos'] += 1; o['ufs'][r[19]] += 1
                    if r[3] == '2': o['fil'] += 1
                    if industrial(r[11]): o['ind'] += 1; o['ind_ufs'][r[19]] += 1; o['ind_cnae'][r[11]] += 1
                if r[3] == '1': o['matriz'] = (r[0]+r[1]+r[2], r[4], r[5], r[19], r[20], r[11], r[27].lower(), r[10])
                if r[4] and len(o['fant']) < 6 and ativa: o['fant'].add(r[4])
    return out

if __name__ == '__main__':
    with Pool(4) as pool:
        E = {}
        for d in pool.map(emp, sorted(glob.glob(os.path.join(DIR, 'Empresas*.zip')))): E.update(d)
    print('empresas candidatas', len(E), flush=True)
    with Pool(4, initializer=init, initargs=(set(E),)) as pool:
        S = {}
        for d in pool.map(est, sorted(glob.glob(os.path.join(DIR, 'Estabelecimentos*.zip')))):
            for k, v in d.items():
                o = S.get(k)
                if o is None: S[k] = v; continue
                for c in ('ativos','fil','ind'): o[c] += v[c]
                for c in ('ufs','ind_ufs','ind_cnae'): o[c].update(v[c])
                o['matriz'] = o['matriz'] or v['matriz']; o['fant'] |= v['fant']
    pickle.dump((E, S), open('rfb.pkl', 'wb'))
    print('estabelecimentos ok', len(S))
