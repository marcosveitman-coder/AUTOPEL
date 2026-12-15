"""Terceira busca: razões sociais dos fornecedores e raízes conhecidas que faltaram."""
import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import os, glob, zipfile, io, csv, re, pickle
from multiprocessing import Pool
import busca_rfb as b1
import busca_rfb2 as b2

CHAVES = ['CHIES PRODUTOS', 'MOINHOS UNIDOS', 'FLORA INDUSTRIAL', 'CAEBI TEXTIL', 'PLASTICOS DAC',
          'GRUPO MULTI', 'CULLIGAN', 'TALGE', 'SWEDISH MATCH DO BRASIL', 'ELGIN', 'FK GRUPO',
          'SDB COMERCIAL', 'IMPAR ESTAMPARIA', 'SF COMERCIO DE PAPEIS', 'PIRATININGA']
import extras
RAIZES = set(getattr(extras, 'RAIZES', []))
RE = re.compile(r'\b(?:' + '|'.join(CHAVES) + r')\b')

def emp(p):
    out = {}
    for ln in b2.linhas(p):
        if not (RE.search(ln) or ln[1:9] in RAIZES):
            continue
        r = b2.campos(ln)
        hit = tuple(set(RE.findall(b1.norm(r[1]))))
        if hit or r[0] in RAIZES:
            out[r[0]] = (r[1], r[2], r[4], r[5], hit)
    return out

if __name__ == '__main__':
    with Pool(4) as pool:
        E = {}
        for d in pool.map(emp, sorted(glob.glob(os.path.join(b1.DIR, 'Empresas*.zip')))):
            E.update(d)
    print('empresas', len(E), flush=True)
    with Pool(4, initializer=b2.init, initargs=(set(E),)) as pool:
        S = {}
        for res in pool.map(b2.est, sorted(glob.glob(os.path.join(b1.DIR, 'Estabelecimentos*.zip')))):
            d = res[0] if isinstance(res, tuple) else res
            for k, v in d.items():
                o = S.get(k)
                if o is None:
                    S[k] = v; continue
                for c in ('ativos', 'fil', 'ind'): o[c] += v[c]
                for c in ('ufs', 'ind_ufs', 'ind_cnae'): o[c].update(v[c])
                o['matriz'] = o['matriz'] or v['matriz']; o['fant'] |= v['fant']
    pickle.dump((E, S), open('rfb3.pkl', 'wb'))
    print('estabelecimentos ok', len(S), flush=True)
