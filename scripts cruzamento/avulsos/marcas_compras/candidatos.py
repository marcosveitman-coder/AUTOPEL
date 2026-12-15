"""Lista as empresas candidatas de cada marca, da maior compra para a menor."""
import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import sys, json, pickle
import mapa
import busca_rfb as b1

E, S = pickle.load(open('rfb.pkl', 'rb'))
try:
    E2, S2, F = pickle.load(open('rfb2.pkl', 'rb'))
    import extras
    E = {**E, **E2}
    S = {**S, **S2}
except FileNotFoundError:
    E2, F, extras = {}, [], None

try:
    E3, S3 = pickle.load(open('rfb3.pkl', 'rb'))
    E = {**E, **E3}
    S = {**S, **S3}
except FileNotFoundError:
    pass

m = json.load(open('marcas.json', encoding='utf-8'))
M = m if isinstance(m, dict) else {x['marca']: x for x in m}
mp = mapa.carrega()


def chaves(marca):
    k = list(mp[marca]['chaves'])
    if extras:
        k += extras.RAZOES.get(marca, [])
    return k


por_chave = {}
for r, v in E.items():
    for k in v[4]:
        por_chave.setdefault(k, []).append(r)

forn = {}
for marca, v in M.items():
    forn[marca] = [b1.norm(str(f[0] if isinstance(f, (list, tuple)) else f)) for f in (v.get('forn') or [])]


def bate_forn(marca, razao):
    n = b1.norm(razao)[:28]
    return any(f and (f.startswith(n[:22]) or n.startswith(f[:22])) for f in forn[marca])


def cand(marca):
    out = {}
    for k in chaves(marca):
        for r in por_chave.get(k, []):
            s = S.get(r)
            if not s or not s['ativos'] or not s['matriz']:
                continue
            e = E[r]
            mt = s['matriz']
            try:
                cap = float(e[2].replace(',', '.'))
            except ValueError:
                cap = 0.0
            ramo = mt[5][:2]
            nota = 0
            if bate_forn(marca, e[0]):
                nota += 100
            if mt[2] == '02':
                nota += 20
            if s['ind']:
                nota += 15
            if ramo.isdigit() and 10 <= int(ramo) <= 33:
                nota += 10
            elif ramo == '46':
                nota += 5
            nota += min(len(str(int(cap))), 12) * 2 + min(s['ativos'], 20)
            out[r] = (nota, r, e[0], cap, mt, s)
    return sorted(out.values(), key=lambda x: -x[0])


if __name__ == '__main__':
    ordem = sorted(M, key=lambda k: -M[k]['media'])
    if _os.environ.get('SO_FALTA'):
        import escolhas
        _e = escolhas.carrega()
        ordem = [k for k in ordem if k not in _e]
    ini, fim = int(sys.argv[1]), int(sys.argv[2])
    n = int(sys.argv[3]) if len(sys.argv) > 3 else 3
    for i, marca in enumerate(ordem[ini:fim], ini + 1):
        cs = cand(marca)
        print(f'#{i} {marca} ({int(M[marca]["media"])}) [{len(cs)}]' + (' GRUPO/NAO' if mp[marca]['grupo'] else ''))
        for nota, r, razao, cap, mt, s in cs[:n]:
            ufs = ','.join(f'{u}{q}' for u, q in s['ufs'].most_common(4))
            mail = mt[6].split('@')[-1] if '@' in mt[6] else ''
            print(f'   {"F" if bate_forn(marca, razao) else " "} {r} {razao[:44]} | {mt[3]} {mt[5]} sit{mt[2]} | cap {cap/1e6:.1f}M | est {s["ativos"]} ind {s["ind"]} {ufs} | {mt[1][:20]} | {mail[:22]}')
    if F and len(sys.argv) > 4:
        for x in F:
            print('FANT', x[0], x[1], x[3], x[4], x[6], x[7][:30])
