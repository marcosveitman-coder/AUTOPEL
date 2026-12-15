"""Consulta a busca já feita: python q.py TEXTO [TEXTO...]  (razão contém o texto) ou r:RAIZ."""
import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import sys, pickle
import busca_rfb as b1

E, S = pickle.load(open('rfb.pkl', 'rb'))
try:
    E2, S2, F = pickle.load(open('rfb2.pkl', 'rb'))
    E.update(E2)
    S.update(S2)
except FileNotFoundError:
    pass
try:
    E3, S3 = pickle.load(open('rfb3.pkl', 'rb'))
    E.update(E3)
    S.update(S3)
except FileNotFoundError:
    pass


def mostra(r):
    e, s = E[r], S.get(r)
    if not s:
        print(f'   {r} {e[0][:60]} | sem estabelecimento')
        return
    mt = s['matriz'] or ('', '', '', '', '', '', '', '')
    cap = e[2].split(',')[0]
    ufs = ','.join(f'{u}{q}' for u, q in s['ufs'].most_common(6))
    mail = mt[6].split('@')[-1] if '@' in mt[6] else ''
    print(f'   {r} {e[0][:60]} | {mt[0]} {mt[3]} {mt[5]} sit{mt[2]} | cap {cap} | est {s["ativos"]} ind {s["ind"]} {ufs} | {mt[1][:25]} | {mail[:25]}')


if __name__ == '__main__':
    for t in sys.argv[1:]:
        print('==', t)
        if t.startswith('r:'):
            mostra(t[2:]) if t[2:] in E else print('   fora da busca')
            continue
        alvo = b1.norm(t)
        achou = [r for r, v in E.items() if (' ' + alvo + ' ') in (' ' + b1.norm(v[0]) + ' ')]
        achou.sort(key=lambda r: -(S.get(r, {}).get('ativos', 0)))
        for r in achou[:12]:
            mostra(r)
        print('   total', len(achou))
