"""Lojas próprias × franquia/associação (07/12/2026): para cada rede, conta na Receita (cópia local) os estabelecimentos
ATIVOS de farmácia/perfumaria cujo nome fantasia (ou razão) tem o nome da rede, agrupados pela raiz do CNPJ.
Poucas raízes com quase todas as lojas = lojas próprias; muitas raízes com poucas lojas cada = franquia/associação.
Saída: TSV rede, raiz, nº de estabelecimentos ativos, UFs, exemplo de fantasia (local, fora do git) + resumo na tela.
Uso: python modelo_redes_receita.py <saida.tsv>   (lê AUTOPEL_RECEITA ou a pasta mais nova de C:/dados_receita)"""
import os, re, sys, zipfile, io, glob
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor

PASTA = os.environ.get('AUTOPEL_RECEITA') or sorted(glob.glob('C:/dados_receita/*'))[-1]
# rede -> regex no nome fantasia (maiúsculas, sem acento)
REDES = {
    'Drogal': r'\bDROGAL\b',
    'Nissei': r'\bNISSEI\b',
    'Drogaria Total': r'\b(DROGARIA TOTAL|TOTAL POPULAR|DROGARIAS TOTAL)\b',
    'd1000': r'\b(DROGASMIL|FARMALIFE|DROGARIAS? TAMOIO|DROGARIA ROSARIO|D1000)\b',
    'Venancio': r'\bVENANCIO\b',
    'Farma Ponte': r'\bFARMA ?PONTE\b',
    'Drogao Super': r'\bDROGAO SUPER\b',
    'Drogaria Moderna': r'\bDROGARIA MODERNA\b',
    'Minas Brasil': r'\bMINAS[ -]BRASIL\b',
    'Tapajos': r'\b(FARMACIAS? TAPAJOS|DROGARIAS? TAPAJOS|TAPAJOS FARMA)\b',
    'Redepharma': r'\bREDE ?PHARMA\b',
    'A Nossa Drogaria': r'\bA NOSSA DROGARIA\b',
    'Santa Lucia (ES)': r'\b(SANTA LUCIA DROGARIAS|DROGARIAS? SANTA LUCIA|FARMACIA SANTA LUCIA)\b',
    'Vale Verde': r'\bVALE VERDE\b',
    'Lojas Rede': r'\b(LOJAS REDE|REDE PERFUMARIA)\b',
}
CNAES = ('4771701', '4771702', '4771703', '4772500', '4644301')  # farmácia, perfumaria/cosméticos, atacado de medicamentos
UF_REDE = {'Santa Lucia (ES)': {'ES'}, 'Drogaria Moderna': {'RJ'}, 'A Nossa Drogaria': {'RJ'}, 'Vale Verde': {'PR'},
           'Minas Brasil': {'MG'}, 'Lojas Rede': {'MG'}, 'Redepharma': {'PB', 'RN', 'PE'}, 'Tapajos': {'AM', 'PA', 'RR', 'AP'}}
TR = str.maketrans('ÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇ', 'AAAAAEEEEIIIIOOOOOUUUUC')
RX = {k: re.compile(v) for k, v in REDES.items()}


def varre(arq):
    res = defaultdict(lambda: [0, set(), ''])
    with zipfile.ZipFile(arq) as z:
        with z.open(z.namelist()[0]) as f:
            for lin in io.TextIOWrapper(f, encoding='latin-1'):
                p = lin.split('";"')
                if len(p) < 21 or p[5] != '02' or p[11] not in CNAES:
                    continue
                fan = p[4].upper().translate(TR)
                for rede, rx in RX.items():
                    if rx.search(fan):
                        uf = p[19]
                        if rede in UF_REDE and uf not in UF_REDE[rede]:
                            continue
                        r = res[(rede, p[0].strip('"'))]
                        r[0] += 1; r[1].add(uf); r[2] = r[2] or fan
    return {k: (v[0], sorted(v[1]), v[2]) for k, v in res.items()}


if __name__ == '__main__':
    arqs = sorted(glob.glob(os.path.join(PASTA, 'Estabelecimentos*.zip')))
    tot = defaultdict(lambda: [0, set(), ''])
    with ProcessPoolExecutor(4) as ex:
        for parcial in ex.map(varre, arqs):
            for k, (n, ufs, fan) in parcial.items():
                t = tot[k]; t[0] += n; t[1].update(ufs); t[2] = t[2] or fan
    with open(sys.argv[1], 'w', encoding='utf-8') as f:
        for (rede, raiz), (n, ufs, fan) in sorted(tot.items(), key=lambda x: (x[0][0], -x[1][0])):
            f.write(f'{rede}\t{raiz}\t{n}\t{",".join(sorted(ufs))}\t{fan}\n')
    for rede in REDES:
        itens = sorted([(v[0], k[1]) for k, v in tot.items() if k[0] == rede], reverse=True)
        lojas = sum(n for n, _ in itens)
        top = itens[0][0] if itens else 0
        print(f'{rede:20s} lojas ativas {lojas:5d} | raízes {len(itens):4d} | maior raiz {top:4d} '
              f'({100 * top / lojas if lojas else 0:.0f}%) | 1-loja {sum(1 for n, _ in itens if n == 1)}')
