"""Decisores de uma lista de redes, por nível hierárquico, para gravar numa aba do MAPA (07/12/2026).
Lê o TSV local de candidatos (rede, alvo, nome, link, cargo, fonte; o mesmo do decisores_planilha.py) e grava um TSV com a
grade da aba: uma linha por rede × posição. Cada nível (CEO/sócio, diretor, gerente, coordenador/comprador) tem 3 colunas:
nome, cargo e link do LinkedIn. Quando a rede tem mais de uma pessoa num nível, a rede ganha mais linhas.
O TSV de saída tem nomes: fica fora do git. A gravação no MAPA é feita pelo decisores_grava.ps1.
Uso: python decisores_mapa.py "<cand.tsv>" "<grade.tsv>" ["<redes.tsv>"]
Com o 3º argumento (08/12, complemento pelas redes da Alessandra Dayan VF), a lista de redes vem de um TSV local com
cabeçalho prior | chave | nome | lojas | uf | modelo, e a grade ganha uma 17ª coluna com o modelo (lojas próprias ou
associação/franquia), que o decisores_anexa.ps1 grava na coluna A da aba."""
import sys, csv
sys.path.insert(0, __import__('os').path.dirname(__file__))

ENT, SAI = sys.argv[1:3]
REDES_TSV = sys.argv[3] if len(sys.argv) > 3 else None
REDES = [
    ('P1', 'Drogal', 'Drogal', '400', 'Interior de SP (e MG)'),
    ('P1', 'Nissei', 'Drogarias Nissei', '470', 'PR, SC, SP'),
    ('P1', 'Drogaria Total', 'Drogaria Total', '668', 'A confirmar'),
    ('P1', 'd1000', 'Rede d1000 (Profarma)', '276', 'RJ, DF, Centro-Oeste'),
    ('P1', 'Venâncio', 'Drogaria Venâncio', '150', 'RJ'),
    ('P2', 'Farma Ponte', 'Farma Ponte', '', 'SP'),
    ('P2', 'Drogão Super', 'Drogão Super', '', 'SP'),
    ('P2', 'Drogaria Moderna', 'Drogaria Moderna', '', 'RJ'),
    ('P2', 'Minas Brasil', 'Drogaria Minas Brasil', '', 'MG'),
    ('P2', 'Tapajós', 'Grupo Tapajós', '125', 'AM, PA'),
    ('P2', 'Redepharma', 'Redepharma', '96', 'PB'),
    ('P3', 'A Nossa Drogaria', 'A Nossa Drogaria', '', 'RJ'),
    ('P3', 'Santa Lúcia (ES)', 'Farmácia Santa Lúcia', '', 'ES'),
    ('P3', 'Vale Verde', 'Farmácias Vale Verde', '', 'PR'),
    ('P3', 'Lojas Rede', 'Lojas REDE', '70', 'A confirmar'),
]
MODELO = {}
if REDES_TSV:
    tab = list(csv.DictReader(open(REDES_TSV, encoding='utf-8'), delimiter='\t'))
    REDES = [(t['prior'], t['chave'], t['nome'], t['lojas'], t['uf']) for t in tab]
    MODELO = {t['chave']: t.get('modelo', '') for t in tab}
NIVEIS = ['CEO / SÓCIO', 'DIRETORIA', 'GERÊNCIA', 'COORDENAÇÃO / COMPRADOR']


def nivel(alvo):
    a = alvo.lower()
    if a.startswith(('ceo', 'sócio', 'presidente')):
        return 0
    if a.startswith(('diretor', 'head')):
        return 1
    if a.startswith(('gerente', 'gestor')):
        return 2
    return 3


def peso(r):
    """Ordem dentro do nível: compras/supply primeiro, depois comercial, depois o resto."""
    t = (r['alvo'] + ' ' + r['cargo']).lower()
    if any(k in t for k in ('compra', 'supply', 'suprimento', 'abastecimento', 'logística')):
        return 0
    if 'comercial' in t:
        return 1
    return 2


def nota(r):
    f = r['fonte'].lower()
    if 'conferido' in f:
        n = ''
    elif 'na conta' in f:
        n = ''
    elif f.startswith('notícia'):
        n = ' [notícia; conferir]'
    else:
        n = ' [conferir]'
    if f.startswith('mapa'):
        n += ' [já no MAPA]'
    return n


linhas = [r for r in csv.DictReader(open(ENT, encoding='utf-8'), delimiter='\t') if r['rede'] != 'rede']
por = {}
for r in linhas:
    por.setdefault(r['rede'], [[], [], [], []])[nivel(r['alvo'])].append(r)

saida = []
for prior, chave, nome, lojas, uf in REDES:
    niv = por.get(chave, [[], [], [], []])
    for lst in niv:
        lst.sort(key=peso)
    n = max(1, max(len(l) for l in niv))
    for i in range(n):
        lin = [prior, nome, lojas, uf]
        for lst in niv:
            if i < len(lst):
                r = lst[i]
                link = r['link'].strip()
                lin += [r['nome'], r['cargo'] + nota(r), link if link.startswith('http') else 'perfil não achado']
            else:
                lin += ['', '', '']
        if REDES_TSV:
            lin.append(MODELO.get(chave, ''))
        saida.append(lin)

with open(SAI, 'w', encoding='utf-8', newline='') as f:
    w = csv.writer(f, delimiter='\t', lineterminator='\n')
    w.writerows(saida)
print('linhas', len(saida), '| pessoas', len(linhas),
      '| por nível', [sum(len(por.get(c, [[]] * 4)[k]) for c in por) for k in range(4)])
