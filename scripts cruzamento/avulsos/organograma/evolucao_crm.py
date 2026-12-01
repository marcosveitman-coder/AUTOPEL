"""Evolução 2026 por vendedor (01/12/2026) — parte do CRM: leads (no e fora do segmento), ligações e comentários (observações).
O CRM não guarda o histórico por mês (a "Visão do gestor" só mostra o mês corrente e a exportação de leads não tem data), então
este script grava a FOTO DO MÊS CORRENTE na coluna do mês; os meses anteriores ficam em branco. Rodar todo mês para formar o
histórico (o valor de cada mês fica guardado em dados/evolucao_crm.json, local).
Entradas:
  - exportação de leads do CRM ("leads-AAAA-MM-DD-*.xlsx": Lead, CNPJ, Vendedor, Estado, Segmento, ...);
  - TSV da Visão do gestor (código do vendedor, nome, ligações no mês, observações no mês), tirado da página do CRM;
  - equipe.json e detalhe_vendedores.json (pessoas, segmentos, nomes no TOTVS) e o Ultimo faturamento (código -> nome).
Lead no segmento = segmento do lead (traduzido para a chave do CRM) entre os segmentos da pessoa; lead sem segmento = fora.
Supervisor = soma da equipe; TOTAL = soma das duas equipes.
Uso (na pasta dados): AUTOPEL_ULTFAT_CSV=<CSV> python ../evolucao_crm.py "<leads.xlsx>" "<visao_gestor.tsv>" AAAA-MM "<saida.tsv>" """
import sys, os, re, csv, json, unicodedata, collections as C
import openpyxl

LEADS, VG, MES, SAI = sys.argv[1:5]
N = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9]', ' ', unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper())).strip()
SEG = {'REDES DE LOJAS': 'REDE DE LOJAS', 'SUPERMERCADOS': 'SUPERMERCADISTA', 'FARMACIAS DROGARIAS': 'DROGARIAS',
       'POSTOS DE COMBUSTIVEIS LOJAS DE CONVENIENCIA': 'POSTOS E CONVENIENCIAS', 'RESTAURANTES': 'ALIMENTACAO',
       'HOME CENTERS': 'CONSTRUCAO', 'SOLUCOES E REVENDEDORES': 'REVENDA'}
EQ = json.load(open('equipe.json', encoding='utf8'))['pessoas']
DV = json.load(open('detalhe_vendedores.json', encoding='utf8'))
# código do vendedor -> nome no TOTVS
f = open(os.environ['AUTOPEL_ULTFAT_CSV'], encoding='utf-8-sig', errors='replace'); next(f)
r = csv.reader(f, delimiter=';'); h = [x.strip() for x in next(r)]
iN = [i for i, v in enumerate(h) if v == 'Nome']; iv = h.index('Codigo')
vnome = {}
for x in r:
    if len(x) > iN[1]: vnome[x[iv].strip()] = x[iN[1]].strip()
# quem é cada vendedor do CRM: pelo nome do CRM (equipe.json) ou pelo código -> nome no TOTVS
pessoa_de = {}
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') != 'VEND': continue
    pessoa_de[N(p['nome'])] = p
    for t in DV[p['id']].get('totvs', []): pessoa_de[N(t)] = p


CRMCOD = {}  # nome do vendedor no CRM -> código (dados/crm_vendedores.tsv, tirado da Visão do gestor)
if os.path.exists('crm_vendedores.tsv'):
    for l in open('crm_vendedores.tsv', encoding='utf-8'):
        c = l.rstrip('\n').split('\t')
        if len(c) >= 2: CRMCOD[N(c[1])] = c[0]


def quem(v):
    v = str(v or '').strip()
    v = CRMCOD.get(N(v), v)
    return pessoa_de.get(N(vnome.get(v, v))) or pessoa_de.get(N(v))


res = C.defaultdict(C.Counter)
sem = C.Counter()
rows = list(openpyxl.load_workbook(LEADS, read_only=True).active.iter_rows(values_only=True))
hh = [str(x or '').strip() for x in rows[0]]
iV, iS = hh.index('Vendedor'), hh.index('Segmento')
for x in rows[1:]:
    p = quem(x[iV])
    if not p: sem[str(x[iV])[:30]] += 1; continue
    s = N(x[iS]); s = SEG.get(s, s)
    segs = {N(z.lstrip('*')) for z in p['segmentos']}
    res[p['id']]['LEADS NO' if s and s in segs else 'LEADS FORA'] += 1
for l in open(VG, encoding='utf-8'):
    c = l.rstrip('\n').split('\t')
    if len(c) < 4: continue
    p = quem(c[0]) or quem(c[1])
    if not p: sem['(visão) ' + c[1]] += 1; continue
    res[p['id']]['LIGACOES'] += int(c[2]); res[p['id']]['OBS'] += int(c[3])
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') == 'EQUIPE':
        for q in EQ:
            if q['sup'] == p['id']: res[p['id']].update(res.get(q['id'], C.Counter()))
        res['TT'].update(res[p['id']])
# histórico local por mês
hist_arq = 'evolucao_crm.json'
hist = json.load(open(hist_arq, encoding='utf8')) if os.path.exists(hist_arq) else {}
hist[MES] = {k: dict(v) for k, v in res.items()}
json.dump(hist, open(hist_arq, 'w', encoding='utf8'), ensure_ascii=False, indent=1)
INDIC = [('LEADS NO', 'Leads – no segmento'), ('LEADS FORA', 'Leads – fora do segmento'), ('LIGACOES', 'Ligações'),
         ('OBS', 'Comentários (observações)')]
with open(SAI, 'w', encoding='utf-8') as f:
    for p in EQ:
        if p['id'] != 'TT' and DV.get(p['id'], {}).get('escopo') not in ('VEND', 'EQUIPE'): continue
        sup = next((q['nome'] for q in EQ if q['id'] == p['sup']), '')
        for k, rot in INDIC:
            vals = []
            for m in range(1, 13):
                mm = f'2026-{m:02d}'
                vals.append(str(hist[mm].get(p['id'], {}).get(k, 0)) if mm in hist else '')
            f.write('\t'.join([p['id'], p['nome'], p['perfil'], sup, rot] + vals) + '\n')
print('leads/visão sem pessoa do organograma:', sum(sem.values()), sem.most_common(8))
print({k: dict(res[k]) for k in ['TT', 'SANDRA', 'AMERICO']})
