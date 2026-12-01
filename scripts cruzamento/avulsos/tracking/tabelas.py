"""TRACKING do MAPA (01/12/2026) — passo 2: as três bases do painel (TSV, uma por aba de dados).
  - VENDAS: ano, mês, semana (2026), cliente (código), família, valor e pedidos + os atributos do cliente (para as segmentações);
  - CLIENTES: um por código de cliente do TOTVS: status de hoje (como o CRM: ativo <= 290 dias, perdendo <= 365, a trabalhar),
    no/fora do segmento (Aderência do CRM), venda no período comparável de 2025 e 2026, movimento (novo, recuperado, mantido,
    perdido, sem compra) e se veio de lead do CRM;
  - LEADS: a exportação de leads do CRM: vendedor, segmento, se já está cadastrado no TOTVS (CNPJ), se comprou em 2026, mês da
    1ª compra e valor.
Vendedor e supervisor: o da carteira do cadastro (Clientes - SQL), com o nome do organograma quando a pessoa está nele.
Período comparável: de 1º/jan até a última data com faturamento (a mesma no ano anterior).
Uso (na pasta organograma/dados): python ../../tracking/tabelas.py "<vendas.pkl>" "<pasta CSV do TOTVS>" "<carteira CRM.xlsx>"
       "<leads CRM.xlsx>" "<pasta de saída>" AAAA-MM-DD(hoje) """
import sys, os, re, csv, glob, json, pickle, unicodedata, datetime as dt, collections as C
import openpyxl

VPK, CSVD, CART, LEADS, OUT, HOJE = sys.argv[1:7]
HOJE = dt.date.fromisoformat(HOJE)
csv.field_size_limit(10 ** 8)
N = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9]', ' ', unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper())).strip()
dig = lambda s: re.sub(r'\D', '', str(s or ''))
REG = {'N': ['AC', 'AM', 'AP', 'PA', 'RO', 'RR', 'TO'], 'NE': ['AL', 'BA', 'CE', 'MA', 'PB', 'PE', 'PI', 'RN', 'SE'],
       'CO': ['DF', 'GO', 'MS', 'MT'], 'SE': ['ES', 'MG', 'RJ', 'SP'], 'S': ['PR', 'RS', 'SC']}
NREG = {'N': 'NORTE', 'NE': 'NORDESTE', 'CO': 'CENTRO-OESTE', 'SE': 'SUDESTE', 'S': 'SUL'}
REGIAO = {uf: NREG[r] for r, ufs in REG.items() for uf in ufs}
MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ']
NAO_PESSOA = ('INATIVOS', 'CLIENTE SEM COMPRA', 'AUTOPEL - VENDA ENCERRADA')


def ler(p):
    f = open(p, encoding='utf-8-sig', errors='replace'); next(f)
    r = csv.reader(f, delimiter=';'); h = [x.strip() for x in next(r)]
    return h, r


def data(s):
    s = (s or '').strip()[:10]
    try: return dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
    except Exception: return None


V = pickle.load(open(VPK, 'rb')); agg, ATE = V['agg'], V['ate']
ATE25 = ATE.replace(year=2025)
# ---- cadastro e último faturamento
h, r = ler(os.path.join(CSVD, 'Ultimo faturamento - SQL.csv'))
iD = [i for i, v in enumerate(h) if v == 'Descricao']; iN = [i for i, v in enumerate(h) if v == 'Nome']
ixu = {k: h.index(k) for k in ['COD_CLIENT', 'LOJA', 'DT_FAT', 'Codigo', 'Nome Reduzid', 'FANT_SUPER', 'FANT_DIR', 'Segmento 1']}
vend_nome, vend_sup, seg_desc, ult = {}, {}, {}, {}
for x in r:
    if len(x) < len(h) - 1: continue
    k = (x[ixu['COD_CLIENT']].strip(), x[ixu['LOJA']].strip())
    vend_nome[x[ixu['Codigo']].strip()] = x[iN[1]].strip()
    vend_sup[x[ixu['Codigo']].strip()] = x[ixu['FANT_SUPER']].strip()
    seg_desc[x[ixu['Segmento 1']].strip()] = x[iD[1]].strip()
    d = data(x[ixu['DT_FAT']])
    if d: ult[k] = d
h, r = ler(os.path.join(CSVD, 'Clientes - SQL.csv'))
ix = {k: h.index(k) for k in ['Codigo', 'Loja', 'Nome', 'N Fantasia', 'CNPJ/CPF', 'Vendedor', 'Estado', 'Segmento 1']}
lojas = C.defaultdict(list)
for x in r:
    if len(x) < len(h) - 1: continue
    lojas[x[ix['Codigo']].strip()].append(dict(loja=x[ix['Loja']].strip(), nome=x[ix['Nome']].strip(), cnpj=dig(x[ix['CNPJ/CPF']]),
                                               fant=x[ix['N Fantasia']].strip(),
                                               vend=x[ix['Vendedor']].strip(), uf=x[ix['Estado']].strip(),
                                               seg=seg_desc.get(x[ix['Segmento 1']].strip(), '')))
# ---- organograma: nome TOTVS -> pessoa e supervisor
EQ = json.load(open('equipe.json', encoding='utf8'))['pessoas']
DV = json.load(open('detalhe_vendedores.json', encoding='utf8'))
nome_p = {p['id']: p['nome'] for p in EQ}
pessoa = {}
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') == 'VEND':
        for t in DV[p['id']].get('totvs', []): pessoa[N(t)] = (p['nome'], nome_p.get(p['sup'], ''))
# ---- aderência do CRM por CNPJ
ADER = {}
rows = list(openpyxl.load_workbook(CART, read_only=True, data_only=True).active.iter_rows(values_only=True))
hh = [str(v or '').strip() for v in rows[0]]
for rr in rows[1:]:
    cn = dig(rr[hh.index('CNPJ')])
    a = str(rr[hh.index('Aderência')] or '').strip()
    if cn: ADER[cn] = {'No segmento': 'NO SEGMENTO', 'Fora do segmento': 'FORA DO SEGMENTO'}.get(a, 'SEM SEGMENTO DEFINIDO')
# ---- compras antes de 2025 (para separar cliente novo de recuperado): agregados das bases por razão + UF
antes = set()
for p in glob.glob(os.path.join(os.environ['TEMP'], 'cruzamento_supermercados', 'agg', '*.pkl')):
    if re.search(r'fat 202[56]', os.path.basename(p)): continue
    for (nome, uf) in pickle.load(open(p, 'rb'))['cli']: antes.add((N(nome), uf))
# ---- atributos por código de cliente
cli = {}
for cod, ls in lojas.items():
    l0 = next((l for l in ls if l['loja'] == '0001'), ls[0])
    vn = vend_nome.get(l0['vend'], l0['vend'])
    pe = pessoa.get(N(vn))
    datas = [ult[(cod, l['loja'])] for l in ls if (cod, l['loja']) in ult]
    last = max(datas) if datas else None
    dias = (HOJE - last).days if last else None
    st = 'ATIVO' if dias is not None and dias <= 290 else ('PERDENDO' if dias is not None and dias <= 365 else 'A TRABALHAR')
    ad = C.Counter(ADER.get(l['cnpj'], 'SEM SEGMENTO DEFINIDO') for l in ls).most_common(1)[0][0]
    cli[cod] = dict(nome=l0['nome'], raiz=l0['cnpj'][:8] if len(l0['cnpj']) == 14 else l0['cnpj'], uf=l0['uf'],
                    reg=REGIAO.get(l0['uf'], 'EXTERIOR/SEM UF'), seg=l0['seg'] or 'SEM SEGMENTO',
                    vend=pe[0] if pe else vn, sup=pe[1] if pe else vend_sup.get(l0['vend'], ''), org='SIM' if pe else 'NÃO',
                    st=st, ader=ad, last=last, dias=dias, antes=any((N(l['nome']), l['uf']) in antes for l in ls), lead='NÃO')
# ---- leads do CRM
rows = list(openpyxl.load_workbook(LEADS, read_only=True).active.iter_rows(values_only=True))
hl = [str(v or '').strip() for v in rows[0]]
por_cnpj, por_raiz = {}, {}
for cod, ls in lojas.items():
    for l in ls:
        if len(l['cnpj']) == 14: por_cnpj.setdefault(l['cnpj'], cod); por_raiz.setdefault(l['cnpj'][:8], cod)
CRMCOD = {}
if os.path.exists('crm_vendedores.tsv'):
    for l in open('crm_vendedores.tsv', encoding='utf-8'):
        c = l.rstrip('\n').split('\t')
        if len(c) >= 2: CRMCOD[N(c[1])] = c[0]
SUFX = r'\b(LTDA|ME|EPP|EIRELI|S A|SA|SS|LIMITADA|MEI|CIA)\b'
nucleo = lambda t: re.sub(r'\s+', ' ', re.sub(SUFX, ' ', N(t))).strip()
por_nome = C.defaultdict(set)  # (núcleo do nome, UF) -> códigos de cliente (razão social e nome fantasia)
for cod, ls in lojas.items():
    for l in ls:
        for t in (l['nome'], l['fant']):
            nn = nucleo(t)
            if nn: por_nome[(nn, l['uf'])].add(cod)
leads = []
for x in rows[1:]:
    cn = dig(x[hl.index('CNPJ')])
    cod = por_cnpj.get(cn) or (por_raiz.get(cn[:8]) if len(cn) == 14 else None)
    v = str(x[hl.index('Vendedor')] or '').strip()
    vc = CRMCOD.get(N(v), v)
    vn = vend_nome.get(vc, v)
    pe = pessoa.get(N(vn))
    como = 'CNPJ' if cod else ''
    if not cod:  # sem CNPJ (ou CNPJ fora do cadastro): nome igual ao razão social ou fantasia, mesma UF, um só código
        bruto = N(x[hl.index('Lead')])
        nn = nucleo(bruto); uf = str(x[hl.index('Estado')] or '').strip()
        # nome genérico ("ARCO IRIS", "CASA GRANDE") pega outra empresa: só com razão social completa ou 3+ palavras
        razao = re.search(SUFX, bruto) is not None
        if nn and uf and (razao or len(nn.split()) >= 3):
            cands = por_nome.get((nn, uf), set())
            if len(cands) == 1: cod = next(iter(cands)); como = 'NOME + UF (conferir)'
    if re.fullmatch(r'\d{6}', vn or ''): vn = f'CÓDIGO {vn} (sem nome no TOTVS/CRM)'
    leads.append(dict(lead=str(x[hl.index('Lead')] or '').strip(), cnpj=cn, cod=cod, como=como or 'NÃO LIGOU', vend=pe[0] if pe else (vn or 'SEM VENDEDOR'),
                      sup=pe[1] if pe else '', org='SIM' if pe else 'NÃO', seg=str(x[hl.index('Segmento')] or 'SEM SEGMENTO').strip(),
                      uf=str(x[hl.index('Estado')] or '').strip(), origem=str(x[hl.index('Origem')] or '').strip()))
    if cod: cli[cod]['lead'] = 'SIM'
# ---- vendas por código no período comparável, 1ª compra de 2026, pedidos sem repetir entre famílias
def comparavel(a, m):
    lim = ATE if a == 2026 else ATE25
    return m < lim.month or (m == lim.month)  # mês do limite entra inteiro (os dados vão até o fim dele ou até hoje)


v25, v26, prim26 = C.Counter(), C.Counter(), {}
ped_chave = C.defaultdict(set)
for (a, m, s, cod, fam), (v, peds, vns) in agg.items():
    if comparavel(a, m):
        (v26 if a == 2026 else v25)[cod] += v
    if a == 2026 and v > 0: prim26[cod] = min(prim26.get(cod, 99), m)
    ped_chave[(a, m, s, cod)] |= peds
for cod, c in cli.items():
    c['v25'], c['v26'] = v25.get(cod, 0.0), v26.get(cod, 0.0)
    if c['v26'] > 0 and c['v25'] > 0: c['mov'] = 'MANTIDO'
    elif c['v26'] > 0: c['mov'] = 'RECUPERADO' if c['antes'] else 'NOVO'
    elif c['v25'] > 0: c['mov'] = 'PERDIDO'
    else: c['mov'] = 'SEM COMPRA NOS 2 ANOS'
# semanas de 2026: rótulo e as últimas 10 com dados
segunda = lambda s: dt.date.fromisocalendar(2026, s, 1)
sem_ult = sorted({s for (a, m, s, cod, fam) in agg if a == 2026 and s})
ult10 = set(sem_ult[-10:]) if ATE.weekday() == 6 else set(sem_ult[-11:-1])  # semana corrente incompleta fica fora
rot_sem = lambda s: f"S{s:02d} ({segunda(s).strftime('%d/%m')} a {(segunda(s) + dt.timedelta(days=6)).strftime('%d/%m')})"
os.makedirs(OUT, exist_ok=True)
fmt = lambda v: f'{v:.2f}'
with open(os.path.join(OUT, 'vendas.tsv'), 'w', encoding='utf-8') as f:
    f.write('\t'.join(['ANO', 'MÊS', 'MÊS/ANO', 'PERÍODO COMPARÁVEL', 'SEMANA 2026', 'ÚLTIMAS 10 SEMANAS', 'CÓD. CLIENTE', 'CLIENTE',
                       'SEGMENTO', 'REGIÃO', 'UF', 'FAMÍLIA', 'VENDEDOR (CARTEIRA)', 'SUPERVISOR', 'NO ORGANOGRAMA', 'STATUS CLIENTE',
                       'ADERÊNCIA', 'MOVIMENTO 2025→2026', 'VEIO DE LEAD CRM', 'VALOR (R$)', 'PEDIDOS', 'VENDEDOR DA NOTA']) + '\n')
    # pedidos: na família de maior valor do cliente naquela semana/mês
    maior = {}
    for (a, m, s, cod, fam), (v, peds, vns) in agg.items():
        k = (a, m, s, cod)
        if k not in maior or v > agg[maior[k]][0]: maior[k] = (a, m, s, cod, fam)
    escolhidos = set(maior.values())
    n = 0
    for k, (v, peds, vns) in agg.items():
        a, m, s, cod, fam = k
        vnota = (max(vns.items(), key=lambda z: z[1])[0] if vns else '') or 'SEM VENDEDOR'
        c = cli.get(cod) or dict(nome='(sem cadastro)', seg='SEM SEGMENTO', reg='EXTERIOR/SEM UF', uf='', vend='SEM CADASTRO', sup='',
                                 org='NÃO', st='A TRABALHAR', ader='SEM SEGMENTO DEFINIDO', mov='', lead='NÃO')
        npd = len(ped_chave[(a, m, s, cod)]) if k in escolhidos else 0
        f.write('\t'.join([str(a), str(m), f'{m:02d}-{MESES[m - 1]}', 'SIM' if comparavel(a, m) else 'NÃO',
                           rot_sem(s) if s else '', 'SIM' if s in ult10 else 'NÃO', cod, f"{c['nome']} ({cod})", c['seg'], c['reg'],
                           c['uf'], fam, c['vend'], c['sup'], c['org'], c['st'], c['ader'], c['mov'], c['lead'], fmt(v), str(npd), vnota]) + '\n')
        n += 1
with open(os.path.join(OUT, 'clientes.tsv'), 'w', encoding='utf-8') as f:
    f.write('\t'.join(['CÓD. CLIENTE', 'CLIENTE', 'CNPJ (RAIZ)', 'SEGMENTO', 'REGIÃO', 'UF', 'VENDEDOR (CARTEIRA)', 'SUPERVISOR',
                       'NO ORGANOGRAMA', 'STATUS CLIENTE', 'ADERÊNCIA', 'ÚLTIMA COMPRA', 'DIAS SEM COMPRAR', 'VENDA 2025 (PERÍODO)',
                       'VENDA 2026 (PERÍODO)', 'MOVIMENTO 2025→2026', 'VEIO DE LEAD CRM', 'CLIENTES']) + '\n')
    for cod, c in sorted(cli.items()):
        f.write('\t'.join([cod, f"{c['nome']} ({cod})", c['raiz'], c['seg'], c['reg'], c['uf'], c['vend'], c['sup'], c['org'], c['st'],
                           c['ader'], c['last'].isoformat() if c['last'] else '', str(c['dias']) if c['dias'] is not None else '',
                           fmt(c['v25']), fmt(c['v26']), c['mov'], c['lead'], '1']) + '\n')
with open(os.path.join(OUT, 'leads.tsv'), 'w', encoding='utf-8') as f:
    f.write('\t'.join(['LEAD', 'CNPJ', 'VENDEDOR (CRM)', 'SUPERVISOR', 'NO ORGANOGRAMA', 'SEGMENTO DO LEAD', 'UF', 'REGIÃO', 'ORIGEM',
                       'CADASTRADO NO TOTVS', 'COMO LIGOU AO TOTVS', 'CÓD. CLIENTE', 'COMPROU EM 2026', 'MÊS DA 1ª COMPRA 2026',
                       'VENDA 2026 (PERÍODO)', 'STATUS CLIENTE', 'LEADS']) + '\n')
    for l in leads:
        c = cli.get(l['cod']) if l['cod'] else None
        m1 = prim26.get(l['cod']) if l['cod'] else None
        f.write('\t'.join([l['lead'], l['cnpj'], l['vend'], l['sup'], l['org'], l['seg'], l['uf'], REGIAO.get(l['uf'], ''), l['origem'],
                           'SIM' if c else 'NÃO', l['como'], l['cod'] or '', 'SIM' if m1 else 'NÃO',
                           f'{m1:02d}-{MESES[m1 - 1]}' if m1 else '', fmt(c['v26']) if c else '0.00', c['st'] if c else 'NÃO É CLIENTE',
                           '1']) + '\n')
# ---- CRM: ligações e comentários por vendedor e mês (histórico do evolucao_crm.py; começa em dez/2026)
hist = json.load(open('evolucao_crm.json', encoding='utf8')) if os.path.exists('evolucao_crm.json') else {}
ncrm = 0
with open(os.path.join(OUT, 'crm.tsv'), 'w', encoding='utf-8') as f:
    f.write('\t'.join(['MÊS/ANO', 'VENDEDOR', 'SUPERVISOR', 'PERFIL', 'LIGAÇÕES', 'COMENTÁRIOS (OBSERVAÇÕES)', 'LEADS NO SEGMENTO',
                       'LEADS FORA DO SEGMENTO']) + '\n')
    for mm, porp in sorted(hist.items()):
        a, m = int(mm[:4]), int(mm[5:7])
        for p in EQ:
            if DV.get(p['id'], {}).get('escopo') != 'VEND': continue
            d = porp.get(p['id'], {})
            f.write('\t'.join([f'{m:02d}-{MESES[m - 1]}/{a}', p['nome'], nome_p.get(p['sup'], ''), p['perfil'], str(d.get('LIGACOES', 0)),
                               str(d.get('OBS', 0)), str(d.get('LEADS NO', 0)), str(d.get('LEADS FORA', 0))]) + '\n')
            ncrm += 1
print('crm', ncrm, 'linhas, meses', sorted(hist), '| leads ligados ao TOTVS', C.Counter(l['como'] for l in leads))
print('vendas', n, '| clientes', len(cli), '| leads', len(leads), '| dados até', ATE, '| últimas 10 semanas', sorted(ult10))
print('movimento', C.Counter(c['mov'] for c in cli.values()))
print('total 2026 período', round(sum(v26.values())), '| 2025 período', round(sum(v25.values())))
