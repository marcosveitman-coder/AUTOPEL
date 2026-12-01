"""Evolução 2026 por vendedor, mês a mês (01/12/2026) — parte do TOTVS. Gera um TSV para a aba "evolução 2026" do MAPA.
Carteira (como o CRM e o organograma): um cliente por vendedor + código de cliente; o vendedor é o do cadastro de hoje
(Clientes - SQL, coluna Vendedor), traduzido pelo nome do Ultimo faturamento. Status do código = a compra mais recente das
suas lojas até o fim de cada mês: ATIVO <= 290 dias, PERDENDO <= 365, A TRABALHAR depois disso ou sem compra.
No segmento = segmento do cliente (descrição do Ultimo faturamento) entre os segmentos da pessoa (equipe.json); a loja mais
frequente do código decide. Vendas (R$) = itens faturados (nota fiscal, valor > 0) pela data de faturamento; pedidos = nº de
pedidos distintos pela data de emissão; os dois dos clientes da carteira da pessoa (a nota sai quase toda no nome do diretor).
Datas de compra: Pedidos emitidos (nov/2025 em diante), Ultimo faturamento (DT_FAT) e, antes de nov/2025, a última compra de
cada cliente nas bases de faturamento (agregados por razão social + UF em %TEMP%\\cruzamento_supermercados\\agg).
Supervisor = soma da equipe; TOTAL = soma das duas equipes. A carteira é a de hoje para todos os meses (o TOTVS não guarda a
carteira de cada mês). Leads, ligações e comentários vêm do CRM (outro script).
Uso (na pasta dados): python ../evolucao_2026.py "<pasta RELATORIOS TOTVS>" "<saida.tsv>" AAAA-MM-DD(hoje) """
import sys, os, re, csv, glob, json, pickle, unicodedata, datetime as dt, collections as C

B, SAI, HOJE = sys.argv[1], sys.argv[2], dt.date.fromisoformat(sys.argv[3])
csv.field_size_limit(10 ** 8)
N = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9]', ' ', unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper())).strip()
DIAS_ATIVO, DIAS_PERDENDO = 290, 365


def ler(p):
    f = open(p, encoding='utf-8-sig', errors='replace'); next(f)
    r = csv.reader(f, delimiter=';'); h = [x.strip() for x in next(r)]
    return h, r


def data(s):
    s = (s or '').strip()[:10]
    try: return dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
    except Exception: return None


def num(s):
    try: return float((s or '').strip().replace('.', '').replace(',', '.'))
    except Exception: return 0.0


# meses: fim de cada mês de 2026 (o mês corrente vai até hoje)
fins = []
for m in range(1, 13):
    f = (dt.date(2026, m + 1, 1) if m < 12 else dt.date(2027, 1, 1)) - dt.timedelta(days=1)
    if dt.date(2026, m, 1) > HOJE: break
    fins.append(min(f, HOJE))
# Ultimo faturamento: nome do vendedor por código, segmento e DT_FAT por cliente+loja
h, r = ler(os.path.join(B, 'CSV', 'Ultimo faturamento - SQL.csv'))
iD = [i for i, v in enumerate(h) if v == 'Descricao']; iN = [i for i, v in enumerate(h) if v == 'Nome']
ic, il, idt, iuf = h.index('COD_CLIENT'), h.index('LOJA'), h.index('DT_FAT'), h.index('Estado')
iv = h.index('Codigo')
vnome, seg, ult, segcod = {}, {}, {}, {}
isg = h.index('Segmento 1')
for x in r:
    if len(x) < len(h) - 1: continue
    k = (x[ic].strip(), x[il].strip())
    vnome[x[iv].strip()] = x[iN[1]].strip()
    seg[k] = x[iD[1]].strip(); segcod[x[isg].strip()] = x[iD[1]].strip()
    d = data(x[idt])
    if d: ult[k] = d
# cadastro
h, r = ler(os.path.join(B, 'CSV', 'Clientes - SQL.csv'))
ix = {k: h.index(k) for k in ['Codigo', 'Loja', 'Nome', 'Vendedor', 'Estado', 'Segmento 1']}
icn = h.index('CNPJ/CPF')
cad = {}
for x in r:
    if len(x) < len(h) - 1: continue
    k = (x[ix['Codigo']].strip(), x[ix['Loja']].strip())
    cad[k] = dict(vend=x[ix['Vendedor']].strip(), nome=x[ix['Nome']].strip(), uf=x[ix['Estado']].strip(),
                  seg=seg.get(k) or segcod.get(x[ix['Segmento 1']].strip(), ''), cnpj=re.sub(r'\D', '', x[icn]))
# Aderência do CRM por CNPJ (exportação "carteira-AAAA-MM-DD-*.xlsx", variável AUTOPEL_CARTEIRA_CRM): vale no lugar da regra
# do segmento, porque o CRM decide o "no segmento" pelos segmentos dele. "Sem segmento definido" entra como fora.
ADER = {}
if os.environ.get('AUTOPEL_CARTEIRA_CRM'):
    import openpyxl
    rows = list(openpyxl.load_workbook(os.environ['AUTOPEL_CARTEIRA_CRM'], read_only=True, data_only=True).active.iter_rows(values_only=True))
    hh = [str(v or '').strip() for v in rows[0]]
    for rr in rows[1:]:
        cn = re.sub(r'\D', '', str(rr[hh.index('CNPJ')] or ''))
        if cn: ADER[cn] = 'NO' if str(rr[hh.index('Aderência')]).strip() == 'No segmento' else 'FORA'
    print('aderência do CRM:', len(ADER), 'CNPJs', flush=True)
# compras e pedidos (Pedidos emitidos)
compras = C.defaultdict(list)          # cliente+loja -> datas de faturamento
vendas = C.defaultdict(float)          # (código, mês) -> R$ faturado
pedidos = C.defaultdict(set)           # (código, mês) -> pedidos emitidos
for p in sorted(glob.glob(os.path.join(B, 'Pedidos emitidos', '*.csv'))):
    h, r = ler(p)
    ip = {k: h.index(k) for k in ['PEDIDO', 'DT_EMISSAO', 'COD_CLI', 'LOJA_CLI', 'VLR_TOTAL', 'DT_FATURAMENTO', 'NOTA_FISCAL']}
    for x in r:
        if len(x) < len(h) - 1: continue
        cod, loja = x[ip['COD_CLI']].strip(), x[ip['LOJA_CLI']].strip()
        de = data(x[ip['DT_EMISSAO']])
        if de and de.year == 2026: pedidos[(cod, de.month)].add(x[ip['PEDIDO']].strip())
        df, v = data(x[ip['DT_FATURAMENTO']]), num(x[ip['VLR_TOTAL']])
        if x[ip['NOTA_FISCAL']].strip().strip('0') and df and df.year > 2000 and v > 0:
            compras[(cod, loja)].append(df)
            if df.year == 2026: vendas[(cod, df.month)] += v
    print(os.path.basename(p), flush=True)
# antes de nov/2025: última compra por razão social + UF nas bases
corte = dt.date(2025, 11, 1)
pre_nome = {}
for p in glob.glob(os.path.join(os.environ['TEMP'], 'cruzamento_supermercados', 'agg', '*.pkl')):
    for (nome, uf), v in pickle.load(open(p, 'rb'))['cli'].items():
        d = dt.date(v[0] // 10000, v[0] // 100 % 100, v[0] % 100)
        if d < corte:
            k = (N(nome), uf)
            if k not in pre_nome or d > pre_nome[k]: pre_nome[k] = d
# equipe
EQ = json.load(open('equipe.json', encoding='utf8'))['pessoas']
DV = json.load(open('detalhe_vendedores.json', encoding='utf8'))
cod_de = C.defaultdict(set)
for c, n in vnome.items(): cod_de[N(n)].add(c)
out = []
por_cod = C.defaultdict(list)
for k, c in cad.items(): por_cod[(c['vend'], k[0])].append(k)


def calcula(pessoa):
    nomes = DV.get(pessoa['id'], {}).get('totvs', [])
    codv = set().union(*[cod_de.get(N(n), set()) for n in nomes]) if nomes else set()
    segs = {N(s.lstrip('*')) for s in pessoa['segmentos']}
    res = C.defaultdict(C.Counter)
    codigos = [(vc, cc) for (vc, cc) in por_cod if vc in codv]
    for vc, cc in codigos:
        lojas = por_cod[(vc, cc)]
        ader = C.Counter((ADER.get(cad[k]['cnpj']) or ('NO' if N(cad[k]['seg']) in segs else 'FORA')) for k in lojas).most_common(1)[0][0]
        datas = []
        for k in lojas:
            datas += compras.get(k, [])
            if k in ult: datas.append(ult[k])
            pd_ = pre_nome.get((N(cad[k]['nome']), cad[k]['uf']))
            if pd_: datas.append(pd_)
        datas.sort()
        for i, fim in enumerate(fins, 1):
            ant = [d for d in datas if d <= fim]
            dias = (fim - ant[-1]).days if ant else None
            st = 'ATIVO' if dias is not None and dias <= DIAS_ATIVO else ('PERDENDO' if dias is not None and dias <= DIAS_PERDENDO else 'A TRABALHAR')
            res[i][f'{st} {ader}'] += 1
            res[i]['VENDAS'] += vendas.get((cc, i), 0.0) if True else 0
            res[i]['PEDIDOS'] += len(pedidos.get((cc, i), ()))
    return res, len(codigos)


vistos = set()
resultado = {}
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') != 'VEND': continue
    resultado[p['id']], n = calcula(p)
    print(p['id'], n, 'clientes', flush=True)
# supervisores e total
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') == 'EQUIPE':
        soma = C.defaultdict(C.Counter)
        for q in EQ:
            if q['sup'] == p['id'] and q['id'] in resultado:
                for i, cnt in resultado[q['id']].items(): soma[i].update(cnt)
        resultado[p['id']] = soma
tot = C.defaultdict(C.Counter)
for p in EQ:
    if DV.get(p['id'], {}).get('escopo') == 'EQUIPE':
        for i, cnt in resultado[p['id']].items(): tot[i].update(cnt)
resultado['TT'] = tot
INDIC = [('ATIVO NO', 'Clientes ativos – no segmento'), ('PERDENDO NO', 'Clientes perdendo – no segmento'),
         ('A TRABALHAR NO', 'Clientes a trabalhar – no segmento'), ('ATIVO FORA', 'Clientes ativos – fora do segmento'),
         ('PERDENDO FORA', 'Clientes perdendo – fora do segmento'), ('A TRABALHAR FORA', 'Clientes a trabalhar – fora do segmento'),
         ('VENDAS', 'Vendas (R$ faturado)'), ('PEDIDOS', 'Nº de pedidos emitidos')]
with open(SAI, 'w', encoding='utf-8') as f:
    for p in EQ:
        if p['id'] not in resultado: continue
        sup = next((q['nome'] for q in EQ if q['id'] == p['sup']), '')
        for chave, rot in INDIC:
            vals = [resultado[p['id']][i][chave] for i in range(1, len(fins) + 1)]
            f.write('\t'.join([p['id'], p['nome'], p['perfil'], sup, rot] + [str(round(v, 2)) for v in vals]) + '\n')
print('meses', [str(x) for x in fins])
