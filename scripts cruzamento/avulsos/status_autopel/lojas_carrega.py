"""Revisão do STATUS da REDE DE LOJAS FINAL (30/11/2026) — passo 1: carrega os relatórios do TOTVS num pickle.
Fontes (pasta de relatórios TOTVS, variável AUTOPEL_TOTVS ou 1º argumento):
  CSV\\Clientes - SQL.csv            cadastro (código, loja, nome, fantasia, CNPJ, vendedor, grupo de vendas, segmento)
  CSV\\Ultimo faturamento - SQL.csv  última nota por cliente (DT_FAT, VLR_TOTAL) + descrição do grupo e vendedor
  CSV\\FAT - SQL.csv                 notas do mês corrente (com DES_PROD)
  Pedidos emitidos\\*.csv            pedidos de nov/2025 em diante (com DESC_PROD, NOTA_FISCAL e DT_FATURAMENTO)
  produtos\\PROTUDOS TOTVS - SQL.csv  cadastro de produtos (descrição)
e os agregados das bases de faturamento (%TEMP%\\cruzamento_supermercados\\agg\\*.pkl: descrição+UF -> última compra).
Saída: <2º argumento>.pkl com clientes, compras por produto e catálogo.
Uso: python lojas_carrega.py "<pasta RELATORIOS TOTVS>" "<saida.pkl>" """
import sys, os, csv, glob, pickle, re, datetime as dt

B, SAI = sys.argv[1], sys.argv[2]
csv.field_size_limit(10 ** 8)


def ler(p):
    f = open(p, encoding='utf-8-sig', errors='replace')
    next(f)
    r = csv.reader(f, delimiter=';')
    h = [x.strip() for x in next(r)]
    return h, r


def data(s):
    s = (s or '').strip()[:10]
    try:
        return dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
    except Exception:
        return None


def num(s):
    s = (s or '').strip().replace('.', '').replace(',', '.')
    try:
        return float(s)
    except Exception:
        return 0.0


dig = lambda s: re.sub(r'\D', '', s or '')

# cadastro
cli = {}
h, r = ler(os.path.join(B, 'CSV', 'Clientes - SQL.csv'))
ix = {k: h.index(k) for k in ['Codigo', 'Loja', 'Nome', 'N Fantasia', 'CNPJ/CPF', 'Vendedor', 'Estado', 'Grp.Vendas', 'Segmento 1']}
for x in r:
    if len(x) < len(h) - 1: continue
    k = (x[ix['Codigo']].strip(), x[ix['Loja']].strip())
    cli[k] = dict(nome=x[ix['Nome']].strip(), fant=x[ix['N Fantasia']].strip(), cnpj=dig(x[ix['CNPJ/CPF']]),
                  vend=x[ix['Vendedor']].strip(), uf=x[ix['Estado']].strip(), grp=x[ix['Grp.Vendas']].strip(),
                  seg=x[ix['Segmento 1']].strip(), grpdesc='', ult=None, vlr=0.0, vendnome='')
# último faturamento (duas colunas "Descricao" e duas "Nome": pegar pela posição)
h, r = ler(os.path.join(B, 'CSV', 'Ultimo faturamento - SQL.csv'))
iD = [i for i, v in enumerate(h) if v == 'Descricao']
iN = [i for i, v in enumerate(h) if v == 'Nome']
ixu = {k: h.index(k) for k in ['COD_CLIENT', 'LOJA', 'CNPJ', 'Grp.Vendas', 'N Fantasia', 'Estado', 'DT_FAT', 'VLR_TOTAL', 'Segmento 1']}
grpdesc = {}
for x in r:
    if len(x) < len(h) - 1: continue
    k = (x[ixu['COD_CLIENT']].strip(), x[ixu['LOJA']].strip())
    c = cli.setdefault(k, dict(nome=x[iN[0]].strip(), fant=x[ixu['N Fantasia']].strip(), cnpj=dig(x[ixu['CNPJ']]), vend='',
                               uf=x[ixu['Estado']].strip(), grp=x[ixu['Grp.Vendas']].strip(), seg=x[iD[1]].strip(),
                               grpdesc='', ult=None, vlr=0.0, vendnome=''))
    c['grpdesc'] = x[iD[0]].strip()
    c['segdesc'] = x[iD[1]].strip()
    c['vendnome'] = x[iN[1]].strip()
    grpdesc[x[ixu['Grp.Vendas']].strip()] = x[iD[0]].strip()
    c['ult'] = data(x[ixu['DT_FAT']])
    c['vlr'] = num(x[ixu['VLR_TOTAL']])
for c in cli.values():
    if not c['grpdesc']: c['grpdesc'] = grpdesc.get(c['grp'], '')

# compras por produto (nota com valor > 0): (descrição, código cliente, loja, cnpj, nome, data, valor, origem)
comp = []
h, r = ler(os.path.join(B, 'CSV', 'FAT - SQL.csv'))
ixf = {k: h.index(k) for k in ['EMISSAO', 'COD_CLI', 'COD_LOJA', 'CNPJ', 'CLIENTE', 'DES_PROD', 'VLR_TOTAL']}
for x in r:
    if len(x) < len(h) - 1: continue
    v = num(x[ixf['VLR_TOTAL']])
    if v <= 0: continue
    comp.append((x[ixf['DES_PROD']].strip(), x[ixf['COD_CLI']].strip(), x[ixf['COD_LOJA']].strip(), dig(x[ixf['CNPJ']]),
                 x[ixf['CLIENTE']].strip(), data(x[ixf['EMISSAO']]), v, 'FAT'))
for p in sorted(glob.glob(os.path.join(B, 'Pedidos emitidos', '*.csv'))):
    h, r = ler(p)
    ixp = {k: h.index(k) for k in ['COD_CLI', 'LOJA_CLI', 'CNPJ', 'CLIENTE', 'DESC_PROD', 'VLR_TOTAL', 'DT_FATURAMENTO', 'NOTA_FISCAL']}
    n = 0
    for x in r:
        if len(x) < len(h) - 1: continue
        nf = x[ixp['NOTA_FISCAL']].strip().strip('0')
        d = data(x[ixp['DT_FATURAMENTO']])
        v = num(x[ixp['VLR_TOTAL']])
        if not nf or not d or d.year < 2000 or v <= 0: continue
        comp.append((x[ixp['DESC_PROD']].strip(), x[ixp['COD_CLI']].strip(), x[ixp['LOJA_CLI']].strip(), dig(x[ixp['CNPJ']]),
                     x[ixp['CLIENTE']].strip(), d, v, 'PED'))
        n += 1
    print(os.path.basename(p), n)
# catálogo
prod = []
h, r = ler(os.path.join(B, 'produtos', 'PROTUDOS TOTVS - SQL.csv'))
for x in r:
    if len(x) > 1: prod.append((x[0].strip(), x[1].strip()))
# histórico das bases: descrição -> (data, comprador, cnpj)
hist = {}
for p in glob.glob(os.path.join(os.environ['TEMP'], 'cruzamento_supermercados', 'agg', '*.pkl')):
    d = pickle.load(open(p, 'rb'))['desc']
    for (desc, uf), v in d.items():
        dd = dt.date(v[0] // 10000, v[0] // 100 % 100, v[0] % 100)
        o = hist.get(desc)
        if not o or dd > o[0]: hist[desc] = (dd, v[2], v[3], uf)
pickle.dump(dict(cli=cli, comp=comp, prod=prod, hist=hist), open(SAI, 'wb'))
print('clientes', len(cli), 'compras', len(comp), 'produtos', len(prod), 'hist', len(hist))
