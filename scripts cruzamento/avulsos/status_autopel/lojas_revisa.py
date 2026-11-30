"""Revisão do STATUS da REDE DE LOJAS FINAL (30/11/2026) — passo 2: liga cada rede aos clientes do TOTVS e recalcula o status.
Caminhos (todos juntos; a compra mais recente vence):
  CNPJ    raiz do CNPJ da rede (F) ou da unidade de referência (H) = raiz do cliente;
  RAZAO   razão social da linha (C) = razão do cliente (sem LTDA/SA/ME/EPP/EIRELI, & = E);
  FANT    nome da rede (B, e as marcas entre parênteses com "+") como palavras inteiras no nome fantasia ou na razão do cliente;
  GRUPO   o nome da rede no grupo de vendas do cliente (Descricao do Ultimo faturamento);
  PROD    o nome da rede no fim da descrição do produto (depois da medida, ex. "COPO 300ML MILKY MOO") comprado pelo cliente.
Nome com menos de 5 letras só vale igual ao nome inteiro. Nome achado em muitas empresas (> LIM raízes) fica marcado "nome comum".
STATUS: ATIVO = última compra há menos de 360 dias; INATIVO = cliente ligado sem compra recente (ou sem nota); NÃO É CLIENTE.
Entrada: o pickle do lojas_carrega.py e o MAPA. Saída: pickle com o resultado por linha (para a planilha de conferência).
Uso: python lojas_revisa.py "<lojas_base.pkl>" "<MAPA>" "<saida.pkl>" [AAAA-MM-DD do dia] """
import sys, re, pickle, unicodedata, datetime as dt, collections as C
import openpyxl

BASE, MAPA, SAI = sys.argv[1:4]
HOJE = dt.date.fromisoformat(sys.argv[4]) if len(sys.argv) > 4 else dt.date.today()
LIM = 15
SUF = r'\b(LTDA|S\.?A|S/A|ME|EPP|EIRELI|EM RECUPERACAO JUDICIAL|SOCIEDADE ANONIMA|LIMITADA)\b'


def N(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper().replace('&', ' E ')
    return re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9]', ' ', s)).strip()


def razao(s):
    return re.sub(r'\s+', ' ', re.sub(SUF, ' ', N(s))).strip()


dig = lambda s: re.sub(r'\D', '', str(s or ''))
MED = re.compile(r'\b\d+(?:[.,]\d+)?\s*(?:X\s*\d+(?:[.,]\d+)?\s*)*(?:M|MM|CM|ML|L|G|KG|UN|UND|MTS|MT)?\b')

g = pickle.load(open(BASE, 'rb'))
cli, comp, prod, hist = g['cli'], g['comp'], g['prod'], g['hist']

wb = openpyxl.load_workbook(MAPA, read_only=True)
R = list(wb['REDE DE LOJAS FINAL'].iter_rows(min_row=1, max_row=1000, max_col=27, values_only=True))
wb.close()
hd = [str(x or '').strip() for x in R[5]]
col = {k: hd.index(k) for k in ['NOME FANTASIA', 'RAZÃO SOCIAL', 'GRUPO ADMINISTRADOR', 'CNPJ', 'CNPJ DE REFERÊNCIA (UNIDADE DA REDE)',
                                'UF SEDE', 'STATUS AUTOPEL', 'ÚLTIMA COMPRA AUTOPEL', 'VENDEDOR (CADASTRO)', 'COMO FOI ACHADO']}
linhas = []
for i, r in enumerate(R[6:], 7):
    if r[0] is None or not r[1]: break
    linhas.append((i, r))
grupos = C.Counter(N(r[col['GRUPO ADMINISTRADOR']]) for _, r in linhas)


def nomes(r):
    b = str(r[col['NOME FANTASIA']])
    out = [re.sub(r'\(.*?\)', ' ', b)]
    for par in re.findall(r'\((.*?)\)', b):
        if '+' in par: out += [x for x in re.split(r'[+/,]', par) if x.strip()]
    out += [x for x in re.split(r'\s*/\s*', re.sub(r'\(.*?\)', ' ', b)) if x.strip()] if '/' in b else []
    d = r[col['GRUPO ADMINISTRADOR']]
    if d and grupos[N(d)] == 1: out.append(str(d))
    res = []
    for x in out:
        x = N(x)
        x = re.sub(r'^(GRUPO|REDE)\s+', '', x)
        if x and x not in res: res.append(x)
    return res


# índices dos clientes
por_raiz, por_razao = C.defaultdict(list), C.defaultdict(list)
txt = {}
for k, c in cli.items():
    if len(c['cnpj']) == 14: por_raiz[c['cnpj'][:8]].append(k)
    por_razao[razao(c['nome'])].append(k)
    txt[k] = (' ' + N(c['fant']) + ' ', ' ' + N(c['nome']) + ' ', ' ' + N(c.get('grpdesc', '')) + ' ')
por_cnpj = C.defaultdict(list)
for k, c in cli.items():
    if c['cnpj']: por_cnpj[c['cnpj']].append(k)


def tem(fr, t):
    if len(fr.replace(' ', '')) < 5:
        return t.strip() == fr
    if ' ' + fr + ' ' in t: return True
    return ' ' in fr and (' ' + fr.replace(' ', '') + ' ') in t


# descrições de produto: cauda depois da última medida
def cauda(desc):
    d = N(desc)
    ms = list(MED.finditer(d))
    return ' ' + (d[ms[-1].end():] if ms else d) + ' '


descs = C.defaultdict(list)
for x in comp: descs[x[0]].append(x)
caudas = {d: cauda(d) for d in descs}
caudas_h = {d: cauda(d) for d in hist}
caudas_p = {}
for cod, d in prod: caudas_p.setdefault(d, cauda(d))

res = {}
for i, r in linhas:
    fr = nomes(r)
    raizes = {dig(r[col[c]])[:8] for c in ['CNPJ', 'CNPJ DE REFERÊNCIA (UNIDADE DA REDE)'] if len(dig(r[col[c]])) == 14}
    links = []  # (tipo, chave cliente, detalhe, data, valor)
    for rz in raizes:
        for k in por_raiz.get(rz, []): links.append(('CNPJ', k, rz, None, None))
    rs = razao(r[col['RAZÃO SOCIAL']])
    if len(rs) >= 5:
        for k in por_razao.get(rs, []): links.append(('RAZAO', k, rs, None, None))
    nraiz = set()
    for k, (tf, tn, tg) in txt.items():
        for f in fr:
            if tem(f, tf) or tem(f, tn):
                links.append(('FANT', k, f, None, None)); nraiz.add(cli[k]['cnpj'][:8]); break
            if tem(f, tg):
                links.append(('GRUPO', k, f + ' | ' + cli[k]['grpdesc'], None, None)); break
    for d, cd in caudas.items():
        f = next((f for f in fr if len(f.replace(' ', '')) >= 5 and tem(f, cd)), None)
        if not f: continue
        for x in descs[d]:
            ks = [(x[1], x[2])] if (x[1], x[2]) in cli else por_cnpj.get(x[3], [None])
            links.append(('PROD', ks[0] or ('?', x[3]), d, x[5], x[6]))
    hp = []
    for d, cd in caudas_h.items():
        f = next((f for f in fr if len(f.replace(' ', '')) >= 5 and tem(f, cd)), None)
        if f: hp.append((d, hist[d]))
    cat = [d for d, cd in caudas_p.items() if any(len(f.replace(' ', '')) >= 5 and tem(f, cd) for f in fr)]
    res[i] = dict(r=r, nomes=fr, links=links, hist=hp, cat=cat, nraiz=len(nraiz))
    print(i, r[1], len(links), len(hp), len(cat), flush=True)
pickle.dump(dict(res=res, col=col, hoje=HOJE), open(SAI, 'wb'))
