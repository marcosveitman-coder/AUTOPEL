"""Revisão do STATUS da REDE DE LOJAS FINAL (30/11/2026) — passo 3: status recalculado × status gravado na aba.
Entrada: lojas_base.pkl (clientes) e lojas_links.pkl (vínculos) + exclusões à mão (JSON opcional: {"linha": ["tipo:chave"...]}
ou {"linha": "*FRACOS"} para tirar todos os vínculos por nome/grupo/produto da linha).
Saída: TSV com uma linha por rede (status atual, status novo, datas, melhor vínculo) e TSV com todos os vínculos (para revisar).
Uso: python lojas_compara.py "<lojas_base.pkl>" "<lojas_links.pkl>" "<saida_prefixo>" [exclusoes.json] """
import sys, os, re, glob, json, pickle, unicodedata, datetime as dt, collections as C

BASE, LINKS, PRE = sys.argv[1:4]
ACE = json.load(open(sys.argv[4], encoding='utf-8')) if len(sys.argv) > 4 else None  # vínculos fracos aceitos à mão
gb = pickle.load(open(BASE, 'rb'))
cli = gb['cli']
g = pickle.load(open(LINKS, 'rb'))
res, col, HOJE = g['res'], g['col'], g['hoje']
FORTES = {'CNPJ', 'RAZAO', 'ATUAL'}
N = lambda s: re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9]', ' ', unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore')
                                         .decode().upper().replace('&', ' E '))).strip()
# data de um cliente = a mais recente entre: último faturamento, pedidos faturados do cliente e a raiz do CNPJ nas bases
ult_k, ult_rz = {}, {}
for x in gb['comp']:
    k, rz, d = (x[1], x[2]), x[3][:8], x[5]
    if d and (k not in ult_k or d > ult_k[k]): ult_k[k] = d
    if d and len(x[3]) == 14 and (rz not in ult_rz or d > ult_rz[rz]): ult_rz[rz] = d
for p in glob.glob(os.path.join(os.environ['TEMP'], 'cruzamento_supermercados', 'agg', '*.pkl')):
    for rz, v in pickle.load(open(p, 'rb'))['root'].items():
        d = dt.date(v[0] // 10000, v[0] // 100 % 100, v[0] % 100)
        if rz not in ult_rz or d > ult_rz[rz]: ult_rz[rz] = d


def data_cli(k):
    c = cli.get(k) or {}
    ds = [c.get('ult'), ult_k.get(k), ult_rz.get(c.get('cnpj', '')[:8]) if len(c.get('cnpj', '')) == 14 else None]
    ds = [x for x in ds if x]
    return max(ds) if ds else None


# vínculo que já está na aba (COMO FOI ACHADO: "<tipo>: <CLIENTE> – ..."): reconfere o mesmo cliente pela razão
por_nome = C.defaultdict(list)
for k, c in cli.items(): por_nome[N(c['nome'])].append(k)
# marca de uma palavra escrita separada no cliente ("ART WALK" = ARTWALK)
toks = {k: (N(c['fant']).split(), N(c['nome']).split()) for k, c in cli.items()}


def junta(ws, alvo):
    for n in (2, 3):
        for j in range(len(ws) - n + 1):
            if ''.join(ws[j:j + n]) == alvo: return True
    return False


out, todos = [], []
for i, d in sorted(res.items()):
    r = d['r']
    aa = str(r[col['COMO FOI ACHADO']] or '')
    m = re.match(r'[^:]+:\s*(.+?)(?:\s+[–-]\s+|$)', aa)
    if m and aa.split(':')[0].strip() in ('código de cliente', 'nome do cliente', 'e-mail', 'grupo do cliente', 'nome fantasia igual',
                                          'produto personalizado', 'CNPJ (raiz)', 'razão social', 'grupo do ERP'):
        for k in por_nome.get(N(m.group(1)), []):
            d['links'].append(('ATUAL', k, aa[:80], None, None))
    for f in d['nomes']:
        if ' ' in f or len(f) < 6: continue
        for k, (tf, tn) in toks.items():
            if junta(tf, f) or junta(tn, f): d['links'].append(('FANT', k, f + ' (separado)', None, None))
    best, cad = None, False
    tipos = C.Counter()
    for t, k, det, data, vlr in d['links']:
        c = cli.get(k)
        if ACE is not None and t not in FORTES:
            alvo = N(det) if t == 'PROD' else N((c or {}).get('nome', ''))
            if not any(alvo.startswith(N(a)) for a in ACE.get(str(i), [])): continue
        if t == 'PROD':
            dd = data
        else:
            dd = data_cli(k) if c else None
        if c or t == 'PROD': cad = True
        tipos[t] += 1
        if dd and (best is None or dd > best[0]):
            best = (dd, t, k, det, c)
        todos.append((i, r[1], t, k[0], k[1], (c or {}).get('nome', ''), (c or {}).get('fant', ''), (c or {}).get('cnpj', ''),
                      (c or {}).get('segdesc', (c or {}).get('seg', '')), (c or {}).get('grpdesc', ''), det, dd or ''))
    if True:
        for desc, (dd, comprador, cnpj, uf) in d['hist']:
            if ACE is not None and not any(N(desc).startswith(N(a)) for a in ACE.get(str(i), [])): continue
            tipos['HIST'] += 1; cad = True
            todos.append((i, r[1], 'HIST', '', '', comprador, '', cnpj, '', '', desc, dd))
            if best is None or dd > best[0]: best = (dd, 'HIST', ('', ''), desc, {'nome': comprador, 'cnpj': cnpj})
    if best and (HOJE - best[0]).days < 360: st = 'ATIVO'
    elif cad: st = 'INATIVO'
    else: st = 'NÃO É CLIENTE'
    atual, dat = r[col['STATUS AUTOPEL']], r[col['ÚLTIMA COMPRA AUTOPEL']]
    dat = dat.date() if isinstance(dat, dt.datetime) else dat
    so_fraco = bool(tipos) and not (tipos.keys() & FORTES)
    out.append((i, r[1], atual or '', dat or '', st, best[0] if best else '', best[1] if best else '',
                (best[4] or {}).get('nome', '') if best else '', (best[4] or {}).get('fant', '') if best else '',
                best[3] if best else '', dict(tipos), d['nraiz'], 'SÓ FRACO' if so_fraco else '', 'DIFERENTE' if st != atual else '',
                r[col['COMO FOI ACHADO']] or ''))
with open(PRE + '_redes.tsv', 'w', encoding='utf-8') as f:
    for x in out: f.write('\t'.join(map(str, x)) + '\n')
with open(PRE + '_vinculos.tsv', 'w', encoding='utf-8') as f:
    for x in todos: f.write('\t'.join(map(str, x)) + '\n')
print(C.Counter((x[2], x[4]) for x in out))
print('diferentes', sum(1 for x in out if x[13]))
