import pickle, re, unicodedata, collections, json
m = pickle.load(open('mapa.pkl', 'rb')); alvo = pickle.load(open('alvo.pkl', 'rb'))
def nz(s): return re.sub(r'[^a-z ]', '', unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().lower()).strip()
CHAVE = [  # regex sobre nome normalizado da fonte -> rede canônica (nome do MAPA)
 (r'associadas', 'FARMÁCIAS ASSOCIADAS (REDE ASSOCIATIVISTA)'), (r'augefarma', 'AUGEFARMA'), (r'sao joao', 'FARMÁCIAS SÃO JOÃO'),
 (r'unifarma', 'UNIFARMA'), (r'clamed|catarinense', 'DROGARIA CATARINENSE / PREÇO POPULAR (CLAMED)'), (r'nissei', 'NISSEI'),
 (r'drogal\b', 'DROGAL'), (r'araujo', 'DROGARIA ARAÚJO'), (r'd ?1000|profarma', 'D1000 (DROGASMIL / TAMOIO / ROSÁRIO)'),
 (r'vida farm', 'VIDA FARMÁCIAS'), (r'drogamais', 'DROGAMAIS'), (r'farmagnus', 'FARMAGNUS'), (r'maxifarma', 'MAXIFARMA'),
 (r'venancio', 'DROGARIA VENÂNCIO'), (r'farmes', 'FARMES'), (r'capile', 'FARMACIAS CAPILE'), (r'grupofarma', 'GRUPOFARMA'),
 (r'redepharma', 'REDEPHARMA'), (r'nossa rede', 'NOSSA REDE'), (r'uai farma', 'UAI FARMA'), (r'afiminas', 'AFIMINAS'),
 (r'cityfarma', 'CITYFARMA'), (r'santo remedio|tapajos', 'SANTO REMÉDIO (+ FLEXFARMA / FARMABEM)'), (r'pedpharma|redebella', 'PEDPHARMA; REDEBELLA'),
 (r'legitima', 'DROGARIAS LEGITIMA'), (r'pmp|preco mais popular', 'PMP DROGARIA ( PRECO MAIS POPULAR)'), (r'moderna', 'DROGARIA MODERNA'),
 (r'drogao super', 'DROGÃO SUPER'), (r'minas brasil', 'DROGARIA MINAS BRASIL'), (r'santa lucia', 'FARMÁCIA SANTA LÚCIA'),
 (r'a nossa drogaria', 'A NOSSA DROGARIA'), (r'vale verde', 'FARMÁCIAS VALE VERDE')]
def rede_de(txt):
    t = nz(txt)
    for p, k in CHAVE:
        if re.search(p, t): return k
NIVEL_ORD = {'CEO / SÓCIO': 0, 'DIRETORIA': 1, 'GERÊNCIA': 2, 'COORDENAÇÃO / COMPRADOR': 3, 'OUTROS': 4}
def nivel_por_cargo(c):
    c = nz(c)
    if re.search(r'\bceo\b|presidente|socio|fundador|proprietari|empresari|chairman|dono', c): return 'CEO / SÓCIO'
    if re.search(r'diretor|diretora|head|superintendente|\bcfo\b|\bcoo\b|\bcio\b|vp|vice', c): return 'DIRETORIA'
    if re.search(r'gerente|gestor|gestora|manager', c): return 'GERÊNCIA'
    if re.search(r'coorden|comprador|compradora|supervisor|analista|especialista|lider', c): return 'COORDENAÇÃO / COMPRADOR'
    return 'OUTROS'
FOCO = re.compile(r'suprimentos|nao medicamento|logistica|despesas|indiretas|supply|central de compras|procurement|manutencao|facilities|almoxarifado|centro de distribuicao|transporte|compras|comprador')
pessoas = collections.OrderedDict()   # (rede, chave_nome) -> dict
def add(rede, nome, cargo, link, nivel, fonte, conf=''):
    if not rede or rede not in alvo or not nome or not str(nome).strip(): return
    nome = str(nome).strip(); k = (rede, ' '.join(nz(nome).split()[:1] + nz(nome).split()[-1:]))
    link = str(link or '').strip()
    if not link.startswith('http'): link = ''
    cargo = str(cargo or '').strip()
    if k in pessoas:
        p = pessoas[k]; p['fontes'].add(fonte)
        if not p['link'] and link: p['link'] = link
        if conf and not p['conf']: p['conf'] = conf
        return
    pessoas[k] = dict(rede=rede, nome=nome, cargo=cargo, link=link, nivel=nivel or nivel_por_cargo(cargo), fontes={fonte}, conf=conf or '')
# 1) abas por rede (conferidas) primeiro
for aba, rows in m['abas'].items():
    rede = rede_de(aba)
    if not rede: continue
    cab = [str(x) for x in rows[4]]; ix = {c: i for i, c in enumerate(cab)}
    for r in rows[5:]:
        if not r[ix['NOME']]: continue
        nv = str(r[ix['NÍVEL']] or '')
        nv = {'CEO': 'CEO / SÓCIO', 'DIRETORIA': 'DIRETORIA', 'GERÊNCIA': 'GERÊNCIA'}.get(nv.split()[0] if nv else '', None) or nivel_por_cargo(r[ix['CARGO']])
        if re.match(r'\s*(ceo|presidente|socio|fundador)', nz(r[ix['CARGO']])): nv = 'CEO / SÓCIO'
        conf = r[ix['CONFERÊNCIA DA EMPRESA ATUAL']] if 'CONFERÊNCIA DA EMPRESA ATUAL' in ix else ''
        add(rede, r[ix['NOME']], r[ix['CARGO']], r[ix['LINKEDIN']], nv, f'aba {aba}', str(conf or ''))
# 2) DECISORES 07.12.2026
GR = [(5, 'CEO / SÓCIO'), (8, 'DIRETORIA'), (11, 'GERÊNCIA'), (14, 'COORDENAÇÃO / COMPRADOR')]
for r in m['dec']:
    rede = rede_de(r[2])
    for j, nv in GR:
        if len(r) > j and r[j]: add(rede, r[j], r[j + 1], r[j + 2], nv, 'aba DECISORES 07.12.2026')
# 3) Alessandra Dayan VF (P:AD)
for (i, tipo, nome, uf, lojas, st, cnpj, cont) in m['vf']:
    for (n, l, c) in cont: add(nome, n, c, l, None, 'Alessandra Dayan VF')
lst = list(pessoas.values())
for p in lst:
    p['foco'] = 'SIM' if FOCO.search(nz(p['cargo'])) else ''
    c = nz(p['conf'])
    p['confianca'] = 'NÃO CONFIRMADO' if c.startswith('nao confirmado') else ('CONFIRMADO' if c.startswith('confirmado') or c.startswith('cargo atual') else ('APROXIMADO' if 'aproximado' in nz(p['cargo']) else 'A CONFERIR'))
    p['fontes'] = ' + '.join(sorted(p['fontes']))
pickle.dump(lst, open('pessoas.pkl', 'wb'))
cnt = collections.Counter(p['rede'] for p in lst)
for k in sorted(alvo, key=lambda x: -(alvo[x]['lojas'] or 0)): print(f'{k[:42]:42} {cnt[k]:3}  foco {sum(1 for p in lst if p["rede"]==k and p["foco"])}')
print('total', len(lst), collections.Counter(p['confianca'] for p in lst), collections.Counter(p['nivel'] for p in lst))
