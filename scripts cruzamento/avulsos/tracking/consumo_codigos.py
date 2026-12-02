"""Aba CONSUMO (HISTORICO) — clientes em vários códigos (02/12/2026, pedido do usuário depois do caso Carrefour).
Na CONSUMO o "cliente" é o código do TOTVS (COD_CLI). Este script mostra, com evidências, onde a mesma empresa está em vários
códigos e onde o nome igual é de outra empresa:
  1. CARREFOUR: todos os códigos do cadastro ligados ao grupo (raiz de CNPJ do grupo, nome/fantasia/grupo com CARREFOUR,
     SAMS CLUB, BOMPRECO, WALMART, CSF) + as lojas de cada código. Raízes em dados/grupo_carrefour.json (local);
  2. MESMO NOME: razão social normalizada igual em 2+ códigos, com ao menos um código que comprou bobina/etiqueta/tag;
  3. MESMA RAIZ: a mesma raiz de CNPJ em 2+ códigos que compraram (a mesma empresa com outro nome).
Evidências por código: raízes de CNPJ, nº de lojas, UFs, municípios, grupo de vendas, segmento, vendedor, última nota (ultimo
faturamento) e a quantidade das 3 famílias em 2025 e 2026 (base da CONSUMO).
Saída: planilha nova (openpyxl), fora do git — tem nomes, códigos e CNPJs.
Uso: python consumo_codigos.py "<Clientes - SQL.csv>" "<Ultimo faturamento - SQL.csv>" "<consumo base.tsv>" "<saida.xlsx>" """
import sys, os, re, json, csv, collections, datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

CAD, ULT, BASE, SAI = sys.argv[1:5]
csv.field_size_limit(10 ** 8)

# raízes do grupo Carrefour no Brasil (Carrefour, Atacadão, Grupo BIG, Bompreço, banco): arquivo local, fora do git (CNPJs)
RAIZ_GRUPO = json.load(open(os.environ.get('AUTOPEL_GRUPO_CARREFOUR', os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                     'dados', 'grupo_carrefour.json')), encoding='utf-8'))
# ATACADAO e BIG sozinhos são nomes comuns (dezenas de "Atacadão X"): o Atacadão do grupo vem pela raiz do CNPJ
PALAVRAS_GRUPO = re.compile(r'\b(CARREFOUR|SAMS CLUB|SAM\'S CLUB|BOMPRECO|BOMPREÇO|WALMART|WAL MART|WAL-MART|CSF)\b')
TIPO = {'LTDA', 'ME', 'EPP', 'SA', 'S/A', 'S.A', 'S.A.', 'EIRELI', 'CIA', 'LIMITADA', 'MEI', 'SLU'}


def norm(s):
    s = (s or '').upper().replace('&', ' E ').replace('Ç', 'C').replace('Ã', 'A').replace('Á', 'A').replace('É', 'E').replace('Í', 'I') \
        .replace('Ó', 'O').replace('Ú', 'U').replace('Â', 'A').replace('Ê', 'E').replace('Ô', 'O').replace('Õ', 'O')
    s = re.sub(r'S\s*/\s*A\b', ' SA ', s)
    s = re.sub(r'[^A-Z0-9 ]', ' ', s)
    p = [w for w in s.split() if w not in TIPO]
    while p and re.fullmatch(r'\d{6,}', p[-1]): p.pop()      # CPF no fim do nome de MEI
    return ' '.join(p)


def digitos(s): return re.sub(r'\D', '', s or '')


def raiz(cnpj):
    d = digitos(cnpj)
    return d[:8] if len(d) == 14 and d != '0' * 14 else ('CPF' if len(d) == 11 else '')


def data(s):
    s = (s or '').strip()[:10]
    try: return dt.date(int(s[6:10]), int(s[3:5]), int(s[0:2])) if '/' in s else dt.date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except Exception: return None


def le_csv(arq):
    f = open(arq, encoding='utf-8-sig', errors='replace'); next(f)
    r = csv.reader(f, delimiter=';'); next(r)
    return [[x.strip() for x in l] for l in r if len(l) > 5]


# ---- cadastro: uma linha por código + loja
cad = le_csv(CAD)
lojas = collections.defaultdict(list)          # cod -> [dict]
for c in cad:
    lojas[c[0]].append(dict(loja=c[1], nome=c[2], fant=c[3], cnpj=digitos(c[4]), vend=c[5], uf=c[7], mun=c[8], grp=c[13],
                            seg=c[14] if len(c) > 14 else ''))
# ---- ultimo faturamento: grupo (descrição), segmento, vendedor e última nota por código + loja
ult, vend_nome, grp_nome, seg_nome = {}, {}, {}, {}
for c in le_csv(ULT):
    if len(c) < 26: continue
    d = data(c[24])
    ult[(c[0], c[1])] = (d, c[23], c[25])
    if c[3]: grp_nome[c[3]] = c[4]
    if c[12]: seg_nome[c[12]] = c[13]
    if c[14]: vend_nome[c[14]] = c[16] or c[15]
# ---- base da CONSUMO: quantidade por código, ano e macro
qtd = collections.defaultdict(float); nome_base = {}
for r in csv.DictReader(open(BASE, encoding='utf-8'), delimiter='\t'):
    cod = r['CLIENTE'][:6]; nome_base[cod] = r['CLIENTE']
    qtd[(cod, r['ANO'], r['MACRO FAMÍLIA'])] += float(r['QUANTIDADE'])
comprou = set(nome_base)


def resumo(cod):
    L = lojas.get(cod, [])
    rz = sorted({raiz(x['cnpj']) for x in L} - {''})
    ult_l = [ult[(cod, x['loja'])] for x in L if (cod, x['loja']) in ult and ult[(cod, x['loja'])][0]]
    u = max(ult_l, key=lambda t: t[0]) if ult_l else None
    def junta(campo, f=lambda v: v, n=4):
        cont = collections.Counter(f(x[campo]) for x in L if x[campo])
        it = [k for k, _ in cont.most_common()]
        return ', '.join(it[:n]) + (f' (+{len(it) - n})' if len(it) > n else '')
    q = {(a, m): qtd.get((cod, a, m), 0.0) for a in ('2025', '2026') for m in ('BOBINAS', 'ETIQUETAS', 'TAG')}
    return dict(
        cod=cod, nome_aba=nome_base.get(cod, ''), razao=junta('nome', n=2), fant=junta('fant', n=3), raizes=', '.join(rz),
        n_lojas=len(L), ufs=junta('uf', n=6), mun=junta('mun', n=3), grp=junta('grp', lambda v: f'{v} {grp_nome.get(v, "")}'.strip(), 2),
        seg=junta('seg', lambda v: seg_nome.get(v, v), 2), vend=junta('vend', lambda v: vend_nome.get(v, v), 2),
        ult=u[0] if u else None, ult_vlr=u[2] if u else '',
        q25=sum(v for (a, m), v in q.items() if a == '2025'), q26=sum(v for (a, m), v in q.items() if a == '2026'),
        comprou='SIM' if cod in comprou else 'NÃO')


CAB = ['CÓDIGO', 'COMO APARECE NA CONSUMO', 'RAZÃO SOCIAL (CADASTRO)', 'NOME FANTASIA (CADASTRO)', 'RAIZ DO CNPJ', 'Nº DE LOJAS NO CÓDIGO',
       'UF', 'MUNICÍPIO', 'GRUPO DE VENDAS', 'SEGMENTO', 'VENDEDOR (CADASTRO)', 'ÚLTIMA NOTA', 'QTD 3 FAMÍLIAS 2025', 'QTD 3 FAMÍLIAS 2026',
       'COMPROU BOBINA/ETIQ./TAG?']


def linha(r):
    return [r['cod'], r['nome_aba'], r['razao'], r['fant'], r['raizes'], r['n_lojas'], r['ufs'], r['mun'], r['grp'], r['seg'], r['vend'],
            r['ult'], round(r['q25']), round(r['q26']), r['comprou']]


# ---- 1. Carrefour
car = []
for cod, L in lojas.items():
    rz = {raiz(x['cnpj']) for x in L}
    txt = ' '.join(f"{x['nome']} {x['fant']} {grp_nome.get(x['grp'], '')}" for x in L).upper()
    grupo = sorted(r for r in rz if r in RAIZ_GRUPO)
    palavra = PALAVRAS_GRUPO.search(txt)
    if not grupo and not palavra: continue
    if not grupo and palavra.group(1) == 'CSF' and not re.search(r'\bCSF (ADMINISTRADORA|ADM)', txt): continue
    r = resumo(cod)
    if grupo:
        rel = 'DO GRUPO: ' + ' / '.join(RAIZ_GRUPO[g] for g in grupo)
        ev = 'CNPJ da loja com raiz do grupo (' + ', '.join(grupo) + ')'
        fora = sorted({raiz(x['cnpj']) for x in L} - set(grupo) - {''})
        if fora: ev += '; o código também tem lojas de outra raiz (' + ', '.join(fora) + ')'
    elif not r['raizes'] and 'CARREFOUR' in txt:
        rel = 'PROVÁVEL DO GRUPO: Carrefour no exterior (sem CNPJ brasileiro)'
        ev = 'cliente sem CNPJ (exportação) com CARREFOUR no nome fantasia'
    elif palavra.group(1) == 'CSF':
        rel = 'PROVÁVEL DO GRUPO: CSF = serviços financeiros do Carrefour (outra raiz: conferir)'
        ev = 'razão social CSF ADMINISTRADORA, raiz ' + (r['raizes'] or 'sem CNPJ')
    else:
        onde = [nm for nm, campo in (('razão social', 'nome'), ('nome fantasia', 'fant')) if any(PALAVRAS_GRUPO.search(x[campo].upper()) for x in L)]
        if any(PALAVRAS_GRUPO.search(grp_nome.get(x['grp'], '').upper()) for x in L): onde.append('grupo de vendas do TOTVS')
        rel = 'NÃO É DO GRUPO: outra empresa (raiz ' + (r['raizes'] or 'sem CNPJ') + ')'
        ev = '"' + palavra.group(1) + '" só no ' + ' e no '.join(onde) + ' (unidade dentro de loja/shopping do grupo ou prestador); CNPJ de outra empresa'
    car.append((0 if grupo else (1 if rel.startswith('PROVÁVEL') else 2), -(r['q25'] + r['q26']), rel, ev, r))
car.sort(key=lambda t: (t[0], t[1]))
# ---- 2. mesmo nome. Cada código entra pelo seu nome PRINCIPAL (o da CONSUMO = última nota; sem compra, o da loja com a nota
# mais recente; sem nota, o mais comum) e pela raiz das lojas com esse nome: há códigos reaproveitados com lojas de outras
# empresas (outro nome e outro CNPJ), e elas não podem decidir o veredito.
def principal(cod):
    L = lojas.get(cod, [])
    if cod in nome_base: n = norm(nome_base[cod].split(' - ', 1)[1] if ' - ' in nome_base[cod] else '')
    else:
        com = [(ult[(cod, x['loja'])][0], x['nome']) for x in L if (cod, x['loja']) in ult and ult[(cod, x['loja'])][0]]
        n = norm(max(com)[1]) if com else (norm(collections.Counter(x['nome'] for x in L).most_common(1)[0][0]) if L else '')
    rz = {raiz(x['cnpj']) for x in L if norm(x['nome']) == n} - {''}
    outras = {raiz(x['cnpj']) for x in L} - rz - {''}
    return n, rz, outras


princ = {cod: principal(cod) for cod in lojas}
por_nome = collections.defaultdict(set)
for cod, (n, _, _) in princ.items():
    if len(n) >= 4: por_nome[n].add(cod)
grupos_nome = []
for n, cods in por_nome.items():
    if len(cods) < 2 or not (cods & comprou): continue
    rs = [resumo(c) for c in sorted(cods)]
    for r in rs:
        _, rzn, outras = princ[r['cod']]
        r['raiz_nome'] = ', '.join(sorted(rzn))
        r['obs'] = ('código também tem lojas de outra raiz (' + ', '.join(sorted(outras)) + '): código reaproveitado') if outras else ''
    rz = [set(r['raiz_nome'].split(', ')) - {''} for r in rs]
    todas = set().union(*rz)
    cnpj_rz = {x for x in todas if x != 'CPF'}
    if not cnpj_rz: veredito = 'SEM CNPJ (pessoa física ou CNPJ em branco): conferir'
    elif len(cnpj_rz) == 1 and all(z for z in rz): veredito = 'MESMA EMPRESA: mesma raiz de CNPJ em códigos diferentes'
    elif len(cnpj_rz) == 1: veredito = 'PROVÁVEL MESMA EMPRESA: mesma raiz, algum código sem CNPJ'
    else:
        ligadas = any(rz[i] & rz[j] for i in range(len(rz)) for j in range(i + 1, len(rz)))
        veredito = ('MISTO: parte com a mesma raiz, parte com outra' if ligadas else
                    'HOMÔNIMO: mesmo nome, CNPJ de empresas diferentes')
    qt = sum(r['q25'] + r['q26'] for r in rs)
    grupos_nome.append((veredito, -qt, n, rs))
ordem = {'MESMA EMPRESA': 0, 'PROVÁVEL': 1, 'MISTO': 2, 'HOMÔNIMO': 3, 'SEM CNPJ': 4}
grupos_nome.sort(key=lambda t: (next(v for k, v in ordem.items() if t[0].startswith(k)), t[1]))
# ---- 3. mesma raiz com nomes diferentes (entre os que compraram)
por_raiz = collections.defaultdict(set)
for cod in comprou:
    for rz in princ.get(cod, ('', set(), set()))[1]:
        if rz != 'CPF': por_raiz[rz].add(cod)
grupos_raiz = []
for rz, cods in por_raiz.items():
    if len(cods) < 2: continue
    rs = [resumo(c) for c in sorted(cods)]
    grupos_raiz.append((-sum(r['q25'] + r['q26'] for r in rs), rz, rs))
grupos_raiz.sort()

# ---- planilha
wb = openpyxl.Workbook()
AZ = PatternFill('solid', fgColor='1F4E78'); CINZA = PatternFill('solid', fgColor='F2F2F2')
VERDE = PatternFill('solid', fgColor='E2EFDA'); AMAR = PatternFill('solid', fgColor='FFF2CC'); VERM = PatternFill('solid', fgColor='FCE4D6')


def aba(ws, cab, linhas, larg=None):
    ws.append(cab)
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = AZ; c.alignment = Alignment(wrap_text=True, vertical='center')
    for l in linhas: ws.append(l)
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    for j, c in enumerate(cab, 1):
        w = max([len(str(c))] + [len(str(l[j - 1])) for l in linhas[:3000] if j - 1 < len(l)])
        ws.column_dimensions[get_column_letter(j)].width = min(max(10, w + 2), 60 if not larg else larg.get(j, 60))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, dt.date): c.number_format = 'DD/MM/YYYY'
            elif isinstance(c.value, (int, float)): c.number_format = '#,##0'


ws = wb.active; ws.title = 'RESUMO'
n_mesma = sum(1 for g in grupos_nome if g[0].startswith('MESMA'))
n_homo = sum(1 for g in grupos_nome if g[0].startswith('HOMÔNIMO'))
textos = [
    ['CLIENTES EM VÁRIOS CÓDIGOS – evidências para a aba CONSUMO (HISTORICO)'],
    [f'Gerado em {dt.date.today():%d/%m/%Y} com o cadastro de clientes e o último faturamento do TOTVS do dia e a base da CONSUMO (2025 e 2026 até 18/11/2026).'],
    [''],
    ['Por que importa: na CONSUMO o "cliente" é o código do TOTVS. A mesma empresa em vários códigos aparece em várias linhas e pode cair num porte (A/B/C) menor do que o real.'],
    [''],
    ['ABA', 'O QUE TEM', 'QUANTIDADE'],
    ['CARREFOUR', 'Todos os códigos do grupo Carrefour (Carrefour, Atacadão, Grupo BIG/Walmart/Sams, Bompreço, Banco CSF) e os que só têm o nome numa unidade', len(car)],
    ['CARREFOUR LOJAS', 'Cada loja (código + loja) dos códigos do grupo, com CNPJ completo e última nota', sum(len(lojas[r['cod']]) for a, b, c, d, r in car if a == 0)],
    ['MESMO NOME', 'Razão social igual (sem LTDA/ME/EPP/SA) em 2+ códigos, com ao menos um que comprou bobina/etiqueta/tag', len(grupos_nome)],
    ['', '   … mesma empresa (mesma raiz de CNPJ)', n_mesma],
    ['', '   … homônimos (CNPJ de empresas diferentes)', n_homo],
    ['MESMA RAIZ', 'Mesma raiz de CNPJ em 2+ códigos que compraram (mesma empresa, mesmo com nome diferente)', len(grupos_raiz)],
    [''],
    ['Como ler o veredito', 'MESMA EMPRESA = os códigos têm a mesma raiz de CNPJ (8 primeiros dígitos): é a mesma empresa cadastrada mais de uma vez.'],
    ['', 'HOMÔNIMO = o nome é igual, mas o CNPJ é de outra empresa: são clientes diferentes e devem ficar separados.'],
    ['', 'MISTO = parte dos códigos é a mesma empresa e parte é outra. SEM CNPJ = pessoa física ou cadastro sem CNPJ: conferir à mão.'],
    ['Grupo Carrefour', 'Raízes: ' + '; '.join(f'{k} = {v}' for k, v in RAIZ_GRUPO.items())],
]
for t in textos: ws.append(t)
ws['A1'].font = Font(bold=True, size=14)
for c in ws[6]: c.font = Font(bold=True, color='FFFFFF'); c.fill = AZ
ws.column_dimensions['A'].width = 22; ws.column_dimensions['B'].width = 120; ws.column_dimensions['C'].width = 14
for r in ws.iter_rows(min_row=7):
    for c in r: c.alignment = Alignment(wrap_text=True, vertical='top')

ws = wb.create_sheet('CARREFOUR')
aba(ws, ['RELAÇÃO COM O GRUPO', 'EVIDÊNCIA'] + CAB, [[rel, ev] + linha(r) for _, _, rel, ev, r in car])
for row in ws.iter_rows(min_row=2):
    row[0].fill = VERDE if str(row[0].value).startswith('DO GRUPO') else (AMAR if str(row[0].value).startswith('PROVÁVEL') else VERM)

ws = wb.create_sheet('CARREFOUR LOJAS')
ls = []
for g, _, rel, ev, r in car:
    if g: continue
    for x in sorted(lojas[r['cod']], key=lambda x: x['loja']):
        u = ult.get((r['cod'], x['loja']))
        ls.append([r['cod'], x['loja'], x['nome'], x['fant'], x['cnpj'], raiz(x['cnpj']), RAIZ_GRUPO.get(raiz(x['cnpj']), 'outra raiz'),
                   x['uf'], x['mun'], f"{x['grp']} {grp_nome.get(x['grp'], '')}".strip(), seg_nome.get(x['seg'], x['seg']),
                   vend_nome.get(x['vend'], x['vend']), u[0] if u else None, u[1] if u else ''])
aba(ws, ['CÓDIGO', 'LOJA', 'RAZÃO SOCIAL', 'NOME FANTASIA', 'CNPJ', 'RAIZ', 'EMPRESA DO GRUPO', 'UF', 'MUNICÍPIO', 'GRUPO DE VENDAS',
         'SEGMENTO', 'VENDEDOR (CADASTRO)', 'ÚLTIMA NOTA', 'Nº DA NOTA'], ls)

ws = wb.create_sheet('MESMO NOME')
ls, cores = [], []
for k, (ver, _, n, rs) in enumerate(grupos_nome, 1):
    for r in rs:
        ls.append([k, n, ver, r['raiz_nome'], r['obs']] + linha(r)); cores.append(ver)
aba(ws, ['Nº DO GRUPO', 'NOME (NORMALIZADO)', 'VEREDITO', 'RAIZ DO CNPJ DAS LOJAS COM ESTE NOME', 'OBSERVAÇÃO DO CÓDIGO'] + CAB, ls)
for row, ver in zip(ws.iter_rows(min_row=2), cores):
    row[2].fill = VERDE if ver.startswith(('MESMA', 'PROVÁVEL')) else (VERM if ver.startswith('HOMÔNIMO') else AMAR)

ws = wb.create_sheet('MESMA RAIZ')
ls = []
for k, (_, rz, rs) in enumerate(grupos_raiz, 1):
    nomes_dif = len({princ[r['cod']][0] for r in rs}) > 1
    for r in rs: ls.append([k, rz, 'NOMES DIFERENTES' if nomes_dif else 'MESMO NOME'] + linha(r))
aba(ws, ['Nº DO GRUPO', 'RAIZ DO CNPJ', 'NOME'] + CAB, ls)
wb.save(SAI)
print('carrefour', len(car), '(do grupo', sum(1 for t in car if t[0] == 0), ') | mesmo nome', len(grupos_nome), 'grupos:',
      collections.Counter(g[0].split(':')[0] for g in grupos_nome), '| mesma raiz', len(grupos_raiz))
