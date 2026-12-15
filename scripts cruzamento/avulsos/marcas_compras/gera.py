"""Monta a planilha marca -> empresa (CNPJ, UF, filiais, fábricas, funcionários) a partir das escolhas.

Uso: python gera.py SAIDA.xlsx (caminho completo)
Variável AUTOPEL_TOTVS: pasta CSV dos relatórios TOTVS (Clientes e Ultimo faturamento).
"""
import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import sys, os, csv, io, glob, json, pickle, zipfile, datetime, collections as C
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import escolhas

RECEITA = os.environ.get('AUTOPEL_RECEITA') or max(glob.glob(r'C:\dados_receita\*'))
TOTVS = os.environ['AUTOPEL_TOTVS']

M = json.load(open('marcas.json', encoding='utf-8'))
RF = json.load(open('res_forn.json', encoding='utf-8')) if os.path.exists('res_forn.json') else {}
ESC = escolhas.carrega()
fora = set(ESC) - set(M)
assert not fora, fora

E, S = {}, {}
for arq in ('rfb.pkl', 'rfb2.pkl', 'rfb3.pkl'):
    if os.path.exists(arq):
        d = pickle.load(open(arq, 'rb'))
        E.update(d[0])
        S.update(d[1])

with zipfile.ZipFile(os.path.join(RECEITA, 'Municipios.zip')) as z:
    with z.open(z.namelist()[0]) as f:
        MUN = {r[0]: r[1] for r in csv.reader(io.TextIOWrapper(f, 'latin-1'), delimiter=';')}


def digitos(s):
    return ''.join(ch for ch in s if ch.isdigit())


def le_totvs(padrao, chave):
    arq = glob.glob(os.path.join(TOTVS, padrao))[0]
    with open(arq, encoding='utf-8-sig', errors='replace', newline='') as fh:
        linhas = list(csv.reader(fh, delimiter=';'))
    ini = next(i for i, r in enumerate(linhas[:5]) if chave in [c.strip() for c in r])
    cab = [c.strip() for c in linhas[ini]]
    return [dict(zip(cab, r)) for r in linhas[ini + 1:] if len(r) >= len(cab) - 1], cab


CAD, _ = le_totvs('Clientes - SQL.csv', 'CNPJ/CPF')
ULT, cab_ult = le_totvs('Ultimo faturamento - SQL.csv', 'DT_FAT')
col_cnpj = next(c for c in cab_ult if 'CNPJ' in c.upper())

cadastro = {digitos(r['CNPJ/CPF'])[:8] for r in CAD if len(digitos(r['CNPJ/CPF'])) == 14}
ultima = {}
for r in ULT:
    d = digitos(r.get(col_cnpj, ''))
    try:
        dt = datetime.datetime.strptime(r['DT_FAT'].strip(), '%d/%m/%Y').date()
    except ValueError:
        continue
    if len(d) == 14 and dt > ultima.get(d[:8], datetime.date.min):
        ultima[d[:8]] = dt

PORTE = {'01': 'Microempresa', '03': 'Pequeno porte', '05': 'Demais (médio ou grande)'}
CONF = {'C': 'Confirmado', 'P': 'Provável', 'V': 'Conferir', 'A': 'Marca própria Autopel',
        'X': 'Não é marca', 'N': 'Não identificada'}


def fmt(c):
    return f'{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}'


def valida(c):
    def dv(base, pesos):
        r = sum(int(a) * b for a, b in zip(base, pesos)) % 11
        return '0' if r < 2 else str(11 - r)
    p1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    d1 = dv(c[:12], p1)
    return c[12:] == d1 + dv(c[:12] + d1, [6] + p1)


linhas = []
total = sum(v['media'] for v in M.values())
for marca, v in sorted(M.items(), key=lambda kv: (-kv[1]['media'], kv[0])):
    e = ESC.get(marca) or dict(raizes=[], conf='N', func='', obs='')
    raizes = [r for r in e['raizes']]
    for r in raizes:
        assert r in E and r in S and S[r]['ativos'] and S[r]['matriz'], (marca, r)
    forn_raizes = {c[:8] for f in RF.get(marca, []) for c in f[2] if len(c) == 14}
    if raizes and e['conf'] in ('P', 'V') and set(raizes) & forn_raizes:
        e = dict(e, conf='C', obs=(e['obs'] + '; ' if e['obs'] else '') + 'CNPJ confirmado: é fornecedor da marca no cadastro de fornecedores')
    lin = dict(marca=marca, media=v['media'], pct=v['media'] / total if total else 0,
               forn='; '.join(f[0] for f in v['forn'][:2]), conf=CONF[e['conf']], obs=e['obs'],
               func=e['func'], razao='', cnpj='', uf='', mun='', fil=None, ind=None, ufind='', porte='',
               capital=None, outras='', cliente='', fcnpj='', fuf='', verif='')
    top = RF.get(marca) and RF[marca][0]
    if top and top[2]:
        lin['fcnpj'] = ' / '.join(fmt(c) if len(c) == 14 else c for c in top[2])
        rz = top[2][0][:8]
        if rz in S and S[rz]['matriz']:
            lin['fuf'] = S[rz]['matriz'][3]
    if e['conf'] in ('A', 'X'):
        lin['verif'] = 'Não se aplica'
    elif not raizes:
        lin['verif'] = 'Dona da marca não identificada (fornecedor com CNPJ do cadastro)' if forn_raizes else 'Dona da marca não identificada'
    elif set(raizes) & forn_raizes:
        lin['verif'] = 'CNPJ confere com o fornecedor do cadastro'
    elif forn_raizes:
        lin['verif'] = 'Fornecedor é outra empresa (revenda/distribuidor); CNPJ da dona pela Receita'
    else:
        lin['verif'] = 'Fornecedor sem CNPJ no cadastro'
    if raizes:
        r0 = raizes[0]
        mz = S[r0]['matriz']
        assert valida(mz[0]), (marca, mz[0])
        ativos = sum(S[r]['ativos'] for r in raizes)
        ind_ufs = C.Counter()
        for r in raizes:
            ind_ufs.update(S[r]['ind_ufs'])
        lin.update(razao=E[r0][0], cnpj=fmt(mz[0]), uf=mz[3], mun=MUN.get(mz[4], mz[4]), fil=ativos - 1,
                   ind=sum(S[r]['ind'] for r in raizes),
                   ufind=', '.join(f'{u} ({n})' if n > 1 else u for u, n in ind_ufs.most_common()),
                   porte=PORTE.get(E[r0][3], ''),
                   capital=max(float(E[r][2].replace(',', '.') or 0) for r in raizes) or None,
                   outras='; '.join(f"{E[r][0]} ({fmt(S[r]['matriz'][0])})" for r in raizes[1:]))
        compras = [ultima[r] for r in raizes if r in ultima]
        if compras:
            lin['cliente'] = 'Sim, última nota em ' + max(compras).strftime('%d/%m/%Y')
        elif any(r in cadastro for r in raizes):
            lin['cliente'] = 'Cadastrado, sem nota'
        else:
            lin['cliente'] = 'Não achado no cadastro'
    linhas.append(lin)

COLS = [('Nº', None, 6), ('Marca', 'marca', 24), ('Consumo médio mensal (R$)', 'media', 16), ('% do total', 'pct', 9),
        ('Razão social', 'razao', 44), ('CNPJ da matriz', 'cnpj', 20), ('UF', 'uf', 5), ('Município', 'mun', 20),
        ('Filiais ativas', 'fil', 9), ('Fábricas (estimativa)', 'ind', 11), ('UF das fábricas', 'ufind', 22),
        ('Funcionários no Brasil (fonte pública)', 'func', 40), ('Porte na Receita', 'porte', 22),
        ('Capital social (R$)', 'capital', 17), ('Confiança no CNPJ', 'conf', 15), ('Já é cliente Autopel?', 'cliente', 27),
        ('Observação', 'obs', 46), ('Outras empresas somadas', 'outras', 50), ('Fornecedor nas compras', 'forn', 50),
        ('CNPJ do fornecedor (cadastro Protheus)', 'fcnpj', 34), ('UF do fornecedor', 'fuf', 9),
        ('Conferência com o cadastro de fornecedores', 'verif', 44)]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Marcas'
AZUL = PatternFill('solid', fgColor='0D647F')
borda = Border(bottom=Side(style='hair', color='BFBFBF'))
for j, (tit, _, larg) in enumerate(COLS, 1):
    c = ws.cell(1, j, tit)
    c.font = Font(bold=True, color='FFFFFF')
    c.fill = AZUL
    c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.column_dimensions[get_column_letter(j)].width = larg
for i, lin in enumerate(linhas, 1):
    for j, (_, k, _) in enumerate(COLS, 1):
        val = i if k is None else lin[k]
        c = ws.cell(i + 1, j, None if val == '' else val)
        c.border = borda
        if k == 'media':
            c.number_format = '#,##0'
        elif k == 'capital':
            c.number_format = '#,##0'
        elif k == 'pct':
            c.number_format = '0.0%'
        if k in ('func', 'obs'):
            c.alignment = Alignment(wrap_text=True, vertical='top')
        else:
            c.alignment = Alignment(vertical='top')
ws.freeze_panes = 'C2'
ws.auto_filter.ref = f'A1:{get_column_letter(len(COLS))}{len(linhas) + 1}'
ws.row_dimensions[1].height = 32

rs = wb.create_sheet('Resumo')
rs.append(['Confiança no CNPJ', 'Marcas', 'Consumo médio mensal (R$)', '% do total'])
ult = len(linhas) + 1
col = {k: get_column_letter(j) for j, (_, k, _) in enumerate(COLS, 1) if k}
for i, nome in enumerate(CONF.values(), 2):
    rs.append([nome, f'=COUNTIF(Marcas!{col["conf"]}2:{col["conf"]}{ult},A{i})',
               f'=SUMIF(Marcas!{col["conf"]}2:{col["conf"]}{ult},A{i},Marcas!{col["media"]}2:{col["media"]}{ult})',
               f'=C{i}/$C${len(CONF) + 2}'])
n = len(CONF) + 2
rs.append(['Total', f'=SUM(B2:B{n - 1})', f'=SUM(C2:C{n - 1})', f'=SUM(D2:D{n - 1})'])
for r in rs.iter_rows(min_row=2):
    r[2].number_format = '#,##0'
    r[3].number_format = '0.0%'
for c in rs[1]:
    c.font = Font(bold=True, color='FFFFFF')
    c.fill = AZUL
for c in rs[n]:
    c.font = Font(bold=True)
for j, larg in enumerate((26, 10, 26, 12), 1):
    rs.column_dimensions[get_column_letter(j)].width = larg

como = wb.create_sheet('Como ler')
mes = os.path.basename(RECEITA)
TEXTO = [
    ('Marca', 'As 420 marcas da tabela dinâmica da aba "xx" (itens com o filtro "<=90"), da maior para a menor em consumo.'),
    ('Consumo médio mensal', 'Soma da coluna "Total Media" da aba Geral para a marca.'),
    ('Razão social e CNPJ', f'Empresa dona (ou fornecedora) da marca, nos dados abertos da Receita Federal ({mes}). Matriz da primeira empresa do grupo.'),
    ('Filiais ativas', 'Estabelecimentos ativos da empresa (ou das empresas somadas), menos a matriz. Inclui escritórios, depósitos e lojas.'),
    ('Fábricas (estimativa)', 'Estabelecimentos ativos com atividade principal de indústria (CNAE 10 a 33). É uma aproximação: um depósito registrado como indústria conta, e fábrica registrada com outra atividade não conta. Zero costuma indicar importador ou distribuidor.'),
    ('Funcionários no Brasil', 'Número achado em fontes públicas (LinkedIn, imprensa, site, bases de terceiros). Não é oficial e varia conforme a fonte. "Não encontrado" = pesquisado e sem número; vazio = não pesquisado.'),
    ('Porte e capital social', 'Declarados à Receita. Servem de referência de tamanho quando não há número de funcionários.'),
    ('Confirmado', 'O nome da marca é o da empresa, ou o fornecedor das compras é o próprio fabricante, ou a dona da marca é conhecida.'),
    ('Provável', 'Indício forte, sem prova de que a empresa é a dona da marca.'),
    ('Conferir', 'Indício fraco ou mais de uma possibilidade. Confirmar antes de usar.'),
    ('CNPJ do fornecedor', 'CNPJ do primeiro fornecedor da marca nas compras, tirado do cadastro de fornecedores do Protheus (A2_CGC), que é chave numérica: certeza. Mais de um CNPJ = matriz e filiais cadastradas com o mesmo nome.'),
    ('Conferência com o cadastro', 'Compara a raiz do CNPJ escolhida para a marca com os CNPJs dos fornecedores dessa marca. "Confere" = a empresa é fornecedora da marca (marca provável/conferir passou a Confirmado). "Fornecedor é outra empresa" = quem vende à Autopel é revenda ou distribuidor, e o CNPJ da dona vem da Receita.'),
    ('Já é cliente Autopel?', 'Informação extra, pela raiz do CNPJ no cadastro e no último faturamento do TOTVS. Não considera vendas a outras empresas do mesmo grupo que não foram somadas na linha.'),
]
for a, b in TEXTO:
    como.append([a, b])
    como.cell(como.max_row, 1).font = Font(bold=True)
    for c in como[como.max_row]:
        c.alignment = Alignment(wrap_text=True, vertical='top')
como.column_dimensions['A'].width = 24
como.column_dimensions['B'].width = 120

wb.save(sys.argv[1])
cont = C.Counter(l['conf'] for l in linhas)
val = C.Counter()
for l in linhas:
    val[l['conf']] += l['media']
print(len(linhas), 'marcas; consumo mensal total', round(total))
for k in CONF.values():
    print(f'{k}: {cont[k]} ({val[k] / total:.1%})')
print('com CNPJ:', sum(1 for l in linhas if l['cnpj']), 'com funcionários numéricos:',
      sum(1 for l in linhas if any(ch.isdigit() for ch in l['func'])))
print('clientes:', C.Counter(l['cliente'].split(',')[0] for l in linhas))
