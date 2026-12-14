"""Confere STATUS AUTOPEL / ÚLTIMA COMPRA / VENDEDOR (CADASTRO) de uma lista tirada das abas FINAL (10/12/2026).

A lista tem as colunas das abas FINAL (F = CNPJ, H = CNPJ de referência, W = STATUS AUTOPEL, Y = ÚLTIMA COMPRA AUTOPEL,
Z = VENDEDOR (CADASTRO), AA = COMO FOI ACHADO), lidas pelo cabeçalho.
Vínculo de cada linha (o mesmo que o motor de 16/11 já achou, descrito na AA):
  - raiz do CNPJ da F e da H;
  - o cliente citado na AA ("nome do cliente: X", "produto personalizado: X", "grupo do ERP: X"...): a razão X é procurada
    no cadastro e no ultimo faturamento, e a raiz do CNPJ dela entra no vínculo.
Datas (compra = nota com valor > 0), do mais novo para o mais velho:
  - FAT - SQL.csv (notas da semana), Pedidos emitidos (pedido com nota fiscal e data de faturamento), Ultimo faturamento.
  - Pedido em aberto ou sem nota NÃO conta como compra (só aparece numa coluna de aviso).
Vendedor (cadastro) = vendedor do Clientes - SQL do cliente da compra mais recente; o nome sai do Ultimo faturamento
(código → nome). Status: ATIVO se a última compra tem menos de 360 dias; INATIVO se mais velha ou só cadastro;
NÃO É CLIENTE se nem cadastro nem compra.
Uso: python confere_lista_status.py LISTA.xlsx SAIDA.tsv [DD/MM/AAAA hoje]
Os CSVs vêm de AUTOPEL_TOTVS_CSV (pasta CSV\\) e AUTOPEL_TOTVS_PEDIDOS (pasta Pedidos emitidos\\).
A saída tem nomes de clientes e vendedores: fica fora do git."""
import csv, glob, os, re, sys, datetime as dt
import openpyxl

RAIZ_TOTVS = os.environ.get('AUTOPEL_TOTVS', '')  # pasta RELATORIOS TOTVS (local)
PASTA = os.environ.get('AUTOPEL_TOTVS_CSV') or os.path.join(RAIZ_TOTVS, 'CSV')
PEDIDOS = os.environ.get('AUTOPEL_TOTVS_PEDIDOS') or os.path.join(RAIZ_TOTVS, 'Pedidos emitidos')
LISTA, SAIDA = sys.argv[1], sys.argv[2]
HOJE = dt.datetime.strptime(sys.argv[3], '%d/%m/%Y').date() if len(sys.argv) > 3 else dt.date.today()
FORA = ('INATIVOS', 'CLIENTE SEM COMPRA', 'REPRESENTANTE', 'VENDA ENCERRADA')

dig = lambda s: re.sub(r'\D', '', s or '')
TIPO = r'\b(LTDA|S/?A|S\.A\.?|SA|EIRELI|ME|EPP|CIA|COMERCIO|COM|DE|DA|DO|DOS|DAS|E|&)\b'
norm = lambda s: re.sub(r'\s+', ' ', re.sub(TIPO, ' ', re.sub(r'[^A-Z0-9& ]', ' ', (s or '').upper()))).strip()


def ler(path, pula=1):
    with open(path, encoding='utf-8-sig', errors='replace', newline='') as f:
        r = csv.reader(f, delimiter=';')
        for _ in range(pula): next(r, None)
        cab = [c.strip() for c in next(r)]
        for lin in r:
            yield cab, [c.strip() for c in lin]


def data(s):
    s = (s or '').strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%Y%m%d'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None


def valor(s):
    s = (s or '').strip().replace('.', '').replace(',', '.') if ',' in (s or '') else (s or '').strip()
    try: return float(s)
    except ValueError: return 0.0


# --- cadastro: cliente (código+loja) -> raiz, razão, vendedor
cad, por_nome = {}, {}
for cab, l in ler(os.path.join(PASTA, 'Clientes - SQL.csv')):
    if len(l) < 6: continue
    k = (l[0], l[1]); cnpj = dig(l[4])
    cad[k] = {'raiz': cnpj[:8] if len(cnpj) == 14 else '', 'razao': l[2], 'vend': l[5]}
    por_nome.setdefault(norm(l[2]), set()).add(k)
# --- ultimo faturamento: última nota por cliente + nome do vendedor por código
compras, nome_vend = {}, {}   # raiz -> lista de (data, cliente, fonte)
def soma(raiz, d, k, fonte):
    if raiz and d: compras.setdefault(raiz, []).append((d, k, fonte))
for cab, l in ler(os.path.join(PASTA, 'Ultimo faturamento - SQL.csv')):
    if len(l) < 26: continue
    k = (l[0], l[1]); cnpj = dig(l[2])
    if l[14]: nome_vend[l[14]] = l[15]
    if k not in cad: cad[k] = {'raiz': cnpj[:8] if len(cnpj) == 14 else '', 'razao': l[5], 'vend': ''}
    por_nome.setdefault(norm(l[5]), set()).add(k)
    if valor(l[25]) > 0: soma(cnpj[:8] if len(cnpj) == 14 else cad[k]['raiz'], data(l[24]), k, 'ultimo fat')
# --- notas da semana
for cab, l in ler(os.path.join(PASTA, 'FAT - SQL.csv')):
    if len(l) < 20: continue
    cnpj = dig(l[6])
    nome_vend.setdefault(l[4], l[5])
    if valor(l[19]) > 0: soma(cnpj[:8], data(l[1]), (l[2], l[3]), 'FAT semana')
# --- pedidos emitidos já faturados (nota fiscal + data de faturamento)
for p in glob.glob(os.path.join(PEDIDOS, '*.csv')):
    for cab, l in ler(p):
        if len(l) < 29: continue
        d = data(l[27]); cnpj = dig(l[12]); nome_vend.setdefault(l[16], l[17])
        if l[28] and d and d.year > 1900 and valor(l[26]) > 0: soma(cnpj[:8], d, (l[10], l[11]), 'pedido faturado')
# --- pedidos em aberto (só aviso)
abertos = {}
for cab, l in ler(os.path.join(PASTA, 'Pedidos abertos - SQL.csv')):
    if len(l) < 13: continue
    r = dig(l[4])[:8]; d = data(l[11])
    if r and d and (r not in abertos or d > abertos[r]): abertos[r] = d

pessoa = lambda c: bool(c) and c.strip('0') != '' and not any(x in nome_vend.get(c, '').upper() for x in FORA)


def vend_carteira(clientes, raizes_rede):
    """Sem compra: o vendedor (pessoa) mais comum no cadastro dos clientes da raiz da rede; depois dos outros clientes."""
    import collections
    for grupo in ([k for k in clientes if cad[k]['raiz'] in raizes_rede], list(clientes)):
        c = collections.Counter(cad[k]['vend'] for k in grupo if pessoa(cad[k]['vend']))
        if c: return c.most_common(1)[0][0], len(c)
    # ninguém com carteira de pessoa: mostra a carteira do cadastro como está (INATIVOS, VENDA ENCERRADA...)
    c = collections.Counter(cad[k]['vend'] for k in clientes if cad[k]['vend'] and cad[k]['vend'].strip('0'))
    return (c.most_common(1)[0][0], len(c)) if c else ('', 0)


# --- a lista
wb = openpyxl.load_workbook(LISTA, read_only=True); ws = wb.worksheets[0]
linhas = list(ws.iter_rows(values_only=True)); wb.close()
cab = [str(c or '').strip().upper() for c in linhas[0]]
col = lambda nome: next(i for i, c in enumerate(cab) if c.startswith(nome))
cF, cH, cW, cY, cZ, cAA = col('CNPJ'), col('CNPJ DE REFER'), col('STATUS AUTOPEL'), col('ÚLTIMA COMPRA'), col('VENDEDOR'), col('COMO FOI')
cB = col('NOME FANTASIA')
out = []
for n, l in enumerate(linhas[1:], start=2):
    if not l[cB]: continue
    raizes = {dig(str(l[c] or ''))[:8] for c in (cF, cH)} - {''}
    raizes_rede = set(raizes)
    aa = str(l[cAA] or '')
    m = re.match(r'[^:]+:\s*(.+?)(?:\s+–|\s+\(|$)', aa)
    citado = m.group(1).strip() if m and not aa.startswith('CNPJ') else ''
    clientes = set()
    if citado:
        for k in por_nome.get(norm(citado), ()):
            clientes.add(k)
            if cad[k]['raiz']: raizes.add(cad[k]['raiz'])
    for k, v in cad.items():
        if v['raiz'] in raizes: clientes.add(k)
    cs = sorted((c for r in raizes for c in compras.get(r, [])), reverse=True)
    if cs:
        d, k, fonte = cs[0]
        vcod = cad.get(k, {}).get('vend', '')
        if not pessoa(vcod):  # carteira que não é pessoa: tenta os outros compradores, depois o cadastro da raiz
            v2 = next((cad.get(k2, {}).get('vend', '') for _, k2, _ in cs if pessoa(cad.get(k2, {}).get('vend', ''))), '')
            vcod = v2 or vend_carteira(clientes, raizes_rede)[0] or vcod
        status = 'ATIVO' if (HOJE - d).days < 360 else 'INATIVO'
        cli = cad.get(k, {}).get('razao', '') + f' ({k[0]}/{k[1]})'
    else:
        d, fonte, cli = None, '', ''
        vcod, nv = vend_carteira(clientes, raizes_rede)
        status = 'INATIVO' if clientes else 'NÃO É CLIENTE'
    vend = nome_vend.get(vcod, vcod) if vcod else ''
    y_ant = l[cY].date() if isinstance(l[cY], dt.datetime) else data(str(l[cY] or ''))
    if y_ant and (d is None or y_ant > d):  # nota das bases de faturamento que o relatório não traz: fica
        d, fonte, cli = y_ant, 'bases de faturamento (data que já estava)', cli or '(da gravação anterior)'
        status = 'ATIVO' if (HOJE - d).days < 360 else 'INATIVO'
    ab = max((abertos[r] for r in raizes if r in abertos), default=None)
    difs = []
    if status != str(l[cW] or '').strip(): difs.append('STATUS')
    if d != y_ant: difs.append('DATA')
    if (vend or '').strip().upper() != str(l[cZ] or '').strip().upper(): difs.append('VENDEDOR')
    todas = sorted({nome_vend.get(cad[k]['vend'], cad[k]['vend']) + f" [{cad[k]['razao'][:30]}]" for k in clientes if cad[k]['vend']})
    out.append([n, l[cB], l[cW] or '', status, y_ant.strftime('%d/%m/%Y') if y_ant else '', d.strftime('%d/%m/%Y') if d else '',
                fonte, cli, l[cZ] or '', vend, ab.strftime('%d/%m/%Y') if ab else '', len(clientes), ','.join(sorted(raizes)), ' / '.join(difs), ' | '.join(todas)])

with open(SAIDA, 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['linha', 'rede', 'W antes', 'W novo', 'Y antes', 'Y novo', 'fonte da data', 'cliente da compra', 'Z antes',
                'Z novo', 'pedido em aberto', 'clientes ligados', 'raizes', 'diferenças', 'carteiras no cadastro'])
    w.writerows(out)
import collections
print(len(out), 'linhas;', collections.Counter(r[3] for r in out), '; com diferença:',
      collections.Counter(x for r in out for x in r[-2].split(' / ') if x))
