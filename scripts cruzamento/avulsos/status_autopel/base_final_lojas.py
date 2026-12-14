"""Monta a "base FINAL" de uma lista de redes (aba tirada das abas FINAL): uma linha por cadastro do TOTVS
(código + loja) ligado a cada rede, com os dados internos do relatório ULTIMO FATURAMENTO CLIENTE (14/12/2026).

Vínculo de cada rede (o mesmo da conferência de 10/12, `confere_lista_status.py`):
  - raiz do CNPJ das colunas CNPJ e CNPJ DE REFERÊNCIA;
  - o cliente citado na coluna COMO FOI ACHADO (a razão social dele no cadastro) e a raiz do CNPJ dele;
  - NÃO entram as outras lojas do mesmo código: há código reaproveitado (o de uma loja de calçados tinha lojas de um
    restaurante). Loja só entra pela raiz do CNPJ ou pela razão citada.
Colunas da saída (cabeçalho da aba base FINAL): COD_CLIENT, LOJA, CNPJ, Grp.Vendas, GRUP VENDA, Nome, N Fantasia, COD. SEG,
DESC. SEG, COD VEND., VENDEDOR, DT_FAT, SITUAÇÃO, SIT DETALHADO.
  - dados do Ultimo faturamento; cadastro que só existe no Clientes - SQL usa o cadastro (descrições pelos códigos);
  - DT_FAT = última nota com valor > 0 da loja: Ultimo faturamento, FAT da semana e Pedidos emitidos já faturados;
  - SITUAÇÃO / SIT DETALHADO: ver `situacao()`.
  - cadastro ligado a duas redes entra uma vez só, na primeira rede da lista (decisão do usuário, 14/12);
  - DT_FAT também olha as bases de faturamento (pasta Legacy), pela saída do `ultima_nota_loja.py` (BASES.tsv).
  - vínculos conferidos à mão (franqueados, outros CNPJs da marca, compradores de produto personalizado com o nome da
    rede): `dados/base_final_extras.json` (local), por linha da lista.
Uso: python base_final_lojas.py LISTA.xlsx SAIDA.tsv [DD/MM/AAAA hoje] [BASES.tsv]
A saída tem nomes e CNPJs de clientes: fica fora do git."""
import csv, glob, os, re, sys, datetime as dt, collections
import openpyxl

RAIZ_TOTVS = os.environ.get('AUTOPEL_TOTVS', '')  # pasta RELATORIOS TOTVS (local)
PASTA = os.environ.get('AUTOPEL_TOTVS_CSV') or os.path.join(RAIZ_TOTVS, 'CSV')
PEDIDOS = os.environ.get('AUTOPEL_TOTVS_PEDIDOS') or os.path.join(RAIZ_TOTVS, 'Pedidos emitidos')
LISTA, SAIDA = sys.argv[1], sys.argv[2]
HOJE = dt.datetime.strptime(sys.argv[3], '%d/%m/%Y').date() if len(sys.argv) > 3 else dt.date.today()

dig = lambda s: re.sub(r'\D', '', s or '')
TIPO = r'\b(LTDA|S/?A|S\.A\.?|SA|EIRELI|ME|EPP|CIA|COMERCIO|COM|DE|DA|DO|DOS|DAS|E|&)\b'
norm = lambda s: re.sub(r'\s+', ' ', re.sub(TIPO, ' ', re.sub(r'[^A-Z0-9& ]', ' ', (s or '').upper()))).strip()


def ler(path, pula=1):
    with open(path, encoding='utf-8-sig', errors='replace', newline='') as f:
        r = csv.reader(f, delimiter=';')
        for _ in range(pula): next(r, None)
        next(r, None)
        for lin in r:
            yield [c.strip() for c in lin]


def data(s):
    s = (s or '').strip()[:10]
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%Y%m%d'):
        try: return dt.datetime.strptime(s, f).date()
        except ValueError: pass
    return None


def valor(s):
    s = (s or '').strip()
    s = s.replace('.', '').replace(',', '.') if ',' in s else s
    try: return float(s)
    except ValueError: return 0.0


def fmt_cnpj(d):
    if len(d) == 14: return f'{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}'
    if len(d) == 11: return f'{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}'
    return d


# --- cadastro (Clientes - SQL): Codigo;Loja;Nome;N Fantasia;CNPJ/CPF;Vendedor;...;Grp.Vendas(13);Segmento 1(14)
cad = {}
for l in ler(os.path.join(PASTA, 'Clientes - SQL.csv')):
    if len(l) < 15: continue
    cad[(l[0], l[1])] = {'cnpj': dig(l[4]), 'nome': l[2], 'fant': l[3], 'vend': l[5], 'grp': l[13], 'seg': l[14]}
# --- ultimo faturamento: COD_CLIENT;LOJA;CNPJ;Grp.Vendas;Descricao;Nome;N Fantasia;...;Segmento 1(12);Descricao(13);
#     Codigo(14);Nome(15);Nome Reduzid(16);...;NFISCAL(23);DT_FAT(24);VLR_TOTAL(25)
uf, desc_grp, desc_seg, nome_vend = {}, {}, {}, {}
for l in ler(os.path.join(PASTA, 'Ultimo faturamento - SQL.csv')):
    if len(l) < 26: continue
    uf[(l[0], l[1])] = l
    if l[3]: desc_grp[l[3]] = l[4]
    if l[12]: desc_seg[l[12]] = l[13]
    if l[14]: nome_vend[l[14]] = l[15]
ult = {}   # (cod, loja) -> última data com valor > 0
def soma(k, d):
    if d and d.year > 1900 and (k not in ult or d > ult[k]): ult[k] = d
for k, l in uf.items():
    if valor(l[25]) > 0: soma(k, data(l[24]))
try:
    for l in ler(os.path.join(PASTA, 'FAT - SQL.csv')):
        if len(l) >= 20 and valor(l[19]) > 0: soma((l[2], l[3]), data(l[1]))
except PermissionError:
    print('AVISO: FAT - SQL.csv bloqueado (sendo gravado pelo TOTVS); notas da semana ficaram de fora')
for p in glob.glob(os.path.join(PEDIDOS, '*.csv')):
    for l in ler(p):
        if len(l) >= 29 and l[28] and valor(l[26]) > 0: soma((l[10], l[11]), data(l[27]))

if len(sys.argv) > 4:
    with open(sys.argv[4], encoding='utf-8') as f:
        for r in csv.DictReader(f, delimiter='\t'): soma((r['COD_CLIENT'], r['LOJA']), data(r['ULTIMA_NOTA_BASES']))
todos = set(cad) | set(uf)
def info(k):
    """Campos do cliente: o Ultimo faturamento manda; o que faltar vem do cadastro."""
    c, u = cad.get(k, {}), uf.get(k)
    if u:
        return {'cnpj': dig(u[2]) or c.get('cnpj', ''), 'grp': u[3] or c.get('grp', ''), 'nome': u[5] or c.get('nome', ''),
                'fant': u[6] or c.get('fant', ''), 'seg': u[12] or c.get('seg', ''), 'vend': c.get('vend') or u[14]}
    return dict(c)
INFO = {k: info(k) for k in todos}
por_raiz, por_nome, por_cod = collections.defaultdict(set), collections.defaultdict(set), collections.defaultdict(set)
for k, v in INFO.items():
    if len(v['cnpj']) == 14: por_raiz[v['cnpj'][:8]].add(k)
    por_nome[norm(v['nome'])].add(k)
    por_cod[k[0]].add(k)


def situacao(d):
    if d is None: return 'INATIVO', 'CADASTRO SEM NOTA'
    dias = (HOJE - d).days
    if dias < 360: return 'ATIVO', f'ATIVO ({dias} dias sem comprar)'
    return 'INATIVO', f'INATIVO ({dias} dias sem comprar)'


# --- a lista
wb = openpyxl.load_workbook(LISTA, read_only=True)
ws = next(w for w in wb.worksheets if w.title.lower().startswith('danilo'))
linhas = list(ws.iter_rows(values_only=True)); wb.close()
cab = [str(c or '').strip().upper() for c in linhas[0]]
col = lambda nome: next(i for i, c in enumerate(cab) if c.startswith(nome))
cB, cF, cH, cAA = col('NOME FANTASIA'), col('CNPJ'), col('CNPJ DE REFER'), col('COMO FOI')
import json
EXTRAS = {}
_ext = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dados', 'base_final_extras.json')
if os.path.exists(_ext):
    EXTRAS = {int(k): v for k, v in json.load(open(_ext, encoding='utf-8')).items() if not k.startswith('_')}
saida, resumo, ja = [], [], {}
for n, l in enumerate(linhas[1:], start=2):
    if not l[cB]: continue
    raizes = {dig(str(l[c] or ''))[:8] for c in (cF, cH)} - {''}
    aa = str(l[cAA] or '')
    m = re.match(r'[^:]+:\s*(.+?)(?:\s+–|\s+\(|$)', aa)
    citado = m.group(1).strip() if m and not aa.startswith('CNPJ') else ''
    ks = set()
    if citado:
        for k in por_nome.get(norm(citado), ()):
            ks.add(k)
            if len(INFO[k]['cnpj']) == 14: raizes.add(INFO[k]['cnpj'][:8])
    for r in EXTRAS.get(n, {}).get('raizes', []): raizes.add(r)
    for r in raizes: ks |= por_raiz.get(r, set())
    rep = [k for k in ks if k in ja]
    for k in sorted(ks):
        if k in ja: continue
        v = INFO[k]; d = ult.get(k); s1, s2 = situacao(d)
        saida.append([k[0], k[1], fmt_cnpj(v['cnpj']), v['grp'], desc_grp.get(v['grp'], ''), v['nome'], v['fant'], v['seg'],
                      desc_seg.get(v['seg'], ''), v['vend'], nome_vend.get(v['vend'], ''), d.strftime('%d/%m/%Y') if d else '',
                      s1, s2, l[cB], n])
        ja.setdefault(k, l[cB])
    resumo.append((n, l[cB], len(ks), sum(1 for k in ks if k in ult), len(rep)))

with open(SAIDA, 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['COD_CLIENT', 'LOJA', 'CNPJ', 'Grp.Vendas', 'GRUP VENDA', 'Nome', 'N Fantasia', 'COD. SEG', 'DESC. SEG',
                'COD VEND.', 'VENDEDOR', 'DT_FAT', 'SITUAÇÃO', 'SIT DETALHADO', 'REDE DA LISTA', 'LINHA DA LISTA'])
    w.writerows(saida)
with open(SAIDA.replace('.tsv', '_resumo.tsv'), 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(['linha', 'rede', 'cadastros', 'com nota', 'já em outra rede']); w.writerows(resumo)
print(len(saida), 'linhas;', sum(1 for r in resumo if r[2] == 0), 'redes sem cadastro;',
      collections.Counter(r[12] for r in saida))
