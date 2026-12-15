import pickle, re, sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
SAIDA = sys.argv[1]
# opcional: contatos.tsv (local, fora do git) = nome | linkedin | email | fonte_email | principal(1/0)
CONT = {}; NOVOS = []
if len(sys.argv) > 2:
    for ln in list(open(sys.argv[2], encoding='utf-8'))[1:]:
        c = ln.rstrip('\n').split('\t')
        if len(c) >= 5: CONT[(c[0].strip().lower(), c[1].strip())] = dict(email=c[2], fonte=c[3], principal=c[4] == '1')
        # pessoa nova achada na base de contatos (Apollo/Lusha): colunas extras rede_chave | cargo | nivel | foco(SIM/'')
        if len(c) >= 9 and c[5]: NOVOS.append(dict(rede=c[5], nome=c[0].strip(), cargo=c[6], link=c[1].strip() or None, nivel=c[7], fontes='base de contatos (' + c[3] + ')', conf='', foco=c[8], confianca='CONFIRMADO (base de contatos)'))
cont = lambda p: CONT.get((p['nome'].strip().lower(), (p['link'] or '').strip()), {})  # nome + link: há homônimos em redes diferentes
alvo = pickle.load(open('alvo.pkl', 'rb')); pes = pickle.load(open('pessoas.pkl', 'rb'))
pes = [p for p in pes if not p['nome'].lower().startswith('drogarias ')]
pes += [n for n in NOVOS if n['rede'] in alvo and not any(p['nome'].lower() == n['nome'].lower() and p['rede'] == n['rede'] for p in pes)]
for p in pes:
    p['cargo'] = re.sub(r'\s+', ' ', re.sub(r'\[[^\]]*\]', ' ', p['cargo'])).strip(' ;,-–')
    if p['nivel'] == 'OUTROS': p['nivel'] = 'COORDENAÇÃO / COMPRADOR'
NIV = ['CEO / SÓCIO', 'DIRETORIA', 'GERÊNCIA', 'COORDENAÇÃO / COMPRADOR']
ordem = sorted(alvo, key=lambda k: (-(alvo[k]['lojas'] or 0), k))
NOMEBONITO = {'FARMÁCIAS ASSOCIADAS (REDE ASSOCIATIVISTA)': 'Farmácias Associadas (rede associativista)', 'DROGARIA CATARINENSE / PREÇO POPULAR (CLAMED)': 'Clamed (Drogaria Catarinense / Preço Popular)',
  'D1000 (DROGASMIL / TAMOIO / ROSÁRIO)': 'd1000 (Drogasmil / Tamoio / Rosário)', 'SANTO REMÉDIO (+ FLEXFARMA / FARMABEM)': 'Grupo Tapajós – Santo Remédio (+ Flexfarma / Farmabem)',
  'PMP DROGARIA ( PRECO MAIS POPULAR)': 'PMP Drogaria (Preço Mais Popular)', 'PEDPHARMA; REDEBELLA': 'Pedpharma / Redebella'}
def bonito(k): return NOMEBONITO.get(k) or ' '.join(w if w in ('UAI', 'PMP', 'D1000') else w.capitalize() for w in k.lower().split()).replace('Ã', 'ã')
def tipo(k): return 'Rede própria' if alvo[k]['tipo'].startswith('REDE') else 'Associação / franquia'
def ultima(k):
    a = alvo[k]; ds = [x for x in (a.get('ult_raiz'), a.get('ult_vf'), a.get('ult_vf_rede')) if x]
    if ds: return max(ds).strftime('%d/%m/%Y')
    return 'nunca comprou' if a['st_mapa'] == 'NÃO É CLIENTE' else 'cadastrada, sem nota'
C = dict(tit='115E7D', petro='0D647F', ciano='0290B7', cinza='7D7D7D', zebra='F2F2F2', branco='FFFFFF')
F = lambda c: PatternFill('solid', fgColor=c)
fino = Side(style='thin', color='BFBFBF'); borda = Border(left=fino, right=fino, top=fino, bottom=fino)
fonte = lambda **k: Font(name='Verdana', size=k.pop('size', 9), **k)
wb = Workbook()
# ---------- RESUMO ----------
ws = wb.active; ws.title = 'RESUMO POR REDE'
ws['A1'] = 'FARMÁCIAS INATIVAS E NÃO CLIENTES – DECISORES MAPEADOS'; ws['A1'].font = fonte(size=14, bold=True, color=C['tit'])
tot_l = sum(alvo[k]['lojas'] or 0 for k in ordem); nin = sum(1 for k in ordem if alvo[k]['st_mapa'] == 'INATIVO')
ws['A2'] = (f'{len(ordem)} redes ({nin} inativas, {len(ordem)-nin} não clientes) · {tot_l:,} lojas · {len(pes)} decisores · '
            f'{sum(1 for p in pes if p["foco"])} com foco Autopel (compras, suprimentos, logística)').replace(',', '.')
ws['A2'].font = fonte(size=10, color=C['petro'])
ws['A3'] = 'Status conferido em 15/12/2026 pela raiz do CNPJ nos relatórios do TOTVS do dia: nenhuma rede tem compra nos últimos 360 dias. Nomes = "Nome – cargo"; ★ = foco Autopel.'
ws['A3'].font = fonte(size=8, italic=False, color=C['cinza'])
cab = ['Nº', 'REDE', 'TIPO', 'UF', 'Nº DE LOJAS', 'STATUS AUTOPEL', 'ÚLTIMA COMPRA', 'Nº DE DECISORES', 'COM FOCO AUTOPEL', 'CARGOS MAPEADOS'] + NIV
for j, c in enumerate(cab, 1):
    x = ws.cell(5, j, c); x.font = fonte(bold=True, color=C['branco']); x.fill = F(C['tit']); x.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center'); x.border = borda
for i, k in enumerate(ordem, 1):
    r = 5 + i; ps = [p for p in pes if p['rede'] == k]
    ps.sort(key=lambda p: (NIV.index(p['nivel']), p['foco'] != 'SIM', p['nome']))
    cargos = []
    for p in ps:
        c = re.sub(r'\s*\(.*?\)\s*', ' ', p['cargo']).strip(); c = re.split(r'\s+(?:na|no|da|do|em|at|@|\||-|–|,)\s+', c)[0].strip(' ,;-–')
        if c and c.lower() not in [x.lower() for x in cargos]: cargos.append(c)
    a = alvo[k]
    vals = [i, bonito(k), tipo(k), a['uf'], a['lojas'], a['st_mapa'], ultima(k), len(ps), sum(1 for p in ps if p['foco']), '; '.join(cargos)]
    for nv in NIV:
        vals.append('\n'.join(('★ ' if p['foco'] else '') + p['nome'] + ' – ' + re.sub(r'\s+', ' ', p['cargo']) for p in ps if p['nivel'] == nv) or '—')
    for j, v in enumerate(vals, 1):
        x = ws.cell(r, j, v); x.font = fonte(); x.border = borda
        x.alignment = Alignment(wrap_text=True, vertical='top', horizontal='center' if j in (1, 4, 5, 6, 7, 8, 9) else 'left')
        if i % 2 == 0: x.fill = F(C['zebra'])
    st = ws.cell(r, 6); st.fill = F(C['petro'] if a['st_mapa'] == 'INATIVO' else C['cinza']); st.font = fonte(bold=True, color=C['branco'])
    ws.cell(r, 2).font = fonte(bold=True, color=C['tit']); ws.cell(r, 5).number_format = '#,##0'
rt = 6 + len(ordem)
ws.cell(rt, 2, 'TOTAL').font = fonte(bold=True)
for j, v in ((5, tot_l), (8, len(pes)), (9, sum(1 for p in pes if p['foco']))):
    x = ws.cell(rt, j, v); x.font = fonte(bold=True); x.alignment = Alignment(horizontal='center'); x.number_format = '#,##0'
for j, w in enumerate([5, 30, 13, 5, 9, 14, 15, 12, 12, 40, 38, 42, 46, 46], 1): ws.column_dimensions[L(j)].width = w
ws.row_dimensions[5].height = 42; ws.freeze_panes = 'C6'; ws.auto_filter.ref = f'A5:{L(len(cab))}{5+len(ordem)}'
# ---------- DECISORES ----------
wd = wb.create_sheet('DECISORES (1 POR LINHA)')
wd['A1'] = 'DECISORES DAS FARMÁCIAS INATIVAS E NÃO CLIENTES – uma pessoa por linha'; wd['A1'].font = fonte(size=14, bold=True, color=C['tit'])
wd['A2'] = 'CONFIANÇA: CONFIRMADO = empresa atual conferida no perfil ou na base de pessoas por empresa; A CONFERIR = achado na busca, sem conferência; APROXIMADO = cargo só pelo trecho do buscador; NÃO CONFIRMADO = pode ter saído da rede.'
wd['A2'].font = fonte(size=8, color=C['cinza'])
cd = ['REDE', 'TIPO', 'UF', 'Nº DE LOJAS', 'STATUS AUTOPEL', 'NÍVEL', 'NOME', 'CARGO', 'FOCO AUTOPEL', 'LINKEDIN', 'E-MAIL', 'CONFIANÇA', 'FONTE NO MAPA']
for j, c in enumerate(cd, 1):
    x = wd.cell(4, j, c); x.font = fonte(bold=True, color=C['branco']); x.fill = F(C['tit']); x.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center'); x.border = borda
r = 4
for k in ordem:
    ps = sorted([p for p in pes if p['rede'] == k], key=lambda p: (NIV.index(p['nivel']), p['foco'] != 'SIM', p['nome']))
    for p in ps:
        r += 1; a = alvo[k]
        vals = [bonito(k), tipo(k), a['uf'], a['lojas'], a['st_mapa'], p['nivel'], p['nome'], re.sub(r'\s+', ' ', p['cargo']), p['foco'] or '', p['link'] or 'perfil não localizado', cont(p).get('email', ''), p['confianca'], p['fontes'] + (' · e-mail: ' + cont(p)['fonte'] if cont(p).get('fonte') else '')]
        for j, v in enumerate(vals, 1):
            x = wd.cell(r, j, v); x.font = fonte(); x.border = borda; x.alignment = Alignment(vertical='top', wrap_text=j in (1, 8, 13))
            if r % 2 == 0: x.fill = F(C['zebra'])
        if p['link']:
            h = wd.cell(r, 10); h.hyperlink = p['link']; h.font = fonte(color=C['ciano'], underline='single')
        if cont(p).get('email'):
            h = wd.cell(r, 11); h.hyperlink = 'mailto:' + cont(p)['email']; h.font = fonte(color=C['ciano'], underline='single')
        if p['foco']: wd.cell(r, 9).font = fonte(bold=True, color=C['ciano'])
        st = wd.cell(r, 5); st.font = fonte(bold=True, color=C['petro'] if a['st_mapa'] == 'INATIVO' else C['cinza'])
for j, w in enumerate([30, 13, 5, 9, 14, 20, 26, 48, 9, 40, 34, 15, 34], 1): wd.column_dimensions[L(j)].width = w
wd.freeze_panes = 'H5'; wd.auto_filter.ref = f'A4:{L(len(cd))}{r}'
# ---------- TABELA 32 REDES (principais decisores, com LinkedIn e e-mail) ----------
if CONT:
    wt = wb.create_sheet('TABELA 32 REDES', 0)
    wt['A1'] = 'FARMÁCIAS INATIVAS E NÃO CLIENTES – PRINCIPAIS DECISORES, LINKEDIN E E-MAIL'; wt['A1'].font = fonte(size=14, bold=True, color=C['tit'])
    wt['A2'] = 'Principais decisores por rede (direção e quem compra). ★ = foco Autopel. E-mail corporativo pelo Lusha ou pelo Apollo (tela), 15/12/2026; em branco = não achado nessas bases (o ZoomInfo do plano atual não libera e-mail). Lista completa na aba DECISORES.'
    wt['A2'].font = fonte(size=8, color=C['cinza'])
    ct = ['Nº', 'REDE', 'UF', 'Nº DE LOJAS', 'STATUS AUTOPEL', 'ÚLTIMA COMPRA', 'NOME', 'CARGO', 'FOCO', 'LINKEDIN', 'E-MAIL']
    for j, c in enumerate(ct, 1):
        x = wt.cell(4, j, c); x.font = fonte(bold=True, color=C['branco']); x.fill = F(C['tit']); x.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center'); x.border = borda
    r = 4; nem = 0
    for i, k in enumerate(ordem, 1):
        a = alvo[k]
        ps = sorted([p for p in pes if p['rede'] == k and cont(p).get('principal')], key=lambda p: (NIV.index(p['nivel']), p['foco'] != 'SIM', p['nome'])) or [None]
        for p in ps:
            r += 1
            vals = [i, bonito(k), a['uf'], a['lojas'], a['st_mapa'], ultima(k)] + ([p['nome'], re.sub(r'\s+', ' ', p['cargo']), '★' if p['foco'] else '', p['link'] or 'perfil não localizado', cont(p).get('email', '')] if p else ['sem diretor ou comprador identificado', '', '', '', ''])
            for j, v in enumerate(vals, 1):
                x = wt.cell(r, j, v); x.font = fonte(); x.border = borda; x.alignment = Alignment(vertical='top', wrap_text=j in (2, 8), horizontal='center' if j in (1, 3, 4, 5, 6, 9) else 'left')
                if i % 2 == 0: x.fill = F(C['zebra'])
            wt.cell(r, 2).font = fonte(bold=True, color=C['tit']); wt.cell(r, 4).number_format = '#,##0'
            wt.cell(r, 5).font = fonte(bold=True, color=C['petro'] if a['st_mapa'] == 'INATIVO' else C['cinza'])
            if p and p['link']: h = wt.cell(r, 10); h.hyperlink = p['link']; h.font = fonte(color=C['ciano'], underline='single')
            if p and cont(p).get('email'): nem += 1; h = wt.cell(r, 11); h.hyperlink = 'mailto:' + cont(p)['email']; h.font = fonte(color=C['ciano'], underline='single')
            if p and p['foco']: wt.cell(r, 9).font = fonte(bold=True, color=C['ciano'])
    for j, w in enumerate([5, 30, 5, 9, 14, 15, 28, 46, 6, 42, 36], 1): wt.column_dimensions[L(j)].width = w
    wt.freeze_panes = 'C5'; wt.auto_filter.ref = f'A4:K{r}'; wt.row_dimensions[4].height = 30
    print('tabela 32 redes:', r - 4, 'linhas,', nem, 'e-mails')
# ---------- COMO LER ----------
wc = wb.create_sheet('COMO FOI FEITO')
txt = ['COMO FOI FEITO (15/12/2026)', '',
 'Redes: todas as drogarias do MAPA MERCADO V2 com STATUS AUTOPEL = INATIVO ou NÃO É CLIENTE e com decisores mapeados.',
 '  • 25 redes da aba "Alessandra Dayan VF" (segmento DROGARIA; as mesmas do filtro atual) + 7 redes da aba DECISORES 07.12.2026 que não estão nessa lista',
 '    (Drogão Super, Drogaria Moderna, Drogaria Minas Brasil, Redepharma, A Nossa Drogaria, Farmácia Santa Lúcia, Farmácias Vale Verde), com status da FARMACIA VF.',
 '  • Ficaram de fora as redes ativas (compra nos últimos 360 dias): RD, Pague Menos, DPSP, Panvel, Farma Conde, Indiana, Drogaria Total, Farma Ponte e outras.',
 '  • Lojas REDE (perfumaria, sem confirmação de que é farmácia) também ficou de fora.',
 'Status: conferido de novo em 15/12/2026 pela raiz do CNPJ nos relatórios do TOTVS do dia (Ultimo faturamento e Clientes). Nenhuma rede tem nota com valor nos últimos 360 dias.',
 '  • ÚLTIMA COMPRA = a mais recente entre a raiz do CNPJ no TOTVS de hoje e a data da FARMACIA VF (que inclui associadas e vínculos da rede). Todas têm mais de 360 dias.',
 'Nº de lojas: o da aba Alessandra Dayan VF; para as 7 redes de fora dela, a soma das raízes na FARMACIA VF (Receita).',
 'Decisores: juntados das abas por rede (com conferência da empresa atual em 08 a 14/12), da aba DECISORES 07.12.2026 e das colunas de contatos da Alessandra Dayan VF.',
 '  • A mesma pessoa em mais de uma fonte aparece uma vez (coluna FONTE NO MAPA mostra onde está).',
 '  • FOCO AUTOPEL (★) = cargo de compras, suprimentos, logística, CD, despesas/indiretas, manutenção ou facilities: quem compra ou usa etiqueta, bobina e embalagem.',
 '  • Antes da abordagem, confirmar no LinkedIn os nomes marcados A CONFERIR, APROXIMADO ou NÃO CONFIRMADO.']
if CONT: txt += ['E-mails (15/12/2026): só dos principais decisores, pelo Lusha (busca pelo link do LinkedIn; revelado só quando a pessoa está na rede certa; confiança A+).',
 '  • Apollo (plano gratuito) não libera enriquecimento de pessoas; ZoomInfo acha a pessoa mas o plano não libera o e-mail.',
 '  • E-mail em branco = não achado nessas bases. Antes de um envio em massa, validar os e-mails.']
for i, t in enumerate(txt, 1):
    x = wc.cell(i, 1, t); x.font = fonte(size=12 if i == 1 else 10, bold=i == 1, color=C['tit'] if i == 1 else '000000')
wc.column_dimensions['A'].width = 160
wb.save(SAIDA); print('ok', r - 4, 'pessoas;', len(ordem), 'redes')
