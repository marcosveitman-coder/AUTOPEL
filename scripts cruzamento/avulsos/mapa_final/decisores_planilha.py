"""Decisores (CEO, diretor/gerente de compras, diretor/gerente de supply) de uma lista de redes de farmácia (07/12/2026).
Entrada: TSV local de candidatos (rede, alvo, nome, link, cargo, fonte), montado com o que já estava na Alessandra Dayan VF
(P:AD) e com a busca pública "site:br.linkedin.com/in "<rede>" + cargos" (Firecrawl). O TSV tem nomes: fica fora do git.
Saída: planilha com 3 abas: RESUMO (rede × 5 cargos pedidos: achado / não achado), DECISORES (uma linha por pessoa, com link)
e COMO FOI FEITO.
Uso: python decisores_planilha.py "<cand.tsv>" "<saida.xlsx>" """
import sys, csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

ENT, SAI = sys.argv[1:3]
# lista do pedido (prioridade, rede, lojas, UF/região) — nome curto usado no TSV na 1ª coluna
REDES = [
    ('P1', 'Drogal', 'Drogal', '400', 'Interior de SP (e MG)'),
    ('P1', 'Nissei', 'Drogarias Nissei', '470', 'PR, SC, SP'),
    ('P1', 'Drogaria Total', 'Drogaria Total', '668', 'A confirmar'),
    ('P1', 'd1000', 'Rede d1000 (Profarma)', '276', 'RJ, DF, Centro-Oeste'),
    ('P1', 'Venâncio', 'Drogaria Venâncio', '150', 'RJ'),
    ('P2', 'Farma Ponte', 'Farma Ponte', 'a confirmar', 'SP'),
    ('P2', 'Drogão Super', 'Drogão Super', 'a confirmar', 'SP'),
    ('P2', 'Drogaria Moderna', 'Drogaria Moderna', 'a confirmar', 'RJ'),
    ('P2', 'Minas Brasil', 'Drogaria Minas Brasil', 'a confirmar', 'MG'),
    ('P2', 'Tapajós', 'Grupo Tapajós', '125', 'AM, PA (Norte)'),
    ('P2', 'Redepharma', 'Redepharma', '96', 'PB (Nordeste)'),
    ('P3', 'A Nossa Drogaria', 'A Nossa Drogaria', 'a confirmar', 'RJ'),
    ('P3', 'Santa Lúcia (ES)', 'Farmácia Santa Lúcia', 'a confirmar', 'ES'),
    ('P3', 'Vale Verde', 'Farmácias Vale Verde', 'a confirmar', 'PR'),
    ('P3', 'Lojas Rede', 'Lojas REDE', '70', 'A confirmar'),
]
CARGOS = ['CEO', 'Diretor de compras', 'Diretor de supply', 'Gerente de compras', 'Gerente de supply']


def cargo_pedido(alvo, cargo):
    """Encaixa a pessoa num dos 5 cargos pedidos; o resto fica como 'Outro decisor'."""
    a, c = alvo.lower(), cargo.lower()
    if 'ceo' in a or 'presidente' in a or 'sócio-diretor' in a:
        return 'CEO'
    sup = any(k in a or k in c for k in ('supply', 'suprimento', 'logística', 'almoxarifado'))
    com = any(k in a for k in ('compras', 'comercial'))
    if a.startswith('diretor') and 'supply' in c:
        return 'Diretor de supply'
    if a.startswith('diretor') and com:
        return 'Diretor de compras'
    if a.startswith('gerente') and 'supply' in a:
        return 'Gerente de supply'
    if a.startswith('gerente') and 'compras' in a:
        return 'Gerente de compras'
    if a.startswith('gerente') and sup:
        return 'Gerente de supply'
    return 'Outro decisor'


linhas = list(csv.DictReader(open(ENT, encoding='utf-8'), delimiter='\t'))
por_rede = {}
for r in linhas:
    r['pedido'] = cargo_pedido(r['alvo'], r['cargo'])
    r['nivel'] = ('Confirmado no perfil (17/11)' if 'conferido' in r['fonte'].lower()
                  else 'Cargo atual (busca na conta do LinkedIn)' if 'na conta' in r['fonte'].lower()
                  else 'Notícia (sem perfil achado)' if r['fonte'].startswith('notícia')
                  else 'Aproximado' if 'aproximado' in r['fonte'].lower()
                  else 'Trecho do LinkedIn (conferir)')
    r['mapa'] = 'Sim' if r['fonte'].startswith('MAPA') else 'Não'
    por_rede.setdefault(r['rede'], []).append(r)

wb = openpyxl.Workbook()
AZ, BR = PatternFill('solid', fgColor='1F3864'), Font(bold=True, color='FFFFFF', name='Calibri')
VERDE, AMAR, CINZA = PatternFill('solid', fgColor='E2EFDA'), PatternFill('solid', fgColor='FFF2CC'), PatternFill('solid', fgColor='EDEDED')
fino = Side(style='thin', color='BFBFBF')
B = Border(left=fino, right=fino, top=fino, bottom=fino)


def cab(ws, linha, nomes, larg):
    for j, (n, w) in enumerate(zip(nomes, larg), 1):
        c = ws.cell(linha, j, n); c.fill = AZ; c.font = BR; c.border = B
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w


# RESUMO
ws = wb.active; ws.title = 'RESUMO'
ws['A1'] = 'Decisores das 15 redes de farmácia — o que já tínhamos e o que foi achado no LinkedIn (07/12/2026)'
ws['A1'].font = Font(bold=True, size=13)
ws['A2'] = ('Cada célula mostra o nome achado para o cargo pedido. Verde = achado; amarelo = só pessoa próxima do cargo '
            '(outro decisor da área); cinza = ninguém público. Links e detalhes na aba DECISORES.')
cab(ws, 4, ['#', 'Prior.', 'Rede / Grupo', 'Lojas', 'UF / Região'] + CARGOS + ['Outros decisores', 'Já no MAPA'],
    [4, 7, 24, 11, 20, 24, 24, 24, 24, 24, 34, 11])
for i, (pr, chave, nome, lojas, uf) in enumerate(REDES, 1):
    pes = por_rede.get(chave, [])
    lin = [i, pr, nome, lojas, uf]
    for cg in CARGOS:
        lin.append('; '.join(p['nome'] for p in pes if p['pedido'] == cg))
    lin.append('; '.join(f"{p['nome']} ({p['alvo']})" for p in pes if p['pedido'] == 'Outro decisor'))
    lin.append(str(sum(p['mapa'] == 'Sim' for p in pes)) + ' de ' + str(len(pes)))
    for j, v in enumerate(lin, 1):
        c = ws.cell(4 + i, j, v); c.border = B; c.alignment = Alignment(wrap_text=True, vertical='top')
        if 6 <= j <= 10:
            c.fill = VERDE if v else (AMAR if lin[10] else CINZA)
ws.freeze_panes = 'D5'
n_ach = {cg: sum(1 for _, k, *_ in REDES if any(p['pedido'] == cg for p in por_rede.get(k, []))) for cg in CARGOS}
r0 = 5 + len(REDES) + 1
ws.cell(r0, 3, 'Redes com o cargo achado').font = Font(bold=True)
for j, cg in enumerate(CARGOS, 6):
    ws.cell(r0, j, f'{n_ach[cg]} de {len(REDES)}').font = Font(bold=True)

# DECISORES
ws2 = wb.create_sheet('DECISORES')
cab(ws2, 1, ['Prior.', 'Rede / Grupo', 'Cargo pedido (mais próximo)', 'Nome', 'LinkedIn', 'Cargo (como aparece)', 'Confiança',
             'Já estava no MAPA (Alessandra Dayan VF)', 'Fonte'], [7, 24, 22, 28, 50, 60, 26, 16, 26])
ordem = {k: (pr, nome, i) for i, (pr, k, nome, _, _) in enumerate(REDES)}
lin = 2
for r in sorted(linhas, key=lambda r: (ordem[r['rede']][2], (CARGOS + ['Outro decisor']).index(r['pedido']))):
    pr, nome, _ = ordem[r['rede']]
    vals = [pr, nome, r['pedido'], r['nome'], '' if r['link'] == '-' else r['link'], r['cargo'], r['nivel'], r['mapa'], r['fonte']]
    for j, v in enumerate(vals, 1):
        c = ws2.cell(lin, j, v); c.border = B; c.alignment = Alignment(wrap_text=True, vertical='top')
    if vals[4]:
        ws2.cell(lin, 5).hyperlink = vals[4]; ws2.cell(lin, 5).font = Font(color='0563C1', underline='single')
    lin += 1
ws2.freeze_panes = 'D2'; ws2.auto_filter.ref = f'A1:I{lin - 1}'

# COMO FOI FEITO
ws3 = wb.create_sheet('COMO FOI FEITO')
txt = [
    'Como foi feito',
    '1. Primeiro, o que já tínhamos: aba "Alessandra Dayan VF" do MAPA MERCADO V2 (colunas P:AD, 5 cargos × Nome/LinkedIn/Cargo) '
    'e as listas de candidatos das buscas de 23–25/11.',
    '2. Depois, busca pública no LinkedIn por rede: site:br.linkedin.com/in "<rede>" + compras / supply / suprimentos / diretor / CEO. '
    'Quando não veio CEO, notícias do setor (Panorama Farmacêutico, Ascoferj, Abradilan) e o site de RI (d1000).',
    '3. Só entrou quem tem a rede no cargo atual do trecho do LinkedIn. Nome de rede genérico (Santa Lúcia, Moderna) foi conferido '
    'pela cidade/UF do perfil.',
    'Confiança: "Confirmado no perfil" = aberto e conferido em 17/11; "Trecho do LinkedIn" = cargo lido no resultado da busca, '
    'perfil não aberto (pode estar desatualizado); "Cargo atual" = campo "Atual" da busca de pessoas feita na conta do usuário '
    '(07/12, mais confiável que o trecho público); "Aproximado" = cargo perto do pedido; "Notícia" = nome de matéria, sem perfil achado.',
    'Pontos de atenção: Drogaria Total é rede de associadas (Grupo Total) — o CEO é do grupo; o perfil do diretor comercial da d1000 '
    'traz título antigo (Pague Menos) e o texto diz d1000; o CEO da d1000 tem o perfil com o cargo antigo (Profarma).',
    'Sem ninguém de compras/supply público: Drogão Super, Farma Ponte (só o gestor de compras já no MAPA), A Nossa Drogaria, '
    'Santa Lúcia (ES). Para essas, o caminho é a aba "Pessoas" da página da empresa no LinkedIn, logado na sua conta.',
]
for i, t in enumerate(txt, 1):
    c = ws3.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical='top')
    if i == 1: c.font = Font(bold=True, size=13)
ws3.column_dimensions['A'].width = 140
wb.save(SAI)
print('pessoas', len(linhas), '| por cargo', {cg: n_ach[cg] for cg in CARGOS})
