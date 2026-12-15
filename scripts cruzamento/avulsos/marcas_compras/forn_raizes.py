"""Cruza os fornecedores das compras de cada marca com o cadastro de fornecedores do Protheus (A2_NOME, A2_CGC).

Uso: python forn_raizes.py CADASTRO.xlsx
Grava dados/res_forn.json (marca -> [[fornecedor, valor, [cnpjs]]]) e dados/forn_raizes.txt (raízes a buscar na Receita).
Depois: acrescentar essas raízes a RAIZES em dados/extras.py e rodar busca_rfb3.py.
"""
import os, sys, re, json, unicodedata, collections as C
import openpyxl
DADOS = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dados')


def nz(s):
    s = unicodedata.normalize('NFKD', s.upper())
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9 ]', ' ', s)).strip()


def le_cadastro(arq):
    reg = C.defaultdict(list)
    wb = openpyxl.load_workbook(arq, read_only=True)
    for i, (cod, nome, cgc) in enumerate(wb.active.iter_rows(values_only=True)):
        if i == 0:
            continue
        d = ''.join(c for c in str(cgc or '') if c.isdigit())
        if d and d not in reg[nz(str(nome))]:
            reg[nz(str(nome))].append(d)
    wb.close()
    return reg


if __name__ == '__main__':
    M = json.load(open(os.path.join(DADOS, 'marcas.json'), encoding='utf-8'))
    reg = le_cadastro(sys.argv[1])
    res, raizes = {}, set()
    for m, v in M.items():
        res[m] = []
        for f, val in v['forn']:
            cg = reg.get(nz(f), [])
            if not cg and '\ufffd' in f:  # acento quebrado no nome das compras: casa com qualquer letra no lugar
                pad = re.compile('^' + ''.join('[A-Z0-9 ]?' if ch == '\ufffd' else re.escape(nz(ch)) if ch.strip() else ' ' for ch in f.upper()) + '$')
                cg = next((v for k, v in reg.items() if pad.match(k)), [])
            res[m].append([f, val, cg])
            raizes |= {c[:8] for c in cg if len(c) == 14}
    json.dump(res, open(os.path.join(DADOS, 'res_forn.json'), 'w', encoding='utf-8'), ensure_ascii=False)
    open(os.path.join(DADOS, 'forn_raizes.txt'), 'w').write('\n'.join(sorted(raizes)))
    print(len(raizes), 'raízes;', sum(1 for r in res.values() for x in r if not x[2]), 'fornecedores sem CNPJ no cadastro')
