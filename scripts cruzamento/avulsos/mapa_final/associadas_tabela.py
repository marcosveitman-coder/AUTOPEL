"""Monta a tabela da aba de associadas: lojas (associadas_rede.py) + sócios (socios_receita_qsa.py), 09/12/2026.
Uso: python associadas_tabela.py lojas.tsv qsa.json dec.json saida.tsv
Saída (UTF-8): UF | MUNICÍPIO | NOME FANTASIA | RAZÃO SOCIAL | CNPJ | MATRIZ/FILIAL | DECISORES (QSA) | OUTROS SÓCIOS |
E-MAIL (RECEITA) | COMO FOI ACHADA. Tem nomes e CNPJs: fica fora do git (pasta dados/)."""
import csv, json, sys
UF_REDE = {'SP'}  # Grupo Total: rede do interior paulista; fora daqui o nome igual pode ser outra empresa

lojas, qsa, dec, saida = sys.argv[1:5]
Q = json.load(open(qsa, encoding='utf-8'))
D = json.load(open(dec, encoding='utf-8'))
fmt = lambda s: f"{s[:2]}.{s[2:5]}.{s[5:8]}/{s[8:12]}-{s[12:]}"
cab = ['UF', 'MUNICÍPIO', 'NOME FANTASIA', 'RAZÃO SOCIAL', 'CNPJ', 'MATRIZ/FILIAL', 'DECISORES (SÓCIO-ADMINISTRADOR / DIRETOR, QSA)',
       'OUTROS SÓCIOS (QSA)', 'E-MAIL (RECEITA)', 'COMO FOI ACHADA', 'ATENÇÃO']
n_dec = 0
with open(saida, 'w', encoding='utf-8', newline='') as s:
    w = csv.writer(s, delimiter='\t', lineterminator='\n')
    w.writerow(cab)
    for r in csv.DictReader(open(lojas, encoding='utf-8'), delimiter='\t'):
        q = Q.get(r['raiz']) or {}
        ds = D.get(r['raiz']) or []
        nomes_dec = {d['nome'] for d in ds}
        outros = [f"{x['nome']} ({x['qual']})" for x in q.get('qsa', []) if x['nome'] not in nomes_dec]
        if ds: n_dec += 1
        como = 'nome fantasia com a bandeira' if r['achado_por'] == 'fantasia' else 'razão social com o nome da rede'
        if r['cnae'] not in ('4771701', '4771702', '4771703'): como += ' (central de compras / cooperativa)'
        w.writerow([r['uf'], r['municipio'], r['fantasia'], r['razao'], fmt(r['cnpj']), r['matriz_filial'],
                    '; '.join(f"{d['nome']} ({d['qual']})" for d in ds) or ('QSA não localizado' if not q else ''),
                    '; '.join(outros), r['email'], como,
                    '' if r['uf'] in UF_REDE else 'FORA DE SP: nome igual, pode não ser associada (conferir)'])
print('lojas com decisor no QSA:', n_dec)
