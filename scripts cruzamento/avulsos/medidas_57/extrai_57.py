"""Faturamento das bobinas 57x16, 57x18, 57x20, 57x22 e 57x24 (30/11/2026) — passo 1: extrai as linhas.
Lê os arquivos "faturamento AAAA (...).xlsx" pelo nome do cabeçalho (acha a linha do cabeçalho sozinho: o de
ago_ontem tem o título do relatório na linha 1) e guarda as linhas cuja DES_PROD tem uma das medidas.
Medida: "57X16" com ou sem espaço, maiúscula ou minúscula, sem dígito colado antes ou depois (157X16 / 57X160 não).
Uso: python extrai_57.py <arquivo.xlsx> <saida.pkl>   (rodar um processo por arquivo, em paralelo)"""
import sys, re, pickle, openpyxl

MEDIDAS = ['16', '18', '20', '22', '24']
RX = re.compile(r'(?<!\d)57\s*X\s*(16|18|20|22|24)(?!\d)', re.I)
ARQ, SAI = sys.argv[1], sys.argv[2]

wb = openpyxl.load_workbook(ARQ, read_only=True)
out, tot, lidas = [], 0, 0
for ws in wb.worksheets:
    it = ws.iter_rows(values_only=True)
    ix = None
    for r in it:
        cab = [str(v).strip() if v is not None else '' for v in r]
        if 'DES_PROD' in cab and 'VLR_TOTAL' in cab:
            ix = {k: cab.index(k) for k in ['EMISSAO', 'COD_CLI', 'COD_LOJA', 'COD_VENDEDOR', 'NOME_VENDEDOR', 'CNPJ', 'CLIENTE', 'DES_PROD', 'VLR_TOTAL']}
            break
    if ix is None:
        continue
    for r in it:
        lidas += 1
        d = r[ix['DES_PROD']]
        if not d:
            continue
        m = RX.search(str(d))
        if not m:
            continue
        out.append(dict(emissao=r[ix['EMISSAO']], cli=str(r[ix['COD_CLI']] or '').strip(), loja=str(r[ix['COD_LOJA']] or '').strip(),
                        vend=str(r[ix['COD_VENDEDOR']] or '').strip(), vendnome=str(r[ix['NOME_VENDEDOR']] or '').strip(),
                        cnpj=str(r[ix['CNPJ']] or '').strip(), cliente=str(r[ix['CLIENTE']] or '').strip(),
                        prod=str(d).strip(), med='57X' + m.group(1), vlr=r[ix['VLR_TOTAL']], aba=ws.title))
wb.close()
pickle.dump(dict(arq=ARQ, lidas=lidas, linhas=out), open(SAI, 'wb'))
print(ARQ, 'lidas', lidas, 'achadas', len(out))
