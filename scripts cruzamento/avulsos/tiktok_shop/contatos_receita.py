"""E-mail e telefones da Receita (copia local, Estabelecimentos*.zip) para os CNPJs da aba "Leads + CNPJ".
Uso: python contatos_receita.py <base.xlsx> <saida.json>
Saida: {"<linha>": {"email": ..., "tels": [...]}}. Pasta da Receita: AUTOPEL_RECEITA ou a mais nova em C:\\dados_receita.
Colunas do Estabelecimentos: 0-2 CNPJ, 21/22 DDD1/tel1, 23/24 DDD2/tel2, 25/26 DDD fax/fax, 27 e-mail."""
import sys, os, re, json, zipfile, io, csv, glob
from multiprocessing import Pool
import openpyxl

def pasta():
    p = os.environ.get("AUTOPEL_RECEITA")
    return p if p else sorted(glob.glob(r"C:\dados_receita\*"))[-1]

def varre(args):
    arq, alvo = args
    achou = {}
    with zipfile.ZipFile(arq) as z:
        for nome in z.namelist():
            with z.open(nome) as f:
                for lin in csv.reader(io.TextIOWrapper(f, encoding="latin-1", newline=""), delimiter=";"):
                    c = lin[0] + lin[1] + lin[2]
                    if c in alvo:
                        tels = [d + t for d, t in ((lin[21], lin[22]), (lin[23], lin[24]), (lin[25], lin[26])) if t.strip()]
                        achou[c] = {"email": lin[27].strip().lower(), "tels": tels}
    return achou

if __name__ == "__main__":
    base, out = sys.argv[1:3]
    ws = openpyxl.load_workbook(base, read_only=True)["Leads + CNPJ"]
    h = list(next(ws.iter_rows(max_row=1, values_only=True)))
    ic = h.index("CNPJ")
    linhas = {}
    for lin, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        c = re.sub(r"\D", "", str(r[ic] or ""))
        if len(c) == 14: linhas.setdefault(c, []).append(lin)
    alvo = set(linhas)
    arqs = sorted(glob.glob(os.path.join(pasta(), "Estabelecimentos*.zip")))
    with Pool(4) as p:
        res = {}
        for a in p.imap_unordered(varre, [(a, alvo) for a in arqs]): res.update(a)
    saida = {str(l): v for c, v in res.items() for l in linhas[c]}
    json.dump(saida, open(out, "w", encoding="utf8"), ensure_ascii=False)
    print("cnpjs", len(alvo), "achados", len(res), "com e-mail", sum(1 for v in res.values() if v["email"]))
