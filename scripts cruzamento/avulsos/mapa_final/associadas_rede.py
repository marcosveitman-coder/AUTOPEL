"""Lojas associadas de uma rede associativa de farmácias (ex.: Drogaria Total) pela cópia local da Receita.

Uso: python associadas_rede.py SAIDA.tsv "TERMO 1" "TERMO 2" ...
  - acha estabelecimentos ATIVOS com CNAE de farmácia (4771-7/01, /02, /03) cujo nome fantasia ou razão social
    contém um dos termos (palavras inteiras);
  - também lista qualquer estabelecimento ativo cuja razão contenha um termo com "COOPER" (central de compras);
  - saída TSV: raiz, cnpj, matriz_filial, razao, fantasia, cnae, uf, municipio, email, achado_por.
A pasta da Receita vem de AUTOPEL_RECEITA ou da mais nova em C:\\dados_receita. O TSV tem CNPJs: fica fora do git.
"""
import os, sys, glob, zipfile, io, re, time
from multiprocessing import Pool

BASE = os.environ.get("AUTOPEL_RECEITA") or max(glob.glob(r"C:\dados_receita\*"))
F = lambda s: s.strip().strip('"')
FARM = {"4771701", "4771702", "4771703"}
SAIDA = sys.argv[1] if len(sys.argv) > 1 else "associadas.tsv"
TERMOS = [t.upper() for t in sys.argv[2:]] or ["DROGARIA TOTAL", "DROGARIAS TOTAL", "DROG TOTAL", "TOTAL POPULAR", "COOPERTOTAL"]
RX = re.compile(r"\b(" + "|".join(re.escape(t) for t in TERMOS) + r")\b")


def emp(path):
    out = {}
    with zipfile.ZipFile(path) as z, z.open(z.namelist()[0]) as f:
        for raw in io.TextIOWrapper(f, encoding="latin-1", newline=""):
            p = raw.split('";"')
            if len(p) > 1 and RX.search(p[1]):
                out[F(p[0])] = F(p[1])
    return out


def est(args):
    path, raizes = args
    out = []
    with zipfile.ZipFile(path) as z, z.open(z.namelist()[0]) as f:
        for raw in io.TextIOWrapper(f, encoding="latin-1", newline=""):
            p = raw.split('";"')
            if len(p) < 28 or F(p[5]).lstrip("0") != "2":
                continue
            raiz, fant, cnae = F(p[0]), F(p[4]), F(p[11])
            por_nome = bool(RX.search(fant))
            por_razao = raiz in raizes
            if not (por_nome or por_razao):
                continue
            cooper = por_razao and "COOPER" in raizes[raiz]
            if cnae not in FARM and not cooper:
                continue
            out.append((raiz, raiz + F(p[1]) + F(p[2]), "MATRIZ" if F(p[3]) == "1" else "FILIAL", fant, cnae,
                        F(p[19]), F(p[20]), F(p[27]).lower(), "fantasia" if por_nome else "razao"))
    return out


if __name__ == "__main__":
    t = time.time()
    raizes = {}
    with Pool(4) as pool:
        for o in pool.imap_unordered(emp, sorted(glob.glob(os.path.join(BASE, "Empresas*.zip")))):
            raizes.update(o)
    print("raizes pela razao:", len(raizes), f"{time.time()-t:.0f}s", flush=True)
    linhas = []
    with Pool(4) as pool:
        for o in pool.imap_unordered(est, [(p, raizes) for p in sorted(glob.glob(os.path.join(BASE, "Estabelecimentos*.zip")))]):
            linhas += o
    print("estabelecimentos:", len(linhas), f"{time.time()-t:.0f}s", flush=True)
    # razao social das raizes achadas so pela fantasia
    faltam = {l[0] for l in linhas} - set(raizes)
    if faltam:
        for path in sorted(glob.glob(os.path.join(BASE, "Empresas*.zip"))):
            with zipfile.ZipFile(path) as z, z.open(z.namelist()[0]) as f:
                for raw in io.TextIOWrapper(f, encoding="latin-1", newline=""):
                    r = F(raw[:10])
                    if r in faltam:
                        p = raw.split('";"')
                        raizes[F(p[0])] = F(p[1])
    mun = {}
    with zipfile.ZipFile(os.path.join(BASE, "Municipios.zip")) as z, z.open(z.namelist()[0]) as f:
        for raw in io.TextIOWrapper(f, encoding="latin-1", newline=""):
            p = raw.strip().split('";"')
            mun[F(p[0])] = F(p[1])
    with open(SAIDA, "w", encoding="utf-8", newline="") as s:
        s.write("raiz\tcnpj\tmatriz_filial\trazao\tfantasia\tcnae\tuf\tmunicipio\temail\tachado_por\n")
        for l in sorted(linhas, key=lambda x: (x[5], mun.get(x[6], ""), x[1])):
            s.write("\t".join([l[0], l[1], l[2], raizes.get(l[0], ""), l[3], l[4], l[5], mun.get(l[6], l[6]), l[7], l[8]]) + "\n")
    print("gravado", SAIDA, f"{time.time()-t:.0f}s")
