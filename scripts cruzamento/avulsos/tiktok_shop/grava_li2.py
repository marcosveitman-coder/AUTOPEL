"""Grava U-Z da aba "Leads + CNPJ" (base com CNPJ) com nome e LinkedIn de CEO, diretor e gerente das lojas pesquisadas.
Uso: python grava_li2.py <base.xlsx> <li2_lista.json> <li2_result.json> <pasta_backup>
Nome = pessoa do link (quando achada pelo cargo) ou socio do QSA; link so de perfil confirmado; gerente so pelo LinkedIn.
So as linhas pesquisadas recebem valores. Grava pelo XML (gravar_celulas); faz backup antes."""
import sys, os, json, shutil
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from gravar_coluna_xml import gravar_celulas
BASE, LIS, RES, BK = sys.argv[1:5]
L = json.load(open(LIS, encoding="utf8")); R = json.load(open(RES, encoding="utf8"))
MIN = {"Da", "De", "Do", "Das", "Dos", "E"}
def nome(n):
    n = " ".join(w for w in (n or "").replace("*", " ").split() if not w.isdigit())
    return " ".join(w.lower() if (w.title() in MIN and i) else w.title() for i, w in enumerate(n.split()))
def link(u): return {"f": f'HYPERLINK("{u}","Ver perfil")', "v": "Ver perfil"}
os.makedirs(BK, exist_ok=True); shutil.copy2(BASE, os.path.join(BK, os.path.basename(BASE)))
EST_CAB, EST = 4, 3
cel = {}
for c, t in zip("UVWXYZ", ("Nome CEO", "LinkedIn CEO", "Nome diretor", "LinkedIn diretor", "Nome gerente", "LinkedIn gerente")):
    cel[(c, 1)] = (t, EST_CAB)
n = {"ceo": 0, "dir": 0, "ger": 0}
for x in L:
    lin = x["linha"]; r = R.get(x["id"], {})
    for papel, cn, cl, padrao in (("ceo", "U", "V", x["ceo_nome"]), ("dir", "W", "X", x["dir_nome"]), ("ger", "Y", "Z", "")):
        p = r.get(papel)
        if p and p["via"] == "cargo" and "perfil da loja" not in p["nome"]: nm = p["nome"]
        else: nm = nome(padrao) or (p["nome"] if p else "")
        cel[(cn, lin)] = (nm, EST); cel[(cl, lin)] = (link(p["u"]) if p else "", EST)
        if p: n[papel] += 1
gravar_celulas(BASE, "Leads + CNPJ", cel, larguras={"U": 30, "V": 12, "W": 30, "X": 12, "Y": 30, "Z": 12})
print("linhas", len(L), "links", n)
