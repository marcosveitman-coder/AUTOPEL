"""Lista de lojas para buscar pessoas no LinkedIn numa base que JA TEM CNPJ e socios (aba "Leads + CNPJ").
Uso: python linkedin_lista_cnpj.py <base.xlsx> <saida.json> [prioridades=A] [confiancas=Alta]
Cada item: id (linha da aba), q (nome para a busca), lojas (nomes para conferir o cartao), ceo/dir (tokens do 1o e 2o socio
administrador), estado (nome por extenso) - mesmo formato do linkedin_lista.py."""
import sys, json, re, openpyxl
from prep_termos import norm
from linkedin_lista import UF, TIPO, tks
src, out = sys.argv[1], sys.argv[2]
pri = set((sys.argv[3] if len(sys.argv) > 3 else "A").split(","))
conf = set((sys.argv[4] if len(sys.argv) > 4 else "Alta").split(","))
wb = openpyxl.load_workbook(src, read_only=True); ws = wb["Leads + CNPJ"]
hdr = list(next(ws.iter_rows(max_row=1, values_only=True)))
I = {h: hdr.index(h) for h in hdr if h}
ORD = {"Presidente": 0, "Sócio-Administrador": 1, "Administrador": 2, "Diretor": 3, "Sócio": 4}
res = []
for lin, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
    if not r[I["Loja"]] or r[I["Prioridade"]] not in pri or r[I["Confiança"]] not in conf: continue
    soc = []
    for m in re.finditer(r"([^;()]+?)\s*\(([^)]+)\)", r[I["Sócios"]] or ""):
        soc.append((m.group(1).strip(), m.group(2).strip()))
    if not soc and r[I["MEI"]] == "Sim":
        n = re.sub(r"^[\d.\s]+", "", r[I["Razão social"]] or ""); soc = [(re.sub(r"\s*\d{11}\s*$", "", n), "Titular")]
    soc.sort(key=lambda s: ORD.get(s[1], 5))
    pessoas = set(w for n, _ in soc for w in tks(n))
    raz = " ".join(w for w in norm(re.sub(r"\d+", " ", r[I["Razão social"]] or "")).split() if w not in TIPO)
    nomes = {norm(r[I["Loja"]]), norm(r[I["Nome fantasia"]] or ""), raz}
    lojas = sorted({x for x in nomes if len(x.replace(" ", "")) >= 5 and not set(x.split()) <= pessoas})
    fan, lj = norm(r[I["Nome fantasia"]] or ""), norm(r[I["Loja"]])
    q = lj if lj in lojas else fan if fan in lojas else (lojas[0] if lojas else "")
    if not q: continue
    res.append({"id": f"R{lin}", "linha": lin, "pri": r[I["Prioridade"]], "q": q.title(), "lojas": lojas,
                "ceo": tks(soc[0][0]) or None if soc else None, "dir": (tks(soc[1][0]) or None) if len(soc) > 1 else None,
                "estado": UF.get(r[I["UF"]], ""), "ceo_nome": soc[0][0] if soc else "", "dir_nome": soc[1][0] if len(soc) > 1 else ""})
wb.close()
json.dump(res, open(out, "w", encoding="utf8"), ensure_ascii=False)
print(len(res), "lojas")
