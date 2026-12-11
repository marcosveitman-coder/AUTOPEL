"""Grava contatos na aba "Leads + CNPJ": Q Telefone Receita (so onde vazio), R E-mail Receita (so onde vazio),
AA WhatsApp (link wa.me dos celulares), AB TikTok (link do perfil), AC Obs. contato (e-mail com cara de contador).
Uso: python grava_contatos.py <base.xlsx> <contatos_receita.json>
Grava pelo XML (gravar_celulas). Fazer backup antes."""
import sys, os, re, json
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from gravar_coluna_xml import gravar_celulas
BASE, JS = sys.argv[1:3]
C = json.load(open(JS, encoding="utf8"))
CONTADOR = re.compile(r"contab|contador|contabil|escritorio|assessoria|fiscal|cont\.|consultoria", re.I)

def celular(t):
    t = re.sub(r"\D", "", t)
    if t.startswith("0"): t = t.lstrip("0")
    if len(t) == 10 and t[2] in "6789": t = t[:2] + "9" + t[2:]   # celular antigo sem o 9
    return t if len(t) == 11 and t[2] == "9" else None

wb = openpyxl.load_workbook(BASE, read_only=True); ws = wb["Leads + CNPJ"]
h = list(next(ws.iter_rows(max_row=1, values_only=True)))
it, ie, ik = h.index("Telefone Receita"), h.index("E-mail Receita"), h.index("@ TikTok")
cel = {("AA", 1): ("WhatsApp", 4), ("AB", 1): ("TikTok", 4), ("AC", 1): ("Obs. contato", 4)}
n = {"tel": 0, "email": 0, "wa": 0, "tk": 0, "contador": 0}
for lin, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
    if not r[0]: continue
    c = C.get(str(lin), {})
    tel = r[it]
    if not tel and c.get("tels"):
        tel = " / ".join(c["tels"]); cel[("Q", lin)] = (tel, 3); n["tel"] += 1
    em = r[ie] or c.get("email") or ""
    if not r[ie] and em: cel[("R", lin)] = (em, 3); n["email"] += 1
    wa = next((x for x in (celular(t) for t in re.split(r"[/;,]", str(tel or ""))) if x), None)
    if wa:
        cel[("AA", lin)] = ({"f": f'HYPERLINK("https://wa.me/55{wa}","({wa[:2]}) {wa[2:7]}-{wa[7:]}")',
                             "v": f"({wa[:2]}) {wa[2:7]}-{wa[7:]}"}, 3); n["wa"] += 1
    at = str(r[ik] or "").strip().lstrip("@")
    if at and re.fullmatch(r"[\w.]+", at):
        cel[("AB", lin)] = ({"f": f'HYPERLINK("https://www.tiktok.com/@{at}","@{at}")', "v": "@" + at}, 3); n["tk"] += 1
    if em and CONTADOR.search(em):
        cel[("AC", lin)] = ("e-mail parece de contador/escritório", 3); n["contador"] += 1
wb.close()
gravar_celulas(BASE, "Leads + CNPJ", cel, larguras={"AA": 18, "AB": 24, "AC": 34})
print(n)
