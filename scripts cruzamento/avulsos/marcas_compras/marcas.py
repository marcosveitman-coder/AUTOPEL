import os as _os, sys as _sys
DADOS = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'dados')
_sys.path.insert(0, DADOS)
_os.chdir(DADOS)
import os, csv, collections, openpyxl, re, json
HIST=os.environ['AUTOPEL_HIST_COMPRAS']  # CSV HistoricodeCompras do TOTVS
wb=openpyxl.load_workbook(os.environ['AUTOPEL_POTENCIAL'], data_only=True, read_only=True)
rows=list(wb['Geral'].iter_rows(values_only=True))[1:]
ws=wb['xx']
marcas=[r[0] for r in ws.iter_rows(values_only=True) if r[0]][3:]
marcas=[m for m in marcas if m!='Total Geral']
def num(s):
    s=(s or '').strip().replace('.','').replace(',','.')
    try: return float(s)
    except: return 0.0
forn=collections.defaultdict(lambda: collections.defaultdict(float))  # produto -> (cod,razao) -> valor
with open(HIST,encoding='utf-8-sig',errors='replace',newline='') as fh:
    rd=csv.reader(fh,delimiter=';')
    h=[c.strip() for c in next(rd)]
    ip,ir,iv,idt,iforn,itp=h.index('Produto'),h.index('Razao Social'),h.index('Vlr.Total'),h.index('DT Digitacao'),h.index('Forn/Cliente'),h.index('Tipo da Nota')
    for r in rd:
        if len(r)<len(h): continue
        d=r[idt].strip()
        if d[-4:]<'2024': continue
        if r[itp].strip()!='N': continue
        forn[r[ip].strip()][(r[iforn].strip(),r[ir].strip())]+=num(r[iv])
res={}
for m in marcas:
    itens=[r for r in rows if r[26]=='<=90' and str(r[24]).strip()==str(m).strip()]
    tot=collections.defaultdict(float)
    for r in itens:
        for k,v in forn.get(str(r[1]).strip(),{}).items(): tot[k]+=v
    descs=[str(r[2]).strip() for r in sorted(itens,key=lambda r:-(r[10] or 0))]
    res[str(m)]={'n':len(itens),'media':sum((r[10] or 0) for r in itens),'descs':descs[:4],
      'forn':[(k[1],round(v)) for k,v in sorted(tot.items(),key=lambda x:-x[1])[:3]]}
json.dump(res,open('marcas.json','w',encoding='utf-8'),ensure_ascii=False)
print(len(marcas), sum(1 for m in res if res[m]['n']==0), sum(1 for m in res if not res[m]['forn']))
for i,(m,v) in enumerate(res.items()):
    print(f"{i}|{m}|{v['n']}|{'; '.join(d[:40] for d in v['descs'][:2])}|{'; '.join(f[0][:45] for f in v['forn'][:2])}")
