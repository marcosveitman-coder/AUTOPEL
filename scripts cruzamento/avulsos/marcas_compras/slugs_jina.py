"""Tenta achar a página pública de empresa no LinkedIn por palpite de endereço (Jina Reader, grátis).
Uso: python slugs_jina.py falta.json saida.tsv   (falta.json = [[marca, razao, UF, conf], ...])
Só imprime candidatos: a decisão (nome + UF batendo) é conferida à mão."""
import json,re,subprocess,sys,time,unicodedata
def norm(s): return re.sub(r'[^a-z0-9 ]','',unicodedata.normalize('NFKD',s.lower()).encode('ascii','ignore').decode())
STOP={'ind','industria','comercio','e','de','do','da','ltda','sa','s','a','me','epp','eireli','embalagens','importadora','exportadora','com','imp','exp'}
def slugs(marca,razao):
    m=norm(marca).split(); r=[w for w in norm(razao).split() if w not in STOP]
    out=[''.join(m),'-'.join(m)]
    if r: out+= [r[0],''.join(r[:2]),'-'.join(r[:2]),''.join(r[:3])]
    seen=[];[seen.append(x) for x in out if x and x not in seen];return seen
d=json.load(open(sys.argv[1],encoding='utf-8'));o=open(sys.argv[2],'a',encoding='utf-8')
for marca,razao,uf,conf in d:
    for s in slugs(marca,razao):
        try: t=subprocess.run(['curl','-s','-m','40',f'https://r.jina.ai/https://br.linkedin.com/company/{s}'],capture_output=True,text=True,encoding='utf-8',errors='replace').stdout
        except Exception: t=''
        time.sleep(3)
        if not t or 'Title:' not in t or '404' in t[:200] or 'Page not found' in t[:400]: continue
        title=re.search(r'Title: (.*)',t).group(1)[:60]
        tam=re.search(r'Tamanho da empresa[:\s]*([0-9.+\- de]+ funcion\w+)',t)
        sede=re.search(r'Sede[:\s]*([^\n|]{3,50})',t)
        nf=re.search(r'todos os ([0-9.]+) funcion',t)
        if tam or nf:
            o.write('\t'.join([marca,uf,razao[:40],s,title,tam.group(1) if tam else '',sede.group(1).strip() if sede else '',nf.group(1) if nf else ''])+'\n');o.flush()
