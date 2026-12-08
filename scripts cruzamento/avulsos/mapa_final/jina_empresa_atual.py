"""Confere a EMPRESA ATUAL de cada perfil do LinkedIn de uma lista de decisores, pelo Jina Reader (08/12/2026).

O LinkedIn esconde o cargo de quem não está logado (aparece como *******), mas o perfil público mostra a empresa atual
no topo ("topcard-current-company") e no título da página ("Nome - Empresa | LinkedIn"). Isso basta para saber se a
pessoa ainda está na rede.

Uso: python jina_empresa_atual.py <lista.tsv> <saida.tsv> "<palavra1>|<palavra2>..."
  lista.tsv: nivel | nome | cargo | link | fonte | ja_no_mapa (o formato do decisores_aba_rede.ps1)
  as palavras são os nomes aceitos para a rede (ex.: "venancio|venâncio"); sem acento e sem diferença de maiúsculas.
Saída: nome | link | empresa no título | empresa atual (topo) | resultado (CONFIRMADO / OUTRA EMPRESA / SEM DADO)
Vai devagar (4 s entre perfis): o Jina gratuito sem chave aceita poucas chamadas por minuto.
"""
import re
import subprocess
import sys
import time
import unicodedata


def sem_acento(t):
    return ''.join(c for c in unicodedata.normalize('NFD', t) if unicodedata.category(c) != 'Mn').lower()


def le_perfil(url):
    r = subprocess.run(['curl', '-s', '-m', '60', 'https://r.jina.ai/' + url], capture_output=True)
    return r.stdout.decode('utf-8', errors='ignore')


def main():
    lista, saida, palavras = sys.argv[1], sys.argv[2], sys.argv[3]
    aceitas = [sem_acento(p) for p in palavras.split('|') if p]
    linhas = [l.rstrip('\n').split('\t') for l in open(lista, encoding='utf-8') if l.strip()][1:]
    out = ['nome\tlink\tempresa_titulo\tempresa_atual\tresultado']
    for p in linhas:
        nome, link = p[1], p[3]
        if '/in/' not in link:
            out.append(f'{nome}\t{link}\t\t\tSEM PERFIL')
            continue
        txt = le_perfil(link)
        m = re.search(r'^Title:\s*(.*?)\s*\|\s*LinkedIn', txt, re.M)
        titulo = m.group(1) if m else ''
        emp_tit = titulo.split(' - ', 1)[1] if ' - ' in titulo else ''
        m = re.search(r'\[([^\]]+)\]\([^)]*topcard-current-company', txt)
        emp_atual = m.group(1) if m else ''
        base = sem_acento(emp_tit + ' ' + emp_atual)
        if not (emp_tit or emp_atual):
            res = 'SEM DADO'
        elif any(a in base for a in aceitas):
            res = 'CONFIRMADO'
        else:
            res = 'OUTRA EMPRESA'
        out.append(f'{nome}\t{link}\t{emp_tit}\t{emp_atual}\t{res}')
        print(f'{res:14} {nome} | título: {emp_tit} | atual: {emp_atual}', flush=True)
        time.sleep(4)
    open(saida, 'w', encoding='utf-8').write('\n'.join(out) + '\n')


if __name__ == '__main__':
    main()
