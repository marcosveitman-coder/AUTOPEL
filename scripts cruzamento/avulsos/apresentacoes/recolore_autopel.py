"""Troca as cores de um pptx pela paleta Autopel (site): azuis + cinza + branco.
Uso: python recolore.py ENTRADA.pptx SAIDA.pptx
- fundo creme -> branco; preto -> azul petróleo; amarelo -> azul turquesa; marca-texto -> azul ciano
- texto escuro -> azul dos títulos; texto sobre forma/célula azul ou com marca-texto -> branco
- cinza das fontes -> cinza Autopel; status: ATIVO ciano, INATIVO petróleo, NÃO É CLIENTE cinza
"""
import re, sys, zipfile

CIANO, TURQ, MEDIO, PETRO, TIT, CINZA, BRANCO = '0290B7', '0682A5', '077B9D', '0D647F', '115E7D', '7D7D7D', 'FFFFFF'
ESCURAS = {'FFD100', 'FFE45C', '17150F', '3B3A36', 'D9822B', '8A8577', '2E9E5B', '0098C1'}  # fundos que pedem texto branco
GERAL = {'FFD100': TURQ, 'FFE45C': CIANO, '17150F': PETRO, '3B3A36': PETRO, 'FAF7EF': BRANCO, 'F9F9F9': BRANCO,
         'F2EEE3': 'F2F2F2', 'D9D5CA': 'D9D9D9', '6B675E': CINZA, '888888': CINZA, 'D9822B': PETRO, '8A8577': CINZA,
         '2E9E5B': CIANO, '0098C1': CIANO, '000000': PETRO}
TEXTO = {'17150F': TIT, 'FFD100': BRANCO, '000000': TIT, '0098C1': BRANCO}

def cor_fundo(bloco_pr):
    sem_ln = re.sub(r'<a:ln\b.*?</a:ln>', '', bloco_pr, flags=re.S)
    m = re.search(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', sem_ln)
    return m.group(1).upper() if m else None

def branquear(txt):
    def run(m):
        return re.sub(r'srgbClr val="[0-9A-Fa-f]{6}"', 'srgbClr val="@@FFFFFF"', m.group(0))
    return re.sub(r'<a:(?:rPr|defRPr|endParaRPr)\b[^>]*?(?:/>|>.*?</a:(?:rPr|defRPr|endParaRPr)>)', run, txt, flags=re.S)

def forma(m):
    sp = m.group(0)
    pr = re.search(r'<p:spPr\b.*?</p:spPr>', sp, flags=re.S)
    f = cor_fundo(pr.group(0)) if pr else None
    if f in ESCURAS:
        sp = re.sub(r'<p:txBody>.*?</p:txBody>', lambda t: branquear(t.group(0)), sp, flags=re.S)
    return sp

def celula(m):
    tc = m.group(0)
    pr = re.search(r'<a:tcPr\b.*?</a:tcPr>', tc, flags=re.S)
    f = cor_fundo(pr.group(0).replace('<a:lnL', '<a:ln').replace('</a:lnL>', '</a:ln>')
                  .replace('<a:lnR', '<a:ln').replace('</a:lnR>', '</a:ln>').replace('<a:lnT', '<a:ln')
                  .replace('</a:lnT>', '</a:ln>').replace('<a:lnB', '<a:ln').replace('</a:lnB>', '</a:ln>')) if pr else None
    if f in ESCURAS:
        tc = re.sub(r'<a:txBody>.*?</a:txBody>', lambda t: branquear(t.group(0)), tc, flags=re.S)
    return tc

def destaque(m):
    r = m.group(0)
    if '<a:highlight>' not in r:
        return r
    r = re.sub(r'(<a:solidFill>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}', r'\1@@FFFFFF', r)
    if '<a:solidFill>' not in r.split('<a:highlight>')[0]:
        r = re.sub(r'(<a:rPr\b[^>]*>)', r'\1<a:solidFill><a:srgbClr val="@@FFFFFF"/></a:solidFill>', r, count=1)
    return r

def cores_texto(m):
    return re.sub(r'srgbClr val="([0-9A-Fa-f]{6})"',
                  lambda c: 'srgbClr val="@@%s"' % TEXTO[c.group(1).upper()] if c.group(1).upper() in TEXTO else c.group(0),
                  m.group(0))

def caixa(sp):
    m = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', sp)
    return tuple(int(v) for v in m.groups()) if m else None

def por_cima(x):
    escuras = []
    def um(m):
        sp = m.group(0)
        pr = re.search(r'<p:spPr\b.*?</p:spPr>', sp, flags=re.S)
        f = cor_fundo(pr.group(0)) if pr else None
        cx = caixa(sp)
        if f == 'FFD100' and cx and cx[3] < 80000 and '<a:t>' not in sp:   # faixa da estrada
            return sp.replace('srgbClr val="FFD100"', 'srgbClr val="@@FFFFFF"')
        if f in ESCURAS and cx:
            escuras.append(cx)
        elif f is None and cx and '<a:t>' in sp and escuras:
            mx, my = cx[0] + cx[2] / 2, cx[1] + cx[3] / 2
            if any(a <= mx <= a + w and b <= my <= b + h for a, b, w, h in escuras):
                sp = re.sub(r'<p:txBody>.*?</p:txBody>', lambda t: branquear(t.group(0)), sp, flags=re.S)
        return sp
    return re.sub(r'<p:sp>.*?</p:sp>', um, x, flags=re.S)

GRAD = ('<p:bg><p:bgPr><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="@@0290B7"/></a:gs>'
        '<a:gs pos="50000"><a:srgbClr val="@@077B9D"/></a:gs><a:gs pos="100000"><a:srgbClr val="@@0D647F"/></a:gs>'
        '</a:gsLst><a:lin ang="1800000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>')

def recolore(x):
    x = re.sub(r'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="17150F"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>', GRAD, x)
    x = por_cima(x)
    x = re.sub(r'<p:sp>.*?</p:sp>', forma, x, flags=re.S)
    x = re.sub(r'<a:tc\b.*?</a:tc>', celula, x, flags=re.S)
    x = re.sub(r'<a:rPr\b[^>]*?(?:/>|>.*?</a:rPr>)', destaque, x, flags=re.S)
    x = re.sub(r'<a:(?:rPr|defRPr|endParaRPr)\b[^>]*?(?:/>|>.*?</a:(?:rPr|defRPr|endParaRPr)>)', cores_texto, x, flags=re.S)
    x = re.sub(r'srgbClr val="([0-9A-Fa-f]{6})"',
               lambda c: 'srgbClr val="%s"' % GERAL.get(c.group(1).upper(), c.group(1)), x)
    return x.replace('val="@@', 'val="')

def main(ent, sai):
    zi = zipfile.ZipFile(ent)
    with zipfile.ZipFile(sai, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            d = zi.read(it.filename)
            if re.match(r'ppt/(slides/slide\d+|charts/chart\d+)\.xml$', it.filename):
                d = recolore(d.decode('utf-8')).encode('utf-8')
            zo.writestr(it, d)
    print('gravado', sai)

if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
