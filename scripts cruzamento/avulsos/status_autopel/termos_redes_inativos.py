"""Termos de busca (nome da rede) da lista de redes inativas de 14/12/2026, por linha da aba da lista.
Genéricos vão com a frase inteira (LOJAS COLOMBO, LOJAS OPCAO...)."""
import re, unicodedata

# termos de busca por linha da lista (nome da rede; os genéricos pedem a frase inteira)
TERMOS = {
 2: ['CRESCI E PERDI', 'CRESCIEPERDI'], 3: ['QUERO QUERO', 'QUEROQUERO'], 4: ['VIVARA'], 5: ['ELETROZEMA', 'ZEMA'],
 6: ['CLUBE MELISSA', 'MELISSA'], 7: ['USAFLEX'], 8: ['LOJAS COLOMBO'], 9: ['GRAZZIOTIN'], 10: ['BENOIT'],
 11: ['CASA E VIDEO', 'CASA VIDEO', 'CASAEVIDEO', 'LE BISCUIT'], 12: ['LEBES'], 13: ['VIA VENETO', 'BROOKSFIELD'],
 14: ['PORMENOS', 'POR MENOS'], 15: ['LOJAS MM', 'MERCADOMOVEIS'], 16: ['MARISA'], 17: ['BERLANDA'],
 18: ['LE LIS', 'JOHN JOHN', 'DUDALINA'], 19: ['C VALE', 'CVALE'], 20: ['ESPLANADA'], 21: ['ELETRO MATEUS', 'ELETROMATEUS'],
 22: ['SALFER'], 23: ['DAISO'], 24: ['MOVEIS ESTRELA'], 25: ['DEMOCRATA'], 26: ['COLCCI', 'AMC TEXTIL'],
 27: ['VEST CASA', 'VESTCASA'], 28: ['ARAMIS'], 29: ['TNG'], 30: ['PANDORA'], 31: ['LASER ELETRO'],
 32: ['DI SANTINNI', 'DISANTINNI'], 33: ['POLO WEAR', 'POLOWEAR'], 34: ['NOVO MUNDO'], 35: ['CAEDU'],
 36: ['STUDIO Z', 'CALCENTER'], 37: ['AUTHENTIC FEET', 'AFEET'], 38: ['ARTEX'], 39: ['LOJAS OPCAO'], 40: ['POLISHOP'],
 41: ['LOJAS POMPEIA', 'POMPEIA'], 42: ['BEMOL'], 43: ['FAST SHOP', 'FASTSHOP'], 44: ['ARTWALK', 'ART WALK'], 45: ['BEAGLE'],
 46: ['VALDAR'], 47: ['COPEL COLCHOES'], 48: ['ITAPUA'], 49: ['AMERICAN PET'], 50: ['CYBELAR'], 51: ['OSCAR CALCADOS'],
 52: ['TOTTAL'], 53: ['MONTREAL'], 54: ['GANG'], 55: ['ZENIR'], 56: ['KING STAR', 'KINGSTAR'], 57: ['PAQUETA'],
 58: ['DAROM'], 59: ['GUAIBIM'], 60: ['OSKLEN'], 61: ['TOK STOK', 'TOKSTOK', 'MOBLY'], 62: ['PRECOLANDIA'],
 63: ['ALPHABETO'], 64: ['SIPOLATTI'], 65: ['CASA PIO'], 66: ['LOUNGERIE'], 67: ['NOVALAR'], 68: ['MMARTAN', 'M MARTAN'],
 69: ['STILO A'], 70: ['TESOURA DE OURO'], 71: ['ESKALA'], 72: ['LOJAS LEADER'], 73: ['ZELO'], 74: ['ADIDAS'],
 75: ['GABRYELLA'], 76: ['STAR MOVEIS'], 77: ['NARCISO ENXOVAIS', 'NARCISO'], 78: ['OAZ'], 79: ['PAULUS'],
 80: ['LEVIS', 'LEVI S'], 81: ['ALO BEBE'], 82: ['M OFFICER', 'MOFFICER'], 83: ['TENNIS BAR', 'TENNISBAR'],
 84: ['CASA GUIDO'], 85: ['BANBAN'], 86: ['AZZAS', 'RESERVA'], 87: ['FUJIOKA'], 88: ['MIOCHE'], 89: ['CRIS BARROS'],
 90: ['MARABRAZ'], 91: ['GARBO'], 92: ['CAPODARTE'], 93: ['SAPATARIA NOVA'], 94: ['PITICAS'], 95: ['MINISO'],
 96: ['TOP BRANDS'],
}


def sem_acento(s):
    return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode()


def norm(s):
    return re.sub(r'\s+', ' ', re.sub(r'[^A-Z0-9 ]', ' ', sem_acento(str(s or '')).upper().replace('&', ' E '))).strip()


PADROES = {n: [re.compile(r'(?<![A-Z0-9])' + re.escape(t) + r'(?![A-Z0-9])') for t in ts] for n, ts in TERMOS.items()}
MEDIDA = re.compile(r'\d+(?:[.,]\d+)?\s*X\s*\d+(?:[.,]\d+)?\s*(?:MM|M|CM)?\b')


def acha(texto):
    t = norm(texto)
    return [n for n, ps in PADROES.items() if any(p.search(t) for p in ps)]


def depois_medida(desc):
    t = norm(desc)
    m = list(MEDIDA.finditer(t))
    return t[m[-1].end():].strip() if m else ''
