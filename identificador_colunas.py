import re, unicodedata
from rapidfuzz.fuzz import ratio

def norm(s): return re.sub(r'[^a-z0-9]','',unicodedata.normalize('NFKD',str(s).lower()).encode('ascii','ignore').decode())
GROUPS=[['COD_CC','CONTA_CONTRATO'],['NOME_CLIENTE','CLIENTE'],['MES_COMPETENCIA','COMPETENCIA'],['INSTALACAO','NUM_INSTALACAO'],['COD_UC','UNIDADE_CONSUMIDORA'],['ID_CLIENTE','COD_CLIENTE']]
def kind(s):
    n=norm(s)
    for group in GROUPS:
        if n in map(norm,group): return norm(group[0])
    return n

def suggest(target, columns, synonyms=None):
    groups=GROUPS+(synonyms or [])
    def score(c):
        if norm(c)==norm(target): return 100
        if any(norm(c) in list(map(norm,g)) and norm(target) in list(map(norm,g)) for g in groups): return 95
        return min(79,round(ratio(norm(c),norm(target))))
    ranked=sorted(((c,score(c)) for c in columns),key=lambda x:-x[1])
    if not ranked or ranked[0][1]<55: return None,0,'Sem correspondência'
    c,s=ranked[0]; ambiguous=len(ranked)>1 and ranked[1][1]>=s-8
    return c,s,'Confirmar' if ambiguous or s<100 else 'Exato'

def identifier(c): return kind(c) in {'codcc','coduc','instalacao','idcliente','mescompetencia','parceiro','docfiscal'}
def financial(c): return any(x in norm(c) for x in ('valor','faturado','tarifa','saldo','credito','energia','kwh'))
