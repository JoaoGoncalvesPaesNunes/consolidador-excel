from .consolidador import blank,decimal
from .identificador_colunas import identifier,financial
from .leitor_excel import ORIGEM

def validate(frame,required,issues):
    valid=[]; rejected=[]; seen=set()
    for r in frame.to_dict('records'):
        errors=[]; origin=str(r[ORIGEM]); fingerprint=tuple(str(v) for c,v in r.items() if c!=ORIGEM)
        if fingerprint in seen: issues.append(['ATENÇÃO','Registro repetido mantido','',origin])
        seen.add(fingerprint)
        for c in required:
            if blank(r.get(c)): errors.append((c,'Campo obrigatório vazio'))
        for c,v in r.items():
            if c==ORIGEM: continue
            if identifier(c) and blank(v): issues.append(['ATENÇÃO','Identificador vazio',c,origin])
            if financial(c) and not blank(v):
                try: decimal(v)
                except Exception: errors.append((c,'Valor financeiro/energético inválido'))
        for c,msg in errors: issues.append(['IMPEDITIVO',msg,c,origin])
        (rejected if errors else valid).append(r)
    import pandas as pd
    return pd.DataFrame(valid,columns=frame.columns,dtype=object),pd.DataFrame(rejected,columns=frame.columns,dtype=object)
