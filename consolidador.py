from decimal import Decimal, InvalidOperation
import pandas as pd
from .leitor_excel import ORIGEM
from .identificador_colunas import identifier, financial, kind

class Unsafe(ValueError): pass

def blank(v): return v is None or (not isinstance(v,(list,dict,tuple)) and (pd.isna(v) or v==''))
def decimal(v):
    if isinstance(v,bool) or blank(v): raise ValueError('Valor ausente ou inválido')
    s=str(v).strip()
    if ',' in s:
        if '.' in s: raise ValueError('Separadores ambíguos')
        s=s.replace(',','.')
    d=Decimal(s)
    if not d.is_finite(): raise ValueError('Valor não finito')
    return d

def project(df, mapping, extra, issues):
    rows=[]
    for r in df.to_dict('records'):
        out={}; origin=r[ORIGEM]
        for target,source in mapping.items():
            v=r.get(source) if source else None
            if identifier(target) and not blank(v):
                if not isinstance(v,str):
                    issues.append(['ATENÇÃO','Identificador numérico: zeros anteriores desconhecidos',target,str(origin)])
                    if isinstance(v,float) and not v.is_integer(): raise Unsafe(f'Identificador fracionário: {origin}')
                    v=str(int(v)) if isinstance(v,(int,float)) else str(v)
                v=v.strip()
            out[target]=v
        for rule in extra:
            name=rule['name']; mode=rule.get('mode','empty')
            if name in out: raise Unsafe('Coluna adicional repetida: '+name)
            if mode=='copy': v=r.get(rule.get('source'))
            elif mode=='fixed': v=rule.get('value')
            elif mode in ('sum','subtract','multiply'):
                a,b=[decimal(r.get(c)) for c in rule['sources']]; v={'sum':lambda:a+b,'subtract':lambda:a-b,'multiply':lambda:a*b}[mode]()
            elif mode=='empty': v=None
            else: raise Unsafe('Regra desconhecida')
            out[name]=v
        out[ORIGEM]=origin; rows.append(out)
    return pd.DataFrame(rows,columns=list(mapping)+[e['name'] for e in extra]+[ORIGEM],dtype=object)

def stack(frames): return pd.concat(frames,ignore_index=True).astype(object)

def join(left,right,keys,issues):
    if not keys or any(k not in left or k not in right for k in keys): raise Unsafe('Defina chaves comuns')
    # Require identity dimensions whenever present in either populated dataset.
    for semantic in ('codcc','instalacao','coduc','mescompetencia','idcliente'):
        cols={c for f in (left,right) for c in f.columns if kind(c)==semantic and any(not blank(v) for v in f[c])}
        if cols and not cols.issubset(keys): raise Unsafe(f'Inclua a dimensão de identificação nas chaves: {cols}')
    if any(financial(c) and any(not blank(v) for v in right[c]) for c in right if c!=ORIGEM) and not any(kind(k) in ('instalacao','coduc') for k in keys): raise Unsafe('Cruzamento financeiro exige identificação de instalação/UC')
    def index(frame):
        result={}
        for r in frame.to_dict('records'):
            k=tuple(r[c] for c in keys)
            if any(blank(v) for v in k): raise Unsafe(f'Chave vazia: {r[ORIGEM]}')
            if k in result: raise Unsafe(f'Chave duplicada; cruzamento multiplicativo bloqueado: {k}')
            result[k]=r
        return result
    a,b=index(left),index(right); rows=[]
    for k,r in a.items():
        if k not in b:
            issues.append(['ATENÇÃO','Sem correspondência','',str(r[ORIGEM])]); rows.append(r); continue
        other=b[k]; out=r.copy()
        for c,v in other.items():
            if c==ORIGEM: out[c]=r[c]+v
            elif blank(out.get(c)): out[c]=v
            elif not blank(v) and out[c]!=v: raise Unsafe(f'Valores conflitantes na coluna {c}, chave {k}')
        rows.append(out)
    for k in b.keys()-a.keys(): issues.append(['ATENÇÃO','Registro direito sem correspondência','',str(b[k][ORIGEM])])
    return pd.DataFrame(rows,columns=list(dict.fromkeys([*left.columns,*right.columns])),dtype=object)

def group(frame,keys,sums,allow_periods=False):
    if not keys or not sums or set(keys)&set(sums): raise Unsafe('Configure chaves e somas distintas')
    if any(k not in frame for k in keys+sums): raise Unsafe('Coluna de agrupamento inexistente')
    if not allow_periods and any(kind(c)=='mescompetencia' and c not in keys for c in frame): raise Unsafe('Inclua competência no agrupamento')
    groups={}
    for r in frame.to_dict('records'):
        k=tuple(r[c] for c in keys)
        if any(blank(v) for v in k): raise Unsafe('Chave de agrupamento vazia')
        if k not in groups:
            groups[k]=r.copy(); groups[k][ORIGEM]=list(r[ORIGEM]);
            for c in sums: groups[k][c]=decimal(r[c])
        else:
            a=groups[k]
            for c,v in r.items():
                if c==ORIGEM: a[c]+=v
                elif c in sums: a[c]+=decimal(v)
                elif not ((blank(a[c]) and blank(v)) or a[c]==v): raise Unsafe(f'Valores distintos em coluna não somada: {c}')
    return pd.DataFrame(list(groups.values()),columns=frame.columns,dtype=object)
