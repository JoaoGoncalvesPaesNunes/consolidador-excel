from datetime import datetime
from .leitor_excel import read,ORIGEM
from .consolidador import project,stack,join,group,Unsafe
from .validador import validate
from .identificador_colunas import suggest,kind,financial

def schema(model,source,cfg):
    target=read(model,cfg['model_sheet'],cfg['model_header']); cols=[c for c in target if c!=ORIGEM]
    frames={s:read(source,s,h) for s,h in cfg['sheets'].items()}
    return cols,frames

def run(model,source,cfg):
    cols,frames=schema(model,source,cfg); issues=[]; projected={}
    if not frames: raise Unsafe('Selecione abas')
    mapping=cfg['mapping']; extra=cfg.get('extra',[])
    for s,df in frames.items():
        m=mapping[s]
        if list(m)!=cols: raise Unsafe(f'Perfil incompatível com modelo: {s}')
        for t,c in m.items():
            if c and c not in df: raise Unsafe(f'Coluna ausente: {s}/{c}')
            if not c: issues.append(['ATENÇÃO','Sem mapeamento',t,s])
        for e in extra:
            if e.get('mode')=='copy' and e.get('source') not in df: raise Unsafe(f'Origem adicional ausente: {s}')
            if any(c not in df for c in e.get('sources',[])): raise Unsafe(f'Origem de cálculo ausente: {s}')
        if any(step.get('mode')=='join' for step in cfg.get('steps',[])):
            for c in df:
                if kind(c) in {'codcc','instalacao','coduc','mescompetencia','idcliente'} and df[c].notna().any():
                    if not any(src==c and kind(t)==kind(c) for t,src in m.items()):
                        raise Unsafe(f'Dimensão original não mapeada para cruzamento: {s}/{c}')
            if any(financial(c) and df[c].notna().any() for c in df) and not any(kind(c) in {'instalacao','coduc'} for c in df):
                raise Unsafe(f'Origem financeira sem instalação/UC reconhecida: {s}')
        projected[s]=project(df,m,extra,issues)
    steps=cfg.get('steps',[])
    if not steps: result=stack(list(projected.values()))
    else:
        pool=projected.copy()
        for step in steps:
            names=step['sheets']; fs=[pool.pop(n) for n in names]
            if not fs or step['name'] in pool: raise Unsafe('Etapa inválida')
            if step['mode']=='stack': r=stack(fs)
            elif step['mode']=='join':
                r=fs[0]
                for f in fs[1:]: r=join(r,f,step['keys'],issues)
            else: raise Unsafe('Modo inválido')
            pool[step['name']]=r
        if len(pool)!=1: raise Unsafe('As etapas devem produzir uma única saída')
        result=next(iter(pool.values()))
    if cfg.get('group'): result=group(result,**cfg['group'])
    for e in extra:
        c=e['name']; result.insert(max(0,min(int(e.get('position',len(result.columns)-1)),len(result.columns)-1)),c,result.pop(c))
    valid,rejected=validate(result,cfg.get('required',[]),issues)
    log={'Data':datetime.now().isoformat(),'Modelo':str(model),'Entrada':str(source),'Abas':list(frames),'Registros entrada':sum(len(f) for f in frames.values()),'Registros saída':len(valid),'Rejeitados':len(rejected),'Configuração':cfg}
    return valid,rejected,issues,log
