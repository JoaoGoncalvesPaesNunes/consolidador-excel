from pathlib import Path
from copy import copy
from openpyxl import Workbook,load_workbook
from decimal import Decimal
import json, os, tempfile
from .leitor_excel import ORIGEM
from .consolidador import blank
from .identificador_colunas import identifier

def export(path,model,input_path,sheet,header,frame,rejected,issues,mapping,log):
    p=Path(path)
    if p.exists() or p.resolve() in [Path(model).resolve(),Path(input_path).resolve()]: raise ValueError('Escolha um novo arquivo; sobrescrita proibida')
    if p.suffix.lower()!='.xlsx': raise ValueError('Use extensão .xlsx')
    w=Workbook(); w.remove(w.active); ref_book=load_workbook(model,keep_links=False); ref=ref_book[sheet]
    styles={str(c.value).strip():c for c in ref[header] if c.value is not None}
    def cell(ws,row,col,v):
        if blank(v): return ws.cell(row,col)
        if isinstance(v,(list,dict,tuple)): v=json.dumps(v,ensure_ascii=False,default=str)
        if isinstance(v,Decimal) and len(v.as_tuple().digits)>15: v=str(v)
        c=ws.cell(row,col,v)
        if isinstance(v,str): c.data_type='s' # never interpret imported text as a formula
        return c
    def table(name,columns,rows,styled=False):
        ws=w.create_sheet(name); ws.freeze_panes='A2'
        for i,c in enumerate(columns,1):
            h=cell(ws,1,i,'RASTREABILIDADE' if c==ORIGEM else c)
            if styled and c in styles: h.font=copy(styles[c].font); h.fill=copy(styles[c].fill); h.alignment=copy(styles[c].alignment); h.border=copy(styles[c].border)
            ws.column_dimensions[h.column_letter].width=min(55,max(16,len(str(c))+3))
        for j,r in enumerate(rows,2):
            for i,(c,v) in enumerate(zip(columns,r),1):
                x=cell(ws,j,i,v)
                if styled and c in styles:
                    src=ref.cell(header+1,styles[c].column); x.number_format=src.number_format; x.font=copy(src.font); x.fill=copy(src.fill); x.alignment=copy(src.alignment); x.border=copy(src.border)
                if identifier(c): x.number_format='@'
        ws.auto_filter.ref=ws.dimensions
    table('CONSOLIDADO',list(frame.columns),frame.itertuples(index=False,name=None),True)
    table('VALIDACOES',['SEVERIDADE','MENSAGEM','COLUNA','ORIGEM'],issues)
    table('MAPEAMENTO',['ABA','DESTINO','ORIGEM'],[(s,t,c) for s,m in mapping.items() for t,c in m.items()])
    table('LOG_PROCESSAMENTO',['ITEM','VALOR'],list(log.items())+[('Aviso visual','Estilos básicos; gráficos, macros, mesclagens e objetos não reproduzidos')])
    table('REJEITADOS',list(rejected.columns),rejected.itertuples(index=False,name=None))
    ref_book.close()
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',dir=p.parent); os.close(fd)
    try:
        w.save(tmp)
        with p.open('xb') as dst,open(tmp,'rb') as src:
            import shutil; shutil.copyfileobj(src,dst)
    finally: os.unlink(tmp)
