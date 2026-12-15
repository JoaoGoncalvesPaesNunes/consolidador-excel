from pathlib import Path
from openpyxl import load_workbook
import pandas as pd

ORIGEM = '__origem__'

def workbook(path):
    if Path(path).suffix.lower() not in {'.xlsx','.xlsm'}:
        raise ValueError('Formato não suportado')
    return load_workbook(path, read_only=True, data_only=True, keep_links=False)

def inspect(path):
    w = workbook(path)
    try: return [(s.title,s.max_row,s.max_column) for s in w]
    finally: w.close()

def read(path, sheet, header=1):
    w=workbook(path)
    try:
        s=w[sheet]; rows=s.iter_rows(min_row=header)
        h=list(next(rows)); names=[str(c.value).strip() if c.value is not None else '' for c in h]
        while names and not names[-1]: names.pop()
        if not names or '' in names or len(set(names))!=len(names) or ORIGEM in names: raise ValueError(f'Cabeçalho vazio, repetido ou reservado: {sheet}')
        data=[]
        for n,row in enumerate(rows,header+1):
            if not any(c.value is not None for c in row): continue
            if any(c.value is not None for c in row[len(names):]): raise ValueError(f'Dados sem cabeçalho: {sheet}, linha {n}')
            vals=[]
            for c in row[:len(names)]:
                v=c.value; fmt=getattr(c,'number_format','') or ''
                if isinstance(v,int) and not isinstance(v,bool) and fmt and set(fmt)=={'0'} and len(fmt)>1: v=str(v).zfill(len(fmt))
                vals.append(v)
            data.append(vals+[[(Path(path).name,sheet,n)]])
        return pd.DataFrame(data,columns=names+[ORIGEM],dtype=object)
    finally: w.close()
