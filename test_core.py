import pytest,pandas as pd
from decimal import Decimal
from openpyxl import Workbook,load_workbook
from core.identificador_colunas import suggest
from core.leitor_excel import read,ORIGEM
from core.consolidador import stack,join,group,Unsafe,decimal
from core.validador import validate
from core.exportador import export
from configuracoes.gerenciador_perfis import save,load

def frame(*rows):
    return pd.DataFrame([dict(r,**{ORIGEM:[('sintetico.xlsx','TESTE',i+2)]}) for i,r in enumerate(rows)],dtype=object)

def test_synonym(): assert suggest('COD_CC',['CONTA_CONTRATO'])[0]=='CONTA_CONTRATO'
def test_normalized(): assert suggest('Nome Cliente',['NOME_CLIENTE'])[1]==100
def test_ambiguous(): assert suggest('COD_UC',['INSTALACAO'])[1]<95
def test_zero(tmp_path):
    p=tmp_path/'a.xlsx'; w=Workbook(); w.active.append(['INSTALACAO']); w.active.append(['000123']); w.active.append([123]); w.active['A3'].number_format='000000'; w.save(p); assert read(p,'Sheet')['INSTALACAO'].tolist()==['000123','000123']
def test_multiple_installations():
    a=frame({'COD_CC':'1','INSTALACAO':'2'},{'COD_CC':'1','INSTALACAO':'3'}); b=frame({'COD_CC':'1','INSTALACAO':'2','VALOR':100})
    with pytest.raises(Unsafe): join(a,b,['COD_CC'],[])
def test_period():
    a=frame({'INSTALACAO':'2','COMPETENCIA':'202611'},{'INSTALACAO':'2','COMPETENCIA':'202612'});
    with pytest.raises(Unsafe): join(a,a,['INSTALACAO'],[])
def test_duplicates():
    a=frame({'INSTALACAO':'2'},{'INSTALACAO':'2'}); issues=[]; assert len(validate(a,[],issues)[0])==2; assert issues

def test_many_many():
    a=frame({'INSTALACAO':'2'},{'INSTALACAO':'2'});
    with pytest.raises(Unsafe): join(a,a,['INSTALACAO'],[])
def test_missing_money():
    a=frame({'VALOR':None}); assert len(validate(a,['VALOR'],[])[1])==1

def test_precision(): assert decimal('0,1')+decimal('0,2')==Decimal('0.3')
def test_stack(): assert len(stack([frame({'X':1}),frame({'X':2})]))==2

def test_group():
    a=frame({'INSTALACAO':'2','VALOR':'0,1'},{'INSTALACAO':'2','VALOR':'0,2'}); assert group(a,['INSTALACAO'],['VALOR']).iloc[0]['VALOR']==Decimal('0.3')
def test_export_original(tmp_path):
    p=tmp_path/'a.xlsx'; w=Workbook(); w.active.append(['INSTALACAO']); w.save(p); old=p.read_bytes(); f=frame({'INSTALACAO':'0002'}); out=tmp_path/'out.xlsx'; export(out,p,p,'Sheet',1,f,f.iloc[:0],[],{},{}); assert p.read_bytes()==old; assert load_workbook(out)['CONSOLIDADO']['A2'].value=='0002';
    with pytest.raises(ValueError): export(p,p,p,'Sheet',1,f,f,[],{}, {})
def test_profile(tmp_path):
    p=tmp_path/'p.json'; save(p,{'version':1,'sheets':{'A':1}}); assert load(p)['sheets']=={'A':1}
def test_join_safe():
    a=frame({'INSTALACAO':'001','COD_CC':'02','COMPETENCIA':'202612'}); b=frame({'INSTALACAO':'001','COD_CC':'02','COMPETENCIA':'202612','VALOR':150}); r=join(a,b,['INSTALACAO','COD_CC','COMPETENCIA'],[]); assert r.iloc[0]['VALOR']==150; assert len(r.iloc[0][ORIGEM])==2
