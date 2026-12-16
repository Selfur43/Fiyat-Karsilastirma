import io,datetime
from openpyxl import Workbook
from engine import parse_file,num,norm,evaluate

def workbook_bytes(w):
 b=io.BytesIO();w.save(b);return b.getvalue()

def test_monthly_forecast_and_history():
 w=Workbook();s=w.active;s.title='Sayfa1';s.append(['Malzeme No','Malzeme Kodu','Malzeme Sınıfı','Firma','Net Alım','Dönem','Yıl'])
 s.append(['1','M1','Class','A',100,'Ocak',2026]);s.append(['1','M1','Class','A',50,'Şubat',2026]);s.append(['1','M1','Class','A',120,'Ocak',2025])
 p,v,e=parse_file(workbook_bytes(w),'monthly.xlsx',datetime.date(2026,12,16))
 assert len(v)==2
 assert v.loc[v.year==2026,'forecast'].iloc[0]==150*12/11
 assert pd_isna(v.loc[v.year==2025,'forecast'].iloc[0])

def pd_isna(v):
 import pandas as pd
 return pd.isna(v)

def test_price_supplier_separation():
 w=Workbook();s=w.active;s.title='PriceList';s.append(['Material Code','Material Name','Supplier','Birim','Unit Price €','Unit Price $'])
 s.append(['M1','Part','A','PCS',10,None]);s.append(['M1','Part','B','PCS',None,9])
 p,v,e=parse_file(workbook_bytes(w),'prices.xlsx',datetime.date(2026,12,16))
 assert len(p)==2
 assert set(p.supplier)=={'A','B'}
 assert set(p.currency)=={'EUR','USD'}

def test_no_invented_savings():
 import pandas as pd
 from engine import PRICE_COLS,VOL_COLS
 p=pd.DataFrame([['M1','Part','A',10,'EUR','PCS',None,None,'a','s','A1','TABLE','RAW'],['M1','Part','B',8,'EUR','PCS',None,None,'b','s','B1','TABLE','RAW']],columns=PRICE_COLS)
 v=pd.DataFrame([['M1','A',2026,110,120,11,'C','v','s','C1','MONTHLY','PROJECTED']],columns=VOL_COLS)
 res,problems,_=evaluate(p,v,0.9,0.02,2026,datetime.date(2026,12,16))
 assert res.empty
 res,problems,_=evaluate(p,v,0.9,0.02,2026,datetime.date(2026,12,16),approved_suppliers={'M1':'A'})
 assert len(res)==1 and res.iloc[0].annual_saving==240
