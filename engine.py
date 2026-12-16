"""Purchasing comparison engine. No network access, no implicit fuzzy joins."""
from __future__ import annotations
import io,re,hashlib,datetime,unicodedata
from collections import defaultdict
import pandas as pd
from openpyxl import load_workbook

PRICE_COLS=['code','name','supplier','price','currency','unit','effective','tool_cost','source','sheet','cell','kind','status']
VOL_COLS=['code','supplier','year','actual','forecast','months','class','source','sheet','cell','kind','status']

def norm(s):
    s=str(s or '').strip().replace('İ','I').replace('ı','i')
    s=unicodedata.normalize('NFKD',s)
    return ''.join(ch for ch in s.upper() if ch.isalnum() or ch in '€$')
def ident(v):
    if v is None:return ''
    if isinstance(v,(int,float)) and float(v).is_integer():return str(int(v))
    return str(v).strip()
def num(v):
    if v is None or isinstance(v,bool):return None
    if isinstance(v,(int,float)):
        return float(v) if pd.notna(v) else None
    x=str(v).strip().replace('€','').replace('$','').replace(' ','').replace('\u00a0','')
    if not x:return None
    if ',' in x and '.' in x:
        x=x.replace('.','').replace(',','.') if x.rfind(',')>x.rfind('.') else x.replace(',','')
    elif ',' in x:x=x.replace(',','.')
    try:return float(x)
    except ValueError:return None

def month(v):
    if isinstance(v,(datetime.datetime,datetime.date)):return v.month
    x=norm(v)
    months=['OCAK','SUBAT','MART','NISAN','MAYIS','HAZIRAN','TEMMUZ','AGUSTOS','EYLUL','EKIM','KASIM','ARALIK']
    eng=['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER']
    for i,name in enumerate(months):
        if x==name or x.startswith(name) and x[len(name):].isdigit():return i+1
    for i,name in enumerate(eng):
        if x==name or x.startswith(name) and x[len(name):].isdigit():return i+1
    n=num(v)
    if n is not None and n.is_integer() and 1<=n<=12:return int(n)
    if x.isdigit() and len(x)==6 and 2015<=int(x[:4])<=2100 and 1<=int(x[4:])<=12:return int(x[4:])
    if isinstance(v,str):
        try:
            dt=pd.to_datetime(v,dayfirst=True,errors='coerce')
            if pd.notna(dt):return int(dt.month)
        except Exception:pass
    return None

def dateval(v):
    if isinstance(v,datetime.datetime):return v.date()
    if isinstance(v,datetime.date):return v
    if isinstance(v,(int,float)):
        from openpyxl.utils.datetime import from_excel
        try:
            d=from_excel(v)
            return d.date() if hasattr(d,'date') else None
        except Exception:return None
    try:
        d=pd.to_datetime(v,dayfirst=True,errors='coerce')
        return d.date() if pd.notna(d) else None
    except Exception:return None

ALIASES={
'code':['Material Code','Malzeme Kodu','DRAWING NR','Vibracoustic Part #'],
'number':['Malzeme No'], 'name':['Material Name','DESCRIPTION','Part Name (i.e... Outer, Inner)','Malzeme Adı'],
'supplier':['Supplier','Firma','Supplier Name'], 'class':['Malzeme Sınıfı'],
'net':['Net Alım'], 'period':['Dönem'], 'year':['Yıl'],
'eau':['EAU','Requested Volume / Year'], 'unit':['Birim'],
'eur':['Unit Price €'], 'usd':['Unit Price $'], 'try':['Unit Price TL'],
'price':['UNIT PRICE'], 'tool':['TOOL COST','TOTAL TOOL COST'],
'effect':['Effect Date','MPB TERM'], 'update':['Update Date'],
'sap':['SAP Code'], 'material':['MATERIAL','Material Grade'],
}
ALIASES={k:set(map(norm,v)) for k,v in ALIASES.items()}

def classify(v):
    x=norm(v)
    hits=[k for k,vals in ALIASES.items() if x in vals]
    return hits[0] if len(hits)==1 else None

def header_rows(ws,limit=75):
    maxcol=min(ws.max_column,220)
    for r in range(1,min(ws.max_row,limit)+1):
        cols={};duplicates=set()
        for c in range(1,maxcol+1):
            key=classify(ws.cell(r,c).value)
            if key:
                if key in cols:duplicates.add(key)
                else:cols[key]=c
        yield r,cols,duplicates

def parse_monthly(ws,source,today,prices,volumes,issues):
    required={'code','number','class','supplier','net','period','year'}
    header=None
    for r,cols,dups in header_rows(ws,limit=150):
        if required <= set(cols) and not (required & dups):
            header=(r,cols);break
    if not header:
        observed=[]
        for r,cols,dups in header_rows(ws,limit=40):
            found=required & set(cols)
            if len(found)>=3:observed.append(f'row {r}: {sorted(found)}; duplicates={sorted(dups)}')
        issues.append((source,ws.title,'MONTHLY_HEADER','Seven distinct headings not found. '+ '; '.join(observed[:5])))
        return False
    hr,cols=header;groups={};bad=0
    for r in range(hr+1,ws.max_row+1):
        get=lambda k:ws.cell(r,cols[k]).value
        code=ident(get('code'));sup=ident(get('supplier'))
        if not code and not sup:continue
        y=num(get('year'));mo=month(get('period'));qty=num(get('net'))
        if not code or not sup or y is None or int(y)!=y or mo is None or qty is None:
            bad+=1
            if bad<=100:issues.append((source,f'{ws.title}!{r}','MONTHLY_ROW',f'Invalid identity/year/period/Net Alim; period={get("period")!s}'))
            continue
        y=int(y)
        if y<2015 or y>today.year:
            issues.append((source,f'{ws.title}!{r}','YEAR','Year outside selected reporting range'));continue
        group=(code,sup,y,ident(get('class')))
        if group not in groups:groups[group]={'qty':0.,'months':set(),'cell':ws.cell(r,cols['net']).coordinate}
        groups[group]['qty']+=qty;groups[group]['months'].add(mo)
    for (code,sup,y,cls),g in groups.items():
        completed=today.month-1 if y==today.year else 12
        forecast=g['qty']*12/completed if y==today.year and completed>0 else None
        status='HISTORICAL_ACTUAL' if y!=today.year else ('PROJECTED_GAPS' if len(g['months'])!=completed else 'PROJECTED')
        volumes.append(dict(code=code,supplier=sup,year=y,actual=g['qty'],forecast=forecast,months=len(g['months']),**{'class':cls},source=source,sheet=ws.title,cell=g['cell'],kind='MONTHLY',status=status))
    if not groups:issues.append((source,ws.title,'MONTHLY_NO_VALID_ROWS',f'Header found at row {hr}, invalid rows={bad}'))
    return True

def parse_pivot(ws,source,today,prices,volumes,issues):
    header=next(((r,c) for r,c,d in header_rows(ws) if {'code','number','supplier','class'}<=set(c) and not d),None)
    if not header:return False
    hr,cols=header;year_cols={}
    for row in ws.iter_rows(min_row=1,max_row=hr):
        for cell in row:
            n=num(cell.value)
            if n is not None and n.is_integer() and 2015<=n<=today.year:year_cols[int(n)]=cell.column
    if not year_cols:return False
    for r in range(hr+1,ws.max_row+1):
        code=ident(ws.cell(r,cols['code']).value);sup=ident(ws.cell(r,cols['supplier']).value)
        if not code or not sup:continue
        for y,c in year_cols.items():
            v=num(ws.cell(r,c).value)
            if v is None:continue
            volumes.append(dict(code=code,supplier=sup,year=y,actual=v,forecast=None,months=None,**{'class':ident(ws.cell(r,cols['class']).value)},source=source,sheet=ws.title,cell=ws.cell(r,c).coordinate,kind='PIVOT',status='PIVOT_ACTUAL'))
    return True

def parse_table(ws,source,prices,volumes,issues):
    # Multiple horizontal blocks in one sheet; one header row may contain multiple DRAWING NR anchors.
    blocks=[]
    for hr in range(1,min(ws.max_row,60)+1):
        anchors=[c for c in range(1,min(ws.max_column,220)+1) if classify(ws.cell(hr,c).value)=='code']
        for i,left in enumerate(anchors):
            right=anchors[i+1]-1 if i+1<len(anchors) else min(ws.max_column,220)
            cols={};dup=set()
            for c in range(left,right+1):
                k=classify(ws.cell(hr,c).value)
                if k:
                    if k in cols:dup.add(k)
                    else:cols[k]=c
            if {'code','supplier'}<=set(cols) and not ({'code','supplier'} & dup) and set(cols)&{'eur','usd','try','price','eau'}:
                blocks.append((hr,left,right,cols,dup))
    if not blocks:return False
    for hr,left,right,cols,dup in blocks:
        next_headers=[b[0] for b in blocks if b[0]>hr and b[1]==left]
        end=min(next_headers)-1 if next_headers else ws.max_row
        for r in range(hr+1,end+1):
            val=lambda k:ws.cell(r,cols[k]).value if k in cols and k not in dup else None
            code=ident(val('code'));sup=ident(val('supplier'));name=ident(val('name'))
            if not code and not sup:continue
            if classify(code)=='code':continue
            if not code or not sup:
                issues.append((source,f'{ws.title}!{r}','IDENTITY','Missing code or supplier'));continue
            eau=num(val('eau'))
            if eau is not None and eau>=0:
                volumes.append(dict(code=code,supplier=sup,year=None,actual=None,forecast=eau,months=None,**{'class':''},source=source,sheet=ws.title,cell=ws.cell(r,cols['eau']).coordinate,kind='EAU',status='QUOTE_FORECAST'))
            unit=ident(val('unit')) or 'UNKNOWN';effect=dateval(val('effect'));tool=num(val('tool'))
            for field,currency in [('eur','EUR'),('usd','USD'),('try','TRY'),('price','UNKNOWN')]:
                if field not in cols or field in dup:continue
                raw=val(field);v=num(raw)
                if v is None:
                    if raw not in (None,''):issues.append((source,ws.cell(r,cols[field]).coordinate,'PRICE_NONNUMERIC',str(raw)[:100]))
                    continue
                if v<=0:
                    issues.append((source,ws.cell(r,cols[field]).coordinate,'PRICE_NONPOSITIVE',str(v)));continue
                prices.append(dict(code=code,name=name,supplier=sup,price=v,currency=currency,unit=unit,effective=effect,tool_cost=tool,source=source,sheet=ws.title,cell=ws.cell(r,cols[field]).coordinate,kind='TABLE',status='RAW'))
    return True

def adjacent(ws,r,c,limit=5):
    for j in range(c+1,min(ws.max_column,c+limit)+1):
        v=ws.cell(r,j).value
        if v is not None and str(v).strip() and classify(v) is None:return v,ws.cell(r,j).coordinate
    return None,None

def parse_cbd(ws,source,prices,volumes,issues):
    if 'PIECE PRICE' not in ws.title.upper():return False
    fields={};candidates=[]
    for row in ws.iter_rows(min_row=1,max_row=min(ws.max_row,110)):
        for cell in row:
            x=norm(cell.value)
            key={'VIBRACOUSTICPART':'code','PARTNAMEIEOUTERINNER':'name','SUPPLIERNAME':'supplier','REQUESTEDVOLUMEYEAR':'eau'}.get(x)
            if key:
                fields[key]=adjacent(ws,cell.row,cell.column)
            if x=='TOTALCOST':candidates.append((cell.row,cell.column))
    code=ident(fields.get('code',(None,None))[0]);sup=ident(fields.get('supplier',(None,None))[0])
    if not code or not sup or len(candidates)!=1:
        issues.append((source,ws.title,'CBD_REVIEW','Ambiguous/missing code, supplier or Total Cost; no automatic import'));return True
    r,c=candidates[0];price,pcell=adjacent(ws,r,c)
    value=num(price)
    if value is None or value<=0:
        issues.append((source,ws.title,'CBD_PRICE','Total Cost is not a positive number'));return True
    prices.append(dict(code=code,name=ident(fields.get('name',(None,None))[0]),supplier=sup,price=value,currency='UNKNOWN',unit='UNKNOWN',effective=None,tool_cost=None,source=source,sheet=ws.title,cell=pcell,kind='CBD',status='REVIEW_CURRENCY_UNIT'))
    eau=num(fields.get('eau',(None,None))[0])
    if eau is not None:
        volumes.append(dict(code=code,supplier=sup,year=None,actual=None,forecast=eau,months=None,**{'class':''},source=source,sheet=ws.title,cell=fields['eau'][1],kind='EAU',status='QUOTE_FORECAST'))
    return True

def parse_email(text,source,prices,issues):
    # Conservative extraction; never auto-approve identity.
    pattern=re.compile(r'(?<!\w)([A-Z0-9][A-Z0-9._-]{3,})\s+(?:numaral[ıi]\s+ürün\s+için\s+fiyat[ıi]m[ıi]z\s+|(?:için|:)\s*)([\d.,]+)\s*(EUR|EURO|USD|TRY|TL)\b',re.I)
    for i,line in enumerate(text.splitlines(),1):
        matches=list(pattern.finditer(line))
        if len(matches)!=1:
            if any(k in line.upper() for k in ['EUR','USD','TRY']):issues.append((source,f'line {i}','EMAIL_REVIEW',line[:120]))
            continue
        m=matches[0];v=num(m.group(2));cur={'EURO':'EUR','TL':'TRY'}.get(m.group(3).upper(),m.group(3).upper())
        if v is None or v<=0:continue
        prices.append(dict(code=m.group(1),name='',supplier='',price=v,currency=cur,unit='UNKNOWN',effective=None,tool_cost=None,source=source,sheet='EMAIL',cell=f'line {i}',kind='EMAIL',status='REVIEW_SUPPLIER'))

def parse_file(data,filename,today):
    prices=[];volumes=[];issues=[]
    if filename.lower().endswith(('.txt','.eml')):
        parse_email(data.decode('utf-8-sig',errors='replace'),filename,prices,issues)
    else:
        wb=load_workbook(io.BytesIO(data),read_only=False,data_only=True)
        monthly_success=False
        if 'Sayfa1' in wb.sheetnames:
            monthly_success=parse_monthly(wb['Sayfa1'],filename,today,prices,volumes,issues)
        for ws in wb:
            if ws.title=='Sayfa1' and monthly_success:continue
            if 'TEDARIK' in norm(ws.title) and monthly_success:continue # avoid double count
            if parse_cbd(ws,filename,prices,volumes,issues):continue
            if parse_table(ws,filename,prices,volumes,issues):continue
            parse_pivot(ws,filename,today,prices,volumes,issues)
        wb.close()
    return pd.DataFrame(prices,columns=PRICE_COLS),pd.DataFrame(volumes,columns=VOL_COLS),pd.DataFrame(issues,columns=['source','location','reason','detail'])

def evaluate(prices,volumes,rate_usd,rate_try,year,asof,mappings=None,units=None,approved_suppliers=None):
    """Strictly verified comparisons. Current supplier explicit, no guessed incumbents."""
    mappings=mappings or {};units=units or {};approved_suppliers=approved_suppliers or {}
    problems=[];candidates=[]
    if prices.empty or volumes.empty:return pd.DataFrame(),pd.DataFrame(),pd.DataFrame()
    p=prices.copy();v=volumes.copy()
    p['canonical']=p.code.map(lambda x:mappings.get(str(x).strip(),str(x).strip()))
    v['canonical']=v.code.map(lambda x:mappings.get(str(x).strip(),str(x).strip()))
    p['supplier_key']=p.supplier.fillna('').astype(str).str.strip().str.upper()
    v['supplier_key']=v.supplier.fillna('').astype(str).str.strip().str.upper()
    p['price_eur']=pd.to_numeric(p.price,errors='coerce')
    p.loc[p.currency=='USD','price_eur']*=rate_usd
    p.loc[p.currency=='TRY','price_eur']*=rate_try
    p.loc[~p.currency.isin(['EUR','USD','TRY']),'price_eur']=float('nan')
    p['unit_key']=p.unit.fillna('').astype(str).str.strip().str.upper().replace({'ADET':'PCS','PC':'PCS','EA':'PCS'})
    p['unit_key']=p.unit_key.map(lambda x:units.get(x,x))
    p['valid_date']=p.effective.map(lambda x:x is None or pd.isna(x) or x<=asof)
    v=v[(v.year==year)&v.kind.isin(['MONTHLY','PIVOT'])].copy()
    v['qty']=v.apply(lambda row:row.forecast if row.year==asof.year and pd.notna(row.forecast) else row.actual,axis=1)
    # Source precedence: monthly actual detail over pivot, and never add both.
    v=v.sort_values('kind',key=lambda x:x.map({'MONTHLY':0,'PIVOT':1})).drop_duplicates(['canonical','supplier_key','year','kind','source','cell'])
    if (v.kind=='MONTHLY').any():
        monthly_codes=set(v.loc[v.kind=='MONTHLY','canonical'])
        v=v[~((v.kind=='PIVOT')&v.canonical.isin(monthly_codes))]
    v=v.groupby(['canonical','supplier_key'],as_index=False)['qty'].sum()
    # Require exactly one effective price per material/supplier after deduplicating same offer by source.
    valid=p[(p.price_eur>0)&p.valid_date&(p.unit_key=='PCS')].copy()
    valid=valid.drop_duplicates(['canonical','supplier_key','price_eur','source','cell'])
    for (code,sup),group in valid.groupby(['canonical','supplier_key']):
        distinct=group.price_eur.round(8).unique()
        if len(distinct)>1:
            problems.append((code,sup,'CONFLICTING_PRICES',len(distinct)))
    unique=valid.groupby(['canonical','supplier_key']).filter(lambda g:g.price_eur.round(8).nunique()==1)
    unique=unique.drop_duplicates(['canonical','supplier_key'])
    price_map={(r.canonical,r.supplier_key):r for r in unique.itertuples()}
    for row in v.itertuples():
        key=(row.canonical,row.supplier_key)
        if key not in price_map:problems.append((row.canonical,row.supplier_key,'NO_VERIFIED_CURRENT_PRICE',None))
    for code,grp in v.groupby('canonical'):
        incumbent=str(approved_suppliers.get(code,'')).strip().upper()
        if not incumbent:
            problems.append((code,'','CURRENT_SUPPLIER_NOT_SELECTED',None));continue
        for row in grp.itertuples():
            old=price_map.get((code,row.supplier_key))
            if old is None:continue
            alternatives=unique[(unique.canonical==code)&(unique.supplier_key!=row.supplier_key)]
            for alt in alternatives.itertuples():
                if row.supplier_key!=incumbent:continue
                diff=old.price_eur-alt.price_eur
                candidates.append(dict(code=code,current_supplier=row.supplier_key,alternative_supplier=alt.supplier_key,current_eur=old.price_eur,alternative_eur=alt.price_eur,volume=row.qty,difference_eur=diff,difference_pct=diff/old.price_eur*100,annual_saving=diff*row.qty,current_source=old.source,alternative_source=alt.source))
    results=pd.DataFrame(candidates)
    if not results.empty:results=results.sort_values('alternative_eur').drop_duplicates('code')
    return results,pd.DataFrame(problems,columns=['code','supplier','reason','detail']),unique
