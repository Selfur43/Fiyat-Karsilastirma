"""Memory-safe display helpers and process diagnostics. No source values logged."""
import os,time,logging
from datetime import date,datetime
from decimal import Decimal
import pandas as pd
LOG=logging.getLogger('purchasing.performance')
if not LOG.handlers:
 logging.basicConfig(level=logging.INFO,format='%(asctime)s %(levelname)s %(name)s %(message)s')

def rss_mb():
 try:
  import resource
  return round(resource.getrusage(resource.RUSAGE_SELF).ru_maxrss/1024,1)
 except Exception:return None

def log_stage(name,started,rows=0):
 LOG.info('stage=%s duration_sec=%.2f rows=%s peak_rss_mb=%s',name,time.perf_counter()-started,rows,rss_mb())

def display_frame(df):
 """Convert mixed Python objects for Arrow only; preserve numeric analytical source."""
 out=df.copy()
 for col in out.columns:
  if out[col].dtype=='object':
   out[col]=out[col].map(lambda x: x.isoformat() if isinstance(x,(date,datetime)) else str(x) if isinstance(x,(dict,list,tuple,set,Decimal)) else x)
   # Avoid mixed date, numeric, text and null Arrow inference failures.
   types={type(x) for x in out[col] if x is not None and not (isinstance(x,(float,int,str,datetime,date,Decimal)) and bool(pd.isna(x)))}
   if len(types)>1:out[col]=out[col].map(lambda x:'' if x is None or (not isinstance(x,(dict,list)) and pd.isna(x)) else str(x))
 return out

def page(df,page=1,page_size=250):
 size=max(25,min(int(page_size),1000));n=len(df);pages=max(1,(n+size-1)//size)
 p=max(1,min(int(page),pages))
 return df.iloc[(p-1)*size:p*size],pages
