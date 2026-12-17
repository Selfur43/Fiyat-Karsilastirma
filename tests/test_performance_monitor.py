from datetime import date
from decimal import Decimal
import pandas as pd
from performance_monitor import display_frame,page

def test_mixed_date_display():
 df=pd.DataFrame({'effective_date':[date(2026,1,1),'2026-02-01',45291,None],'price':[Decimal('12.5'),Decimal('9'),None,Decimal('1')]})
 out=display_frame(df)
 assert isinstance(out.effective_date.iloc[0],str)
 assert df.effective_date.iloc[0]==date(2026,1,1)

def test_paging():
 df=pd.DataFrame({'a':range(1200)})
 result,pages=page(df,3,250)
 assert len(result)==250 and pages==5 and result.a.iloc[0]==500
