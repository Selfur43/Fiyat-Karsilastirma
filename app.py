import io,hashlib,datetime
import pandas as pd
import streamlit as st
import plotly.express as px
from engine import parse_file,evaluate,PRICE_COLS,VOL_COLS
st.set_page_config(page_title='Purchasing Intelligence',page_icon='📊',layout='wide')
st.markdown('''<style>.block-container{padding-top:1.4rem}.stMetric{background:#f1f5fb;padding:15px;border-radius:12px}h1{color:#12345a}</style>''',unsafe_allow_html=True)
st.title('Purchasing Intelligence | Supplier Price Comparison')
st.caption('Çok kaynaklı satın alma fiyat ve hacim analizi • Kaynak hücre izleme • Doğrulama kontrollü tasarruf')
if 'sources' not in st.session_state:st.session_state.sources={}
with st.sidebar:
 st.header('Analiz ayarları')
 asof=st.date_input('Karşılaştırma tarihi',datetime.date.today())
 year=st.selectbox('Hacim yılı',list(range(2026,2014,-1)),index=0)
 usd=st.number_input('1 USD kaç EUR?',min_value=0.000001,value=0.92,format='%.6f',help='Örnek başlangıç değeri; onaylı tarihli kur giriniz.')
 eurtry=st.number_input('1 EUR kaç TRY?',min_value=0.000001,value=55.51,format='%.6f',help='Örnek başlangıç değeri; onaylı tarihli kur giriniz.')
 st.warning('Kurlar örnek başlangıç değerleridir. Gerçek karşılaştırma için tarihli onaylı kur giriniz.')
 st.caption('Fiyatlar ancak para birimi ve ölçü birimi doğrulanmışsa hesaplanır.')

t1,t2,t3,t4=st.tabs(['📁 Kaynak yönetimi','🔎 Veri ve eşleştirme','📊 Dashboard','🧾 Kontrol ve dışa aktarım'])
with t1:
 st.subheader('Altı kaynak, tekli veya çoklu yükleme')
 st.write('Excel teklif listesi, numune takip, aylık alım, yıllık pivot, CBD ve e-posta metni dosyalarını birlikte veya sırayla yükleyebilirsiniz.')
 uploaded=st.file_uploader('Excel veya e-posta metni seçin',type=['xlsx','xlsm','txt','eml'],accept_multiple_files=True, key='source_uploads')
 if st.button('Seçilen kaynakları işle',type='primary'):
  for f in uploaded or []:
   data=f.getvalue();digest=hashlib.sha256(data).hexdigest()
   try:
    p,v,e=parse_file(data,f.name,asof)
    st.session_state.sources[f.name]={'hash':digest,'prices':p,'volumes':v,'issues':e,'size':len(data)}
    st.success(f'{f.name}: {len(p)} fiyat, {len(v)} hacim, {len(e)} kontrol kaydı')
   except Exception as exc:st.error(f'{f.name}: {type(exc).__name__}: {exc}')
 st.caption('Aynı isimli dosya yeniden yüklendiğinde yalnızca o kaynağın eski verileri değiştirilir. Diğer kaynaklar korunur.')
 if st.session_state.sources:
  summary=pd.DataFrame([{'Dosya':n,'Fiyat':len(d['prices']),'Hacim':len(d['volumes']),'Kontrol':len(d['issues']),'SHA256':d['hash'][:12]} for n,d in st.session_state.sources.items()])
  st.dataframe(summary,use_container_width=True,hide_index=True)
  remove=st.selectbox('Kaldırılacak kaynak',list(st.session_state.sources))
  if st.button('Seçili kaynağı kaldır'):del st.session_state.sources[remove];st.rerun()
  if st.button('Bütün kaynakları temizle'):st.session_state.sources={};st.rerun()
 st.info('GitHub deposuna şirket dosyalarını koymayın. Uygulama kodu GitHub üzerinde, ticari veriler yalnızca yetkili çalışma ortamında tutulmalıdır.')

prices=pd.concat([d['prices'] for d in st.session_state.sources.values()],ignore_index=True) if st.session_state.sources else pd.DataFrame(columns=PRICE_COLS)
volumes=pd.concat([d['volumes'] for d in st.session_state.sources.values()],ignore_index=True) if st.session_state.sources else pd.DataFrame(columns=VOL_COLS)
issues=pd.concat([d['issues'] for d in st.session_state.sources.values()],ignore_index=True) if st.session_state.sources else pd.DataFrame(columns=['source','location','reason','detail'])

with t2:
 st.subheader('Kaynak veriler')
 a,b,c=st.columns(3)
 a.metric('Fiyat kaydı',len(prices));b.metric('Hacim kaydı',len(volumes));c.metric('Kontrol kaydı',len(issues))
 search=st.text_input('Malzeme kodu, adı veya tedarikçi ara')
 if not prices.empty:
  display=prices.copy()
  if search:display=display[display[['code','name','supplier']].fillna('').astype(str).apply(lambda x:x.str.contains(search,case=False,regex=False)).any(axis=1)]
  st.dataframe(display,use_container_width=True,hide_index=True)
 st.markdown('#### Yıllık satın alma hacimleri (VOLUME DATABASE)')
 if not volumes.empty:
  volume_view=volumes.copy()
  if search:
   volume_view=volume_view[volume_view[['code','supplier']].fillna('').astype(str).apply(lambda x:x.str.contains(search,case=False,regex=False)).any(axis=1)]
  st.dataframe(volume_view,use_container_width=True,hide_index=True)
  st.caption('MONTHLY: gerçekleşen Net Alım; forecast: yalnızca seçili cari yıl için yıllık tahmin. EAU gerçekleşen alım değildir.')
 else:
  st.warning('Hacim tablosu boş. Kaynak Yönetimi sekmesinde dosyayı seçtikten sonra Seçilen kaynakları işle düğmesine basın. Kontrol ve dışa aktarım sekmesindeki okuma hatalarını inceleyin.')
 st.markdown('#### Doğrulanmış kod eşleştirmeleri')
 st.caption('Farklı kod sistemleri yalnızca sizin onayladığınız eşleştirmelerle birleştirilir. İsim benzerliği otomatik birleştirme yapmaz.')
 mapping_file=st.file_uploader('İsteğe bağlı eşleştirme CSV: source_code,canonical_code',type=['csv'],key='map')
 mapping={}
 if mapping_file:
  try:
   dfmap=pd.read_csv(mapping_file,dtype=str)
   mapping=dict(zip(dfmap['source_code'].str.strip(),dfmap['canonical_code'].str.strip()))
   st.success(f'{len(mapping)} eşleştirme yüklendi')
  except Exception as ex:st.error(f'Eşleştirme dosyası: {ex}')
 st.markdown('#### Mevcut tedarikçi onayı')
 incumbent={}
 if not prices.empty:
  codes=sorted(set(prices.code.dropna().astype(str)))
  selected=st.multiselect('Karşılaştırılacak malzemeler',codes,default=codes[:min(10,len(codes))])
  for code in selected:
   suppliers=sorted(set(prices.loc[prices.code.astype(str)==code,'supplier'].dropna().astype(str))-set(['']))
   if suppliers:
    choice=st.selectbox(f'{code}: mevcut tedarikçi', ['Seçiniz']+suppliers,key='current_'+code)
    if choice!='Seçiniz':incumbent[mapping.get(code,code)]=choice
 else:st.info('Önce kaynak yükleyin.')

results,problems,valid=evaluate(prices,volumes,usd,1/eurtry,year,asof,mappings=mapping,approved_suppliers=incumbent)
with t3:
 st.subheader('Tedarikçi fiyat karşılaştırma dashboard')
 if results.empty:
  st.warning('Henüz doğrulanmış fiyat + hacim + mevcut tedarikçi kombinasyonu yok. Kaynak, kur, ölçü birimi ve mevcut tedarikçi kontrollerini tamamlayın.')
 else:
  f=results.copy()
  q=st.text_input('Dashboard malzeme filtresi')
  if q:f=f[f.code.astype(str).str.contains(q,case=False,regex=False)]
  suppliers=sorted(f.alternative_supplier.unique())
  chosen=st.multiselect('Alternatif tedarikçi filtresi',suppliers,default=suppliers)
  f=f[f.alternative_supplier.isin(chosen)]
  x,y,z,k=st.columns(4)
  x.metric('Karşılaştırılan malzeme',f.code.nunique())
  y.metric('Yıllık potansiyel tasarruf',f'{f.annual_saving.clip(lower=0).sum():,.2f} €')
  z.metric('Ortalama fiyat avantajı',f'{f.difference_pct.mean():.2f}%')
  k.metric('Toplam hacim',f'{f.volume.sum():,.0f} adet')
  st.plotly_chart(px.bar(f.sort_values('annual_saving',ascending=False).head(20),x='code',y='annual_saving',color='alternative_supplier',title='Malzeme bazında yıllık tasarruf'),use_container_width=True)
  st.plotly_chart(px.bar(f.groupby('alternative_supplier',as_index=False).annual_saving.sum(),x='alternative_supplier',y='annual_saving',title='Tedarikçi bazında potansiyel tasarruf'),use_container_width=True)
  st.dataframe(f,use_container_width=True,hide_index=True)
  st.caption('Tasarruf gerçekleşmiş değildir. Kalıp maliyeti ve teslimat maliyetleri bu hesaplamaya dahil değildir.')
with t4:
 st.subheader('Denetim ve dışa aktarım')
 st.write('Eşleştirme engelleri ve kaynak okuma sorunları')
 st.caption('Bir dosyada 0 fiyat, pozitif hacim kaydı normaldir: aylık satın alma kaynağı fiyat içermez.')
 st.dataframe(problems,use_container_width=True,hide_index=True)
 st.dataframe(issues,use_container_width=True,hide_index=True)
 def excel_bytes():
  bio=io.BytesIO()
  with pd.ExcelWriter(bio,engine='openpyxl') as writer:
   for name,frame in [('Price Database',prices),('Volume Database',volumes),('Comparison',results),('Match Review',problems),('Source Issues',issues)]:frame.to_excel(writer,sheet_name=name,index=False)
  return bio.getvalue()
 st.download_button('📥 Tüm sonuçları Excel indir',excel_bytes(),file_name='Purchasing_Comparison_Results.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
 st.caption('Kaynak dosya, sayfa ve hücre sütunları denetlenebilirlik için korunur.')
