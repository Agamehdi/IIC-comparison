import io,re
import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE

st.set_page_config(page_title='IIC Capacity & Comparison Studio',layout='wide',page_icon='💧')
st.title('💧 IIC Capacity Gap & Comparison Studio')
st.caption('Well → Manifold → CPS → Reservoir | mbd = thousand barrels per day')
METRICS=['RMT Target','RMT + OE','Well Capacity','Agreed Target','Well Technical']
NAVY=RGBColor(18,42,67);BLUE=RGBColor(25,93,150);TEAL=RGBColor(10,148,139);ORANGE=RGBColor(224,127,49);GRAY=RGBColor(94,108,122)

def normalize_cps(s):return str(s).strip().upper().replace('-','').replace(' ','')
def normalize_mf(s):
 s=str(s).upper()
 if 'PWRI' in s or '/PM' in s:return 'PWRI'
 if 'STATION' in s or '/SM' in s:return 'SM'
 m=re.search(r'FM\s*0*(\d+)',s)
 return 'FM'+m.group(1).zfill(2) if m else s

def workbook(blob):return pd.ExcelFile(io.BytesIO(blob),engine='openpyxl')
def full_iic(blob):
 x=workbook(blob)
 if 'Input Summary' not in x.sheet_names:raise ValueError('Full IIC requires an Input Summary sheet.')
 d=pd.read_excel(x,sheet_name='Input Summary',header=3,usecols='A:I',engine='openpyxl')
 d.columns=['Well','Status','Reservoir','CPS','Manifold','RMT + OE','Well Capacity','Well Technical','Agreed Target']
 d=d[d.Well.notna() & d.Reservoir.notna()].copy()
 d['Well']=d.Well.astype(str).str.strip().str.upper()
 d['CPS']=d.CPS.map(normalize_cps);d['Manifold']=d.Manifold.map(normalize_mf)
 d['Status']=d.Status.fillna('Unknown').astype(str)
 for c in ['RMT + OE','Well Capacity','Well Technical','Agreed Target']:d[c]=pd.to_numeric(d[c],errors='coerce').fillna(0)/1000
 d['RMT Target']=0.
 if 'RMT' in x.sheet_names:
  r=pd.read_excel(x,sheet_name='RMT',engine='openpyxl');r.columns=[str(z).strip() for z in r.columns]
  c=next((z for z in r.columns if 'IIC_RMT Rate' in z),None)
  if c:
   r=r[r.Well.notna()].copy();r.Well=r.Well.astype(str).str.strip().str.upper()
   d['RMT Target']=d.Well.map((pd.to_numeric(r[c],errors='coerce').groupby(r.Well).sum()/1000)).fillna(0)
 d['System']=np.where(d.Manifold.eq('PWRI'),'PWRI1',d.CPS)
 d['Facility Manifold']=np.where(d.Manifold.eq('PWRI'),d.CPS+'_SM',d.Manifold)
 caps=[]
 if 'IIC Decision-Revised' in x.sheet_names:
  z=pd.read_excel(x,sheet_name='IIC Decision-Revised',header=None,engine='openpyxl')
  for first,last,sys in [(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]:
   for row in range(first,last+1):
    mf=normalize_mf(z.iat[row-1,13]);cap=pd.to_numeric(z.iat[row-1,15],errors='coerce')
    cp=pd.to_numeric(z.iat[row-1,10],errors='coerce') if row==first else np.nan
    if sys=='PWRI1':mf=f'CPS{[1,4,5][row-44]}_SM'
    if mf!='NAN':caps.append(dict(CPS=sys,Manifold=mf,**{'MF Capacity':cap,'CPS Capacity':cp}))
 return d,pd.DataFrame(caps)

def target_sheet(blob,sheet):
 z=pd.read_excel(io.BytesIO(blob),sheet_name=sheet,header=None,engine='openpyxl');out=[]
 for wc,rc,res in [(1,2,'Mishrif'),(4,5,'Main Pay'),(7,8,'Upper Shale')]:
  if z.shape[1]<=rc:continue
  for _,r in z.iloc[1:].iterrows():
   w=r.iloc[wc];v=pd.to_numeric(r.iloc[rc],errors='coerce')
   if pd.notna(w) and pd.notna(v) and str(w).strip().upper()!='TOTAL':out.append((str(w).strip().upper(),res,float(v)/1000))
 return pd.DataFrame(out,columns=['Well','Reservoir','RMT Target']).drop_duplicates(['Well','Reservoir'])

def target_overlay(base,t,north,south):
 d=base.copy();lookup=t.set_index(['Well','Reservoir'])['RMT Target']
 d['RMT Target']=pd.MultiIndex.from_frame(d[['Well','Reservoir']]).map(lookup)
 missing=int(d['RMT Target'].isna().sum());extra=len(set(t.Well)-set(d.Well))
 d['RMT Target']=d['RMT Target'].fillna(0)
 d['RMT + OE']=d['RMT Target']/np.where(d.CPS.isin(['CPS6','CPS7']),south,north)
 d['Agreed Target']=np.minimum(d['RMT + OE'],d['Well Capacity'])
 d.loc[d.Status.str.lower().eq('offline'),'Agreed Target']=0
 return d,missing,extra

def gaps(d,caps):
 keys=['System','Facility Manifold'];g=d.groupby(keys,as_index=False)[METRICS].sum().rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
 deficits=d.assign(_gap=np.minimum(0,d['Well Capacity']-d['RMT + OE'])).groupby(keys)['_gap'].sum().reset_index()
 g=g.merge(deficits,left_on=['CPS','Manifold'],right_on=keys,how='left').drop(columns=keys).rename(columns={'_gap':'Well Constraint to RMT+OE'})
 if not caps.empty:g=g.merge(caps[['CPS','Manifold','MF Capacity']],on=['CPS','Manifold'],how='left')
 else:g['MF Capacity']=np.nan
 g['MF Injection Rate']=np.minimum(g['Agreed Target'],g['MF Capacity']).fillna(g['Agreed Target'])
 for label,metric in [('Agreed','Agreed Target'),('RMT+OE','RMT + OE')]:g[f'MF Shortfall to {label}']=np.maximum(0,g[metric]-g['MF Capacity'])
 c=g.groupby('CPS',as_index=False)['MF Injection Rate'].sum().rename(columns={'MF Injection Rate':'MF Available'})
 if not caps.empty:c=c.merge(caps.groupby('CPS',as_index=False)['CPS Capacity'].max(),on='CPS',how='left')
 else:c['CPS Capacity']=np.nan
 c['CPS Injection Rate']=np.minimum(c['MF Available'],c['CPS Capacity']).fillna(c['MF Available'])
 for label,metric in [('Agreed','Agreed Target'),('RMT+OE','RMT + OE')]:
  sums=g.groupby('CPS')[metric].sum();c[f'CPS Shortfall to {label}']=np.maximum(0,c.CPS.map(sums)-c['CPS Capacity'].fillna(np.inf))
 return g.merge(c.drop(columns='MF Available'),on='CPS',how='left')

def excel_bytes(sheets):
 out=io.BytesIO()
 with pd.ExcelWriter(out,engine='openpyxl') as w:
  for name,df in sheets.items():df.to_excel(w,sheet_name=name[:31],index=False)
 return out.getvalue()

def compare(a,b,metric,level):
 keys={'Reservoir':['Reservoir'],'CPS':['System'],'Manifold':['System','Facility Manifold'],'Well':['Well','Reservoir']}[level]
 x=a.groupby(keys,dropna=False)[metric].sum().rename('Base');y=b.groupby(keys,dropna=False)[metric].sum().rename('Second')
 c=pd.concat([x,y],axis=1).fillna(0).reset_index();c['Delta']=c.Second-c.Base
 c['Delta %']=np.where(c.Base!=0,c.Delta/c.Base*100,np.nan)
 c['Group']=c[keys].astype(str).agg(' / '.join,axis=1)
 return c

def add_text(s,x,y,w,h,text,size=16,bold=False,color=NAVY):
 shape=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h));tf=shape.text_frame;tf.word_wrap=True
 for i,line in enumerate(str(text).split('\n')):
  p=tf.paragraphs[0] if i==0 else tf.add_paragraph();p.text=line;p.font.name='Aptos';p.font.size=Pt(size);p.font.bold=bold;p.font.color.rgb=color
 return shape

def slide(prs,title,subtitle='AUTOMATIC IIC COMPARISON'):
 s=prs.slides.add_slide(prs.slide_layouts[6]);s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor(255,255,255)
 bar=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,prs.slide_width,Inches(.12));bar.fill.solid();bar.fill.fore_color.rgb=TEAL;bar.line.fill.background()
 add_text(s,.55,.32,12,.3,subtitle,11,True,TEAL);add_text(s,.55,.76,12,.6,title,26,True)
 add_text(s,.6,7.07,11,.22,'Generated from uploaded IIC workbooks | mbd = thousand bbl/day',9,color=GRAY)
 add_text(s,12.45,7.07,.4,.22,str(len(prs.slides)),9,color=GRAY)
 return s

def ppt_chart(s,frame,x,y,w,h,horizontal=False):
 if frame.empty:return
 frame=frame.replace([np.inf,-np.inf],np.nan).fillna(0)
 data=CategoryChartData();data.categories=[str(z) for z in frame.index]
 for col in frame.columns:data.add_series(str(col),[float(v) for v in frame[col]])
 typ=XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
 chart=s.shapes.add_chart(typ,Inches(x),Inches(y),Inches(w),Inches(h),data).chart
 # Normalize chart axis IDs to positive signed 32-bit values for PowerPoint compatibility.
 ppt_chart.counter=getattr(ppt_chart,'counter',0)+1
 axis_nodes=chart._chartSpace.xpath('.//c:axId | .//c:crossAx')
 old_ids=list(dict.fromkeys(node.get('val') for node in axis_nodes))
 axis_map={old:str(1000000+ppt_chart.counter*10+i) for i,old in enumerate(old_ids)}
 for node in axis_nodes:node.set('val',axis_map[node.get('val')])
 chart.has_legend=len(frame.columns)>1
 if chart.has_legend:chart.legend.position=XL_LEGEND_POSITION.BOTTOM;chart.legend.include_in_layout=False
 try:
  chart.category_axis.tick_labels.font.size=Pt(10);chart.value_axis.tick_labels.font.size=Pt(10)
  chart.value_axis.has_major_gridlines=True
  for i,series in enumerate(chart.series):series.format.fill.solid();series.format.fill.fore_color.rgb=[BLUE,TEAL,ORANGE][i%3]
 except Exception:pass

def ppt_card(s,x,y,title,value,foot='',color=TEAL):
 shape=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(3.0),Inches(1.4));shape.fill.solid();shape.fill.fore_color.rgb=RGBColor(239,246,250);shape.line.fill.background()
 add_text(s,x+.16,y+.12,2.7,.26,title,12,True,GRAY);add_text(s,x+.16,y+.47,2.75,.52,value,25,True,color);add_text(s,x+.16,y+1.08,2.7,.25,foot,10,color=GRAY)

def generate_ppt(base,second,caps,label_a,label_b,mode):
 prs=Presentation();prs.slide_width=Inches(13.33);prs.slide_height=Inches(7.5)
 c=compare(base,second,'RMT Target','Well');total_a=c.Base.sum();total_b=c.Second.sum();delta=c.Delta.sum()
 inc=c.loc[c.Delta>1e-8,'Delta'].sum();dec=c.loc[c.Delta<-1e-8,'Delta'].sum();changed=(c.Delta.abs()>1e-8).sum()
 res=compare(base,second,'RMT Target','Reservoir').sort_values('Delta',ascending=False)
 cps=compare(base,second,'RMT Target','CPS').sort_values('Delta',ascending=False)
 mf=compare(base,second,'RMT Target','Manifold').sort_values('Delta',key=abs,ascending=False)
 top=c.sort_values('Delta',key=abs,ascending=False)
 s=slide(prs,'IIC comparison | Executive overview',f'{label_a.upper()}  →  {label_b.upper()}')
 add_text(s,.7,1.55,11.9,1.0,f'Total RMT target changed by {delta:+,.1f} mbd ({(delta/total_a*100 if total_a else 0):+.1f}%).',28,True)
 for i,(name,val,foot) in enumerate([('BASE TARGET',total_a,'mbd'),('SECOND TARGET',total_b,'mbd'),('NET CHANGE',delta,'mbd'),('CHANGED WELLS',changed,'non-zero changes')]):ppt_card(s,.55+i*3.2,3.05,name,f'{val:+,.1f}' if i==2 else (str(val) if i==3 else f'{val:,.1f}'),foot)
 add_text(s,.85,5.35,11.7,.8,('Target-only overlay: second scenario estimates RMT+OE and agreed targets using base capacities and status.' if 'overlay' in mode else 'Full IIC comparison: each workbook supplies its own well-level rates. Facility capacities are from the base scenario.'),16,color=GRAY)
 s=slide(prs,'Executive summary | Reservoir changes')
 ppt_chart(s,res.set_index('Group')[['Base','Second']],.55,1.5,7.4,4.9)
 add_text(s,8.3,1.6,4.4,.4,'KEY MOVEMENTS',17,True,TEAL)
 for i,r in enumerate(res.itertuples()):add_text(s,8.3,2.15+i*1.0,4.6,.85,f'{r.Group}: {r.Delta:+,.1f} mbd\n{r.Base:,.1f} → {r.Second:,.1f}',15)
 add_text(s,8.3,5.55,4.6,.65,f'{(c.Delta>0).sum()} increases  |  {(c.Delta<0).sum()} reductions',13,color=GRAY)
 s=slide(prs,'Reservoir contribution | Net target change');ppt_chart(s,res.set_index('Group')[['Delta']],.7,1.55,11.9,5.1)
 s=slide(prs,'CPS targets | Side-by-side');ppt_chart(s,cps.set_index('Group')[['Base','Second']],.65,1.55,11.9,5.1)
 s=slide(prs,'CPS redistribution | Net movement');ppt_chart(s,cps.set_index('Group')[['Delta']],.65,1.55,11.9,5.1)
 s=slide(prs,'Manifold target movement | Largest 15');ppt_chart(s,mf.head(15).set_index('Group')[['Delta']],.65,1.5,11.9,5.25,True)
 s=slide(prs,'Well-level target movement | Largest 20');ppt_chart(s,top.head(20).set_index('Group')[['Delta']],.65,1.5,11.9,5.25,True)
 s=slide(prs,'Positive and negative changes | Net bridge')
 for i,(name,val,col) in enumerate([('INCREASES',inc,TEAL),('REDUCTIONS',dec,ORANGE),('NET CHANGE',delta,BLUE)]):ppt_card(s,.8+i*4.15,1.65,name,f'{val:+,.1f}','mbd',col)
 add_text(s,.9,3.65,11,.4,'TOP WELL MOVEMENTS',19,True)
 for i,r in enumerate(top.head(6).itertuples()):add_text(s,1,4.2+i*.38,11,.36,f'{r.Group}: {r.Delta:+,.2f} mbd',14)
 for metric in ['Agreed Target','Well Capacity','RMT + OE']:
  s=slide(prs,f'{metric} | Reservoir comparison')
  v=compare(base,second,metric,'Reservoir');ppt_chart(s,v.set_index('Group')[['Base','Second']],.65,1.55,11.9,5.1)
 g1=gaps(base,caps);g2=gaps(second,caps)
 gapcols=['MF Shortfall to Agreed','MF Shortfall to RMT+OE','CPS Shortfall to Agreed','CPS Shortfall to RMT+OE']
 for metric in gapcols:
  left=g1[['CPS','Manifold',metric]].rename(columns={metric:'Base'});right=g2[['CPS','Manifold',metric]].rename(columns={metric:'Second'})
  z=left.merge(right,on=['CPS','Manifold'],how='outer').fillna(0)
  z['Delta']=z.Second-z.Base;z['Group']=z.CPS+' / '+z.Manifold
  s=slide(prs,f'Capacity gap change | {metric}')
  ppt_chart(s,z.sort_values('Delta',key=abs,ascending=False).head(15).set_index('Group')[['Delta']],.65,1.55,11.9,5.1,True)
 s=slide(prs,'Management summary | Actions and caveats')
 bullets=[f'RMT target movement: {delta:+,.1f} mbd; gross increases {inc:+,.1f} and reductions {dec:+,.1f} mbd.',f'Largest reservoir change: {res.iloc[0].Group} ({res.iloc[0].Delta:+,.1f} mbd).',f'Largest CPS change: {cps.iloc[0].Group} ({cps.iloc[0].Delta:+,.1f} mbd).','Review top changing wells and manifold allocations against available pump capacity.','Validate December capacities and agreed targets before interpreting overlay gaps as approved IIC changes.']
 for i,b in enumerate(bullets):add_text(s,.9,1.65+i*.82,11.4,.75,'• '+b,18)
 add_text(s,.9,6.1,11.4,.6,'Mode: '+mode+' | Delta = second minus base. CPS gap values are system-level and must not be summed across manifolds.',12,color=GRAY)
 out=io.BytesIO();prs.save(out);return out.getvalue(),len(prs.slides)

with st.sidebar:
 st.header('📁 Input files')
 file_a=st.file_uploader('Base IIC (e.g. November)',type='xlsx',key='a')
 file_b=st.file_uploader('Second IIC / target-only workbook',type='xlsx',key='b')
 name_a=st.text_input('Base label','November IIC');name_b=st.text_input('Second label','December IIC')
 north=st.number_input('North Rumaila OE',.01,1.0,.85,.01);south=st.number_input('South Rumaila OE',.01,1.0,.90,.01)
if file_a is None:st.info('Upload the November full IIC workbook to begin.');st.stop()
try:base,caps=full_iic(file_a.getvalue())
except Exception as e:st.error(f'Base workbook: {e}');st.stop()
second=None;mode='';missing=extra=0
if file_b is not None:
 try:
  x=workbook(file_b.getvalue())
  if 'Input Summary' in x.sheet_names:second,_=full_iic(file_b.getvalue());mode='Full IIC comparison'
  else:
   sheets=[s for s in x.sheet_names if re.search(r'(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[- ]?20',s,re.I)] or x.sheet_names
   sheet=st.sidebar.selectbox('Target sheet',sheets,index=next((i for i,s in enumerate(sheets) if 'dec' in s.lower()),0))
   second,missing,extra=target_overlay(base,target_sheet(file_b.getvalue(),sheet),north,south)
   mode=f'Target-only overlay ({sheet}); base capacities/status carried forward'
 except Exception as e:st.error(f'Second workbook: {e}')
st.sidebar.subheader('Editable facility capacities (mbd)')
if not caps.empty:
 caps=st.sidebar.data_editor(caps,hide_index=True,num_rows='dynamic',key='caps')
 for col in ['MF Capacity','CPS Capacity']:caps[col]=pd.to_numeric(caps[col],errors='coerce')

t1,t2,t3,t4=st.tabs(['📊 Capacity Gap','🔁 Compare IICs','🔎 Well Explorer','📽️ Automatic PowerPoint'])
with t1:
 scenario=st.radio('Scenario',['Base']+(['Second'] if second is not None else []),horizontal=True)
 d=base if scenario=='Base' else second
 col1,col2,col3=st.columns(3)
 rr=col1.multiselect('Reservoir',sorted(d.Reservoir.unique()));ss=col2.multiselect('CPS',sorted(d.System.unique()));mm=col3.multiselect('Manifold',sorted(d['Facility Manifold'].unique()))
 if rr:d=d[d.Reservoir.isin(rr)]
 if ss:d=d[d.System.isin(ss)]
 if mm:d=d[d['Facility Manifold'].isin(mm)]
 k=st.columns(4)
 for box,(n,v) in zip(k,[(m,d[m].sum()) for m in METRICS[:4]]):box.metric(n,f'{v:,.1f} mbd')
 g=gaps(d,caps)
 st.dataframe(g.style.format({z:'{:,.1f}' for z in g.select_dtypes('number').columns},na_rep='N/A').apply(lambda col:['background-color: #f9d8a6' if pd.notna(v) and v>10 else '' for v in col],subset=['MF Shortfall to RMT+OE','MF Shortfall to Agreed']),use_container_width=True,hide_index=True)
 st.plotly_chart(px.bar(g,x='CPS',y='MF Shortfall to RMT+OE',color='Manifold',title='Manifold shortfall to RMT + OE',template='plotly_white'),use_container_width=True)
 st.download_button('⬇ Export gap Excel',excel_bytes({'Gap':g,'Wells':d,'Capacities':caps}),'IIC_gap.xlsx')
with t2:
 if second is None:st.info('Upload second workbook to compare.')
 else:
  st.info(mode+ (f' | {missing} unmatched base wells treated as zero; {extra} target-only wells excluded.' if 'overlay' in mode else ''))
  metric=st.selectbox('Metric',METRICS);level=st.radio('Level',['Reservoir','CPS','Manifold','Well'],horizontal=True)
  c=compare(base,second,metric,level)
  x,y,z=st.columns(3);x.metric('Base',f'{c.Base.sum():,.1f}');y.metric('Second',f'{c.Second.sum():,.1f}');z.metric('Delta',f'{c.Delta.sum():+,.1f}')
  st.plotly_chart(px.bar(c.sort_values('Delta',key=abs,ascending=False).head(35),x='Group',y='Delta',color='Delta',color_continuous_scale='RdYlGn',title='Change (second minus base)',template='plotly_white'),use_container_width=True)
  st.plotly_chart(px.bar(c.head(35).melt('Group',value_vars=['Base','Second'],var_name='Scenario',value_name='Rate'),x='Group',y='Rate',color='Scenario',barmode='group',template='plotly_white'),use_container_width=True)
  st.dataframe(c,hide_index=True,use_container_width=True)
  st.write(f'**Summary:** Net {metric} change {c.Delta.sum():+,.1f} mbd; increases {c.loc[c.Delta>0,"Delta"].sum():+,.1f}; reductions {c.loc[c.Delta<0,"Delta"].sum():+,.1f}.')
  for r in c.sort_values('Delta',key=abs,ascending=False).head(5).itertuples():st.write(f'• {r.Group}: {r.Delta:+,.1f} mbd')
  st.download_button('⬇ Export comparison Excel',excel_bytes({'Comparison':c,'Base':base,'Second':second}),'IIC_comparison.xlsx')
with t3:
 d=base if second is None or st.radio('Scenario',['Base','Second'],horizontal=True,key='wellsc')=='Base' else second
 w=st.selectbox('Well',sorted(d.Well.unique()));st.dataframe(d[d.Well==w],use_container_width=True,hide_index=True)
 if second is not None:
  v=compare(base[base.Well==w],second[second.Well==w],'RMT Target','Well')
  if not v.empty:st.plotly_chart(px.bar(v.melt('Group',value_vars=['Base','Second'],var_name='Scenario',value_name='Rate'),x='Group',y='Rate',color='Scenario',barmode='group'),use_container_width=True)
with t4:
 st.subheader('📽️ Automatically generate complete IIC slide pack')
 st.write('Creates editable PowerPoint charts and a management summary using the two uploaded IIC scenarios. Includes reservoir, CPS, manifold, well, capacity-gap plots and key movements.')
 if second is None:st.info('Upload a second IIC file to activate PowerPoint export.')
 else:
  st.caption('The generated presentation uses the same uploaded data and editable facility limits as the dashboard. Charts and numbers are recalculated on each generation.')
  if 'overlay' in mode:st.warning('Target-only scenario: December capacity and agreed-target changes are estimates using November capacities/status, not approved December IIC decisions.')
  if st.button('Generate PowerPoint slide pack',type='primary'):
   with st.spinner('Building charts and summary slides...'):
    try:
     deck,nslides=generate_ppt(base,second,caps,name_a,name_b,mode)
     st.session_state['ppt_data']=deck;st.session_state['ppt_count']=nslides
    except Exception as e:st.error(f'PowerPoint generation failed: {e}')
  if 'ppt_data' in st.session_state:
   st.success(f"{st.session_state['ppt_count']} slides ready.")
   st.download_button('⬇ Download PowerPoint (.pptx)',st.session_state['ppt_data'],file_name='IIC_automatic_comparison.pptx',mime='application/vnd.openxmlformats-officedocument.presentationml.presentation')
with st.expander('Calculation definitions'):
 st.write('Rates are in mbd. Gap shortfalls = max(0, target − capacity). Well constraint is summed well-by-well as min(0, capacity − RMT+OE). CPS limits apply once per system. Comparison delta = second − base. Target-only mode estimates RMT+OE = target / OE, with offline agreed target set to zero.')
