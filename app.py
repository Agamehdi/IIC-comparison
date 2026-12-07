import io
import re
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title='IIC Capacity Gap Studio', page_icon='💧', layout='wide')
st.markdown('''<style>.block-container{padding-top:1.4rem;max-width:1600px}div[data-testid="stMetric"]{background:#f1f6fb;padding:12px;border-radius:12px;border:1px solid #dce7f2}.stTabs [data-baseweb="tab"]{font-weight:700}</style>''', unsafe_allow_html=True)
st.title('💧 IIC Capacity Gap & Month-on-Month Studio')
st.caption('Well → Manifold → CPS → Reservoir | All displayed rates in mbd (thousand barrels/day)')

FIELDS=['RMT Target','RMT + OE','Well Capacity','Agreed Target','Reservoir Requirement + OE','Well Constrained','Well Technical']
BASE_COLS=['Well','Reservoir','CPS','Manifold','Status']

def norm_cps(v):
    s=str(v).strip().upper().replace('-','').replace(' ','')
    return s if s.startswith('CPS') else s

def norm_mf(v):
    s=str(v).strip().upper()
    if 'PWRI' in s or '/PM' in s: return 'PWRI'
    if 'STATION' in s or '/SM' in s or s=='SM': return 'SM'
    m=re.search(r'FM\s*0*(\d+)',s)
    return 'FM'+m.group(1).zfill(2) if m else s

def read_book(data):
    return pd.ExcelFile(io.BytesIO(data),engine='openpyxl')

def numeric(s): return pd.to_numeric(s,errors='coerce').fillna(0)/1000

def read_full(data):
    x=read_book(data)
    if 'Input Summary' not in x.sheet_names: raise ValueError('No Input Summary sheet. Upload a full IIC workbook, or use the target-only overlay.')
    raw=pd.read_excel(x,sheet_name='Input Summary',header=3,usecols='A:I',engine='openpyxl')
    raw.columns=['Well','Status','Reservoir','CPS','Manifold','Reservoir Requirement + OE','Well Constrained','Well Technical','Agreed Target']
    raw=raw[raw.Well.notna() & raw.Reservoir.notna()].copy()
    raw['Well']=raw.Well.astype(str).str.strip().str.upper()
    raw['CPS']=raw.CPS.map(norm_cps)
    raw['Manifold']=raw.Manifold.map(norm_mf)
    raw['Status']=raw.Status.fillna('Unknown').astype(str)
    for c in ['Reservoir Requirement + OE','Well Constrained','Well Technical','Agreed Target']:raw[c]=numeric(raw[c])
    raw['Well Capacity']=raw['Well Constrained']
    raw['RMT + OE']=raw['Reservoir Requirement + OE']
    raw['RMT Target']=0.
    if 'RMT' in x.sheet_names:
        r=pd.read_excel(x,sheet_name='RMT',engine='openpyxl')
        r.columns=[str(z).strip() for z in r.columns]
        if 'Well' in r.columns:
            r=r[r.Well.notna()].copy();r['Well']=r.Well.astype(str).str.strip().str.upper()
            target=next((c for c in r.columns if 'IIC_RMT Rate' in c),None)
            if target:
                d=pd.to_numeric(r[target],errors='coerce').groupby(r.Well).sum()/1000
                raw['RMT Target']=raw.Well.map(d).fillna(0)
    # Extract decision-sheet capacity inputs (mbd), with merged cell values at the CPS first row.
    caps=[]
    if 'IIC Decision-Revised' in x.sheet_names:
        ws=pd.read_excel(x,sheet_name='IIC Decision-Revised',header=None,engine='openpyxl')
        groups=[(17,19,'CPS1'),(20,21,'CPS2'),(22,23,'CPS3'),(24,26,'CPS4'),(27,31,'CPS5'),(33,34,'CPS6'),(35,38,'CPS7'),(44,46,'PWRI1')]
        for start,end,cps in groups:
            for row in range(start,end+1):
                z=ws.iloc[row-1]
                mf=norm_mf(z.iloc[13]) if pd.notna(z.iloc[13]) else '' # N
                if not mf or mf=='NAN':continue
                cap=pd.to_numeric(z.iloc[15],errors='coerce') # P
                cpscap=pd.to_numeric(z.iloc[10],errors='coerce') if row==start else np.nan # K
                if cps=='PWRI1':
                    mf='CPS'+str([1,4,5][row-44])+'_SM'
                caps.append({'CPS':cps,'Manifold':mf,'MF Capacity':cap,'CPS Capacity':cpscap})
    capdf=pd.DataFrame(caps)
    # PWRI is represented as a separate injection system, not double-counted in source-water CPS.
    raw['System']=np.where(raw.Manifold.eq('PWRI'),'PWRI1',raw.CPS)
    raw['Facility Manifold']=np.where(raw.Manifold.eq('PWRI'),raw.CPS+'_SM',raw.Manifold)
    return raw,capdf

def read_target_sheet(data,sheet):
    x=read_book(data)
    t=pd.read_excel(x,sheet_name=sheet,header=None,engine='openpyxl')
    out=[]
    for wellcol,ratecol,res in [(1,2,'Mishrif'),(4,5,'Main Pay'),(7,8,'Upper Shale')]:
        if t.shape[1]<=ratecol:continue
        for _,r in t.iloc[1:].iterrows():
            w=r.iloc[wellcol];v=pd.to_numeric(r.iloc[ratecol],errors='coerce')
            if pd.notna(w) and pd.notna(v) and str(w).strip().upper() not in ['TOTAL','WELL_MISHRIF','WELL_MAIN PAY']:
                out.append({'Well':str(w).strip().upper(),'Reservoir':res,'RMT Target':float(v)/1000})
    return pd.DataFrame(out).drop_duplicates(['Well','Reservoir'],keep='last')

def overlay(base,targets,oe_nr=.85,oe_sr=.90):
    d=base.copy();t=targets.set_index(['Well','Reservoir'])['RMT Target']
    d['RMT Target']=pd.MultiIndex.from_frame(d[['Well','Reservoir']]).map(t)
    missing=d['RMT Target'].isna()
    d.loc[missing,'RMT Target']=0
    d['RMT + OE']=d['RMT Target']/np.where(d.CPS.isin(['CPS6','CPS7']),oe_sr,oe_nr)
    d['Reservoir Requirement + OE']=d['RMT + OE']
    d['Agreed Target']=np.minimum(d['RMT + OE'],d['Well Capacity'])
    d.loc[d.Status.str.lower().eq('offline'),'Agreed Target']=0
    return d,missing.sum(),len(set(targets.Well)-set(base.Well))

def gap_table(d,caps):
    grp=d.groupby(['System','Facility Manifold'],dropna=False,as_index=False)[FIELDS].sum()
    grp=grp.rename(columns={'System':'CPS','Facility Manifold':'Manifold'})
    if not caps.empty:
        grp=grp.merge(caps[['CPS','Manifold','MF Capacity']],on=['CPS','Manifold'],how='left')
    else:grp['MF Capacity']=np.nan
    grp['MF Injection Rate']=np.minimum(grp['Agreed Target'],grp['MF Capacity'])
    grp['MF Injection Rate']=grp['MF Injection Rate'].fillna(grp['Agreed Target'])
    well_def=d.assign(_deficit=np.minimum(0,d['Well Capacity']-d['RMT + OE'])).groupby(['System','Facility Manifold'])['_deficit'].sum().reset_index()
    grp=grp.merge(well_def,left_on=['CPS','Manifold'],right_on=['System','Facility Manifold'],how='left').drop(columns=['System','Facility Manifold'])
    grp['Well Constraint to RMT+OE']=grp.pop('_deficit')
    grp['MF Shortfall to Agreed']=np.maximum(0,grp['Agreed Target']-grp['MF Capacity'])
    grp['MF Shortfall to RMT+OE']=np.maximum(0,grp['RMT + OE']-grp['MF Capacity'])
    cp=grp.groupby('CPS',as_index=False)['MF Injection Rate'].sum().rename(columns={'MF Injection Rate':'Manifold Available'})
    if not caps.empty:
        cpc=caps.groupby('CPS',as_index=False)['CPS Capacity'].max()
        cp=cp.merge(cpc,on='CPS',how='left')
    else:cp['CPS Capacity']=np.nan
    cp['CPS Injection Rate']=np.minimum(cp['Manifold Available'],cp['CPS Capacity']).fillna(cp['Manifold Available'])
    cp['CPS Shortfall to Agreed']=np.maximum(0,grp.groupby('CPS')['Agreed Target'].sum().reindex(cp.CPS).to_numpy()-cp['CPS Capacity'].fillna(np.inf))
    cp['CPS Shortfall to RMT+OE']=np.maximum(0,grp.groupby('CPS')['RMT + OE'].sum().reindex(cp.CPS).to_numpy()-cp['CPS Capacity'].fillna(np.inf))
    return grp.merge(cp.drop(columns=['Manifold Available']),on='CPS',how='left')

def style_gap(df):
    show=df.copy()
    show['High Gap']=np.where(show['MF Shortfall to RMT+OE']>10,'HIGH','')
    ordered=['CPS','Manifold','RMT Target','RMT + OE','Well Capacity','Agreed Target','MF Capacity','MF Injection Rate','CPS Capacity','CPS Injection Rate','High Gap','Well Constraint to RMT+OE','MF Shortfall to Agreed','MF Shortfall to RMT+OE','CPS Shortfall to Agreed','CPS Shortfall to RMT+OE']
    show=show[ordered]
    return show.style.format({c:'{:,.1f}' for c in show.select_dtypes('number').columns},na_rep='N/A').apply(lambda col: ['background-color: #f9d8a6' if pd.notna(v) and v>10 else ('background-color: #e5f1dc' if pd.notna(v) else '') for v in col], subset=['MF Shortfall to Agreed','MF Shortfall to RMT+OE','CPS Shortfall to Agreed','CPS Shortfall to RMT+OE']).apply(lambda col: ['background-color: #f3c2a6' if pd.notna(v) and v < -10 else '' for v in col], subset=['Well Constraint to RMT+OE'])

def download_excel(tables,name):
    b=io.BytesIO()
    with pd.ExcelWriter(b,engine='openpyxl') as writer:
        for k,v in tables.items():v.to_excel(writer,sheet_name=k[:31],index=False)
    st.download_button('⬇ Download Excel report',b.getvalue(),file_name=name,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

def filters(d,key):
    a,b,c=st.columns(3)
    reservoirs=a.multiselect('Reservoir',sorted(d.Reservoir.dropna().unique()),key=key+'r')
    systems=b.multiselect('CPS / system',sorted(d.System.dropna().unique()),key=key+'s')
    mfs=c.multiselect('Manifold',sorted(d['Facility Manifold'].dropna().unique()),key=key+'m')
    if reservoirs:d=d[d.Reservoir.isin(reservoirs)]
    if systems:d=d[d.System.isin(systems)]
    if mfs:d=d[d['Facility Manifold'].isin(mfs)]
    return d

def metrics(d):
    cols=st.columns(5)
    for box,(label,val) in zip(cols,[('RMT target',d['RMT Target'].sum()),('RMT + OE',d['RMT + OE'].sum()),('Well capacity',d['Well Capacity'].sum()),('Agreed target',d['Agreed Target'].sum()),('Wells',len(d))]):
        box.metric(label,f'{val:,.1f}' if label!='Wells' else str(int(val)))

with st.sidebar:
    st.header('📁 Load IIC data')
    nov=st.file_uploader('Base IIC workbook (November)',type=['xlsx'],key='base')
    other=st.file_uploader('Second IIC workbook or target-only workbook',type=['xlsx'],key='second')
    st.caption('Upload a full IIC workbook containing Input Summary, or a target-only workbook with month tabs.')
    st.divider()
    st.subheader('Target overlay assumptions')
    oe_nr=st.number_input('North Rumaila OE',min_value=.01,max_value=1.,value=.85,step=.01)
    oe_sr=st.number_input('South Rumaila OE',min_value=.01,max_value=1.,value=.90,step=.01)
    st.caption('For target-only files, technical/facility capacities and well status are carried forward from base IIC. Agreed targets are estimated, not approved decisions.')

if nov is None:
    st.info('Upload the November full IIC workbook to begin. Then optionally upload December for comparison.')
    st.stop()
try:
    base,caps=read_full(nov.getvalue())
except Exception as e:
    st.error(f'Could not parse base workbook: {e}');st.stop()

second=None;mode='';unmatched=0;extra=0
if other:
    try:
        x=read_book(other.getvalue())
        if 'Input Summary' in x.sheet_names:
            second,_=read_full(other.getvalue());mode='Full IIC workbook'
        else:
            options=[s for s in x.sheet_names if re.search(r'(dec|nov|jan|feb|mar|apr|may|jun|jul|aug|sep|oct)[- ]?20',s,re.I)]
            if not options:options=x.sheet_names
            chosen=st.sidebar.selectbox('Target sheet to apply',options,index=next((i for i,s in enumerate(options) if 'dec' in s.lower()),0))
            target=read_target_sheet(other.getvalue(),chosen)
            second,unmatched,extra=overlay(base,target,oe_nr,oe_sr);mode=f'Target-only overlay: {chosen}'
    except Exception as e:st.error(f'Second workbook error: {e}')

st.sidebar.divider()
st.sidebar.subheader('Facility capacities')
st.sidebar.caption('Editable source: IIC Decision-Revised. Units: mbd. Missing limits are treated as unbounded and flagged.')
if not caps.empty:
    caps=st.sidebar.data_editor(caps,num_rows='dynamic',hide_index=True,key='capacity_editor',use_container_width=True)
    for col in ['MF Capacity','CPS Capacity']:caps[col]=pd.to_numeric(caps[col],errors='coerce')

one,two,three=st.tabs(['📊 Capacity Gap Table','🔁 Compare Two IICs','🔎 Well Explorer'])
with one:
    st.subheader('Capacity gap table')
    label=st.radio('IIC scenario',['Base IIC']+(['Second IIC'] if second is not None else []),horizontal=True)
    d=base if label=='Base IIC' else second
    d=filters(d,'gap')
    metrics(d)
    g=gap_table(d,caps)
    st.dataframe(style_gap(g),use_container_width=True,height=540,hide_index=True)
    st.caption('Gap signs: well constraint is negative when well capacity < RMT+OE; manifold/CPS shortfalls are positive. CPS metrics are repeated on manifold rows and must not be summed across rows.')
    p=px.bar(g,x='CPS',y='MF Shortfall to RMT+OE',color='Manifold',title='Manifold capacity shortfall to RMT + OE',barmode='stack',template='plotly_white')
    st.plotly_chart(p,use_container_width=True)
    if g['MF Capacity'].isna().any():st.warning('Some manifold capacity limits are missing. Their injection rates are assumed equal to agreed targets.')
    download_excel({'Gap Table':g,'Well Data':d,'Capacity Inputs':caps},'IIC_capacity_gap.xlsx')

with two:
    st.subheader('Compare two IIC scenarios')
    if second is None:st.info('Upload a second full IIC workbook or a target-only workbook to enable comparison.')
    else:
        st.info(f'Comparison mode: {mode}.' + (f' {unmatched} base wells had no matching target and were set to zero; {extra} target-only wells are absent from base IIC and are excluded.' if 'overlay' in mode else ''))
        metric=st.selectbox('Metric',FIELDS,index=0)
        level=st.radio('Compare by',['Reservoir','CPS','Manifold','Well'],horizontal=True)
        a=base.copy();b=second.copy()
        for d in (a,b):d['Manifold Group']=d.System+' / '+d['Facility Manifold']
        keys={'Reservoir':['Reservoir'],'CPS':['System'],'Manifold':['System','Facility Manifold'],'Well':['Well','Reservoir']}[level]
        left=a.groupby(keys,dropna=False)[metric].sum().rename('Base')
        right=b.groupby(keys,dropna=False)[metric].sum().rename('Second')
        comp=pd.concat([left,right],axis=1).fillna(0).reset_index()
        comp['Delta']=comp.Second-comp.Base
        comp['Delta %']=np.where(comp.Base.ne(0),100*comp.Delta/comp.Base,np.nan)
        comp['Direction']=np.select([comp.Delta>0.00001,comp.Delta<-.00001],['Increase','Decrease'],default='Unchanged')
        comp['Group']=comp[keys].astype(str).agg(' / '.join,axis=1)
        x,y,z,w=st.columns(4)
        x.metric('Base',f'{comp.Base.sum():,.1f} mbd')
        y.metric('Second',f'{comp.Second.sum():,.1f} mbd')
        z.metric('Net change',f'{comp.Delta.sum():+,.1f} mbd')
        w.metric('Changed groups',str((comp.Direction!='Unchanged').sum()))
        chart=comp.sort_values('Delta',key=abs,ascending=False).head(35)
        st.plotly_chart(px.bar(chart,x='Group',y='Delta',color='Direction',color_discrete_map={'Increase':'#15803d','Decrease':'#dc2626','Unchanged':'#64748b'},title=f'{metric} change (second minus base)',template='plotly_white'),use_container_width=True)
        long=chart.melt(id_vars='Group',value_vars=['Base','Second'],var_name='Scenario',value_name='Rate')
        st.plotly_chart(px.bar(long,x='Group',y='Rate',color='Scenario',barmode='group',title='Side-by-side comparison',template='plotly_white'),use_container_width=True)
        st.dataframe(comp.drop(columns='Group').style.format({'Base':'{:,.2f}','Second':'{:,.2f}','Delta':'{:+,.2f}','Delta %':'{:+,.1f}%'}),hide_index=True,use_container_width=True,height=420)
        st.markdown('#### Automatic difference summary')
        st.write(f'**Net {metric} change:** {comp.Delta.sum():+,.1f} mbd. **Increases:** {comp.loc[comp.Delta>0,"Delta"].sum():+,.1f} mbd; **decreases:** {comp.loc[comp.Delta<0,"Delta"].sum():+,.1f} mbd.')
        for _,r in comp.reindex(comp.Delta.abs().sort_values(ascending=False).index).head(5).iterrows():st.write(f'• {r["Group"]}: {r["Delta"]:+,.1f} mbd ({r["Base"]:,.1f} → {r["Second"]:,.1f})')
        g1=gap_table(base,caps);g2=gap_table(second,caps)
        gg=g1.merge(g2,on=['CPS','Manifold'],suffixes=('_Base','_Second'),how='outer')
        for c in ['MF Shortfall to Agreed','MF Shortfall to RMT+OE','CPS Shortfall to Agreed','CPS Shortfall to RMT+OE']:
            gg[c+' Δ']=gg[c+'_Second'].fillna(0)-gg[c+'_Base'].fillna(0)
        st.markdown('#### Capacity gap movement')
        st.dataframe(gg[['CPS','Manifold']+[c for c in gg.columns if c.endswith(' Δ')]],use_container_width=True,hide_index=True)
        download_excel({'Comparison':comp.drop(columns='Group'),'Gap Movement':gg,'Base Wells':base,'Second Wells':second},'IIC_month_comparison.xlsx')
with three:
    st.subheader('Well-by-well detail')
    data=base if second is None else st.radio('Scenario',['Base','Second'],horizontal=True,key='well_scenario')
    if isinstance(data,str):data=base if data=='Base' else second
    well=st.selectbox('Well',sorted(data.Well.unique()))
    w=data[data.Well==well]
    st.dataframe(w,use_container_width=True,hide_index=True)
    if second is not None:
        a=base[base.Well==well];b=second[second.Well==well]
        if len(a) and len(b):
            chart=pd.DataFrame({'Metric':FIELDS,'Base':[a[k].sum() for k in FIELDS],'Second':[b[k].sum() for k in FIELDS]}).melt('Metric',var_name='Scenario',value_name='Rate')
            st.plotly_chart(px.bar(chart,x='Metric',y='Rate',color='Scenario',barmode='group',template='plotly_white'),use_container_width=True)

with st.expander('Calculation definitions and important limitations'):
    st.markdown('''- **RMT + OE:** full IIC uses the workbook's Reservoir Requirement + OE field; target-only overlay uses RMT / OE (North 0.85, South 0.90 by default).
- **Well capacity:** sum of well constrained rates at the operating-pressure basis, not the 2900 psi technical rate. **Well constraint:** min(0, well capacity − RMT + OE).
- **MF injection:** min(agreed target, maximum manifold capacity). **MF shortfall:** max(0, target − manifold capacity), evaluated for agreed and RMT + OE separately.
- **CPS injection:** min(sum of MF injection rates, CPS maximum capacity). **CPS shortfall:** max(0, sum of target − CPS maximum capacity). CPS limits apply once per CPS, not once per manifold.
- **PWRI:** separated as PWRI1; source-water CPS totals exclude PWRI wells to avoid double-counting.
- **Target-only overlay:** carries forward capacities and status, estimates agreed targets as min(RMT + OE, well constrained capacity), sets offline wells' agreed target to zero. This is a planning sensitivity, **not** an approved December IIC.
- The supplied reference image is a different scenario from the uploaded November IIC workbook. Gap totals will therefore not necessarily match the image. The workbook's decision-sheet capacities can be edited in the sidebar. No unsupported capacity values are invented.
- **Comparison delta** is always second minus base. Blank target rows in the overlay are treated as zero; review unmatched wells before using results for decisions.''')
