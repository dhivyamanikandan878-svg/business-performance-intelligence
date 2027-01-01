import pandas as pd, numpy as np, json, matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
r=np.random.default_rng(26); O=''
# T1 raw simulated data with deliberate quality issues
n=1200
d=pd.DataFrame({'lead_id':[f'L{i:04d}' for i in range(n)],
'date':pd.Timestamp('2026-01-01')+pd.to_timedelta(r.integers(0,334,n),'D'),
'source':r.choice(['Website','Referral','LinkedIn','Ads','Events'],n,p=[.28,.15,.2,.27,.1]),
'region':r.choice(['North','South','East','West'],n),
'owner':r.choice(['Asha','Bala','Charan','Divya','Esha'],n),
'activities':r.integers(1,12,n)})
p=d.source.map({'Website':.18,'Referral':.34,'LinkedIn':.17,'Ads':.09,'Events':.22})+(d.activities-6)*.012
p[d.date.dt.month==8]*=.4
d['converted']=(r.random(n)<p).astype(int)
d['revenue']=(d.converted*r.normal(45000,9000,n)).round()
d['project_status']=np.where(d.converted==1,r.choice(['On time','Delayed','In progress'],n,p=[.6,.2,.2]),'No project')
raw=d.copy(); raw['date']=raw.date.dt.strftime('%Y-%m-%d')
raw.loc[r.choice(n,40,False),'region']=np.nan
i=r.choice(n,60,False); raw.loc[i,'source']=raw.loc[i,'source'].str.lower()+' '
raw=pd.concat([raw,raw.sample(25,random_state=1)]); raw.to_csv(O+'1_raw_data.csv',index=False)
c=raw.drop_duplicates('lead_id').copy()
c['source']=c.source.str.strip().str.lower().map({s.lower():s for s in d.source.unique()})
c['region']=c.region.fillna('Unknown'); c['date']=pd.to_datetime(c.date)
assert len(c)==n and c.lead_id.is_unique and c.source.notna().all() and (c.revenue>=0).all()
c['month']=c.date.dt.strftime('%Y-%m'); c.to_csv(O+'1_clean_data.csv',index=False)
def agg(k):
    g=c.groupby(k).agg(leads=('lead_id','size'),conversions=('converted','sum'),revenue=('revenue','sum'),activities=('activities','sum'))
    g['conv_%']=(g.conversions/g.leads*100).round(1); return g
m,s,o,reg=agg('month'),agg('source'),agg('owner'),agg('region')
conv=c.converted.mean()*100; rev=c.revenue.sum(); won=c[c.converted==1]
done=won[won.project_status!='In progress']; ontime=(done.project_status=='On time').mean()*100
# T5 anomaly: monthly conversion z-score
z=(m['conv_%']-m['conv_%'].mean())/m['conv_%'].std(); bad=list(z[z<-1.5].index)
best,worst=s['conv_%'].idxmax(),s['conv_%'].idxmin()
hi=c[c.activities>=7].converted.mean()*100; lo=c[c.activities<7].converted.mean()*100
# T3 KPI sheet with live formulas
wb=Workbook(); w=wb.active; w.title='KPIs'; dw=wb.create_sheet('Data')
cols=['lead_id','month','source','region','owner','activities','converted','revenue','project_status']
dw.append(cols)
for row in c[cols].values.tolist(): dw.append(row)
L=n+1; w.append(['KPI','Value','Target','Status','Definition'])
K=[('Total leads',f'=COUNTA(Data!A2:A{L})',1100,'Count of leads'),
('Conversions',f'=SUM(Data!G2:G{L})',250,'Won leads'),
('Conversion rate %','=ROUND(B3/B2*100,1)',20,'Conversions / leads'),
('Revenue (INR)',f'=SUM(Data!H2:H{L})',12000000,'Sum of won revenue'),
('Avg deal (INR)','=ROUND(B5/B3,0)',45000,'Revenue / conversions'),
('On-time delivery %',f'=ROUND(COUNTIF(Data!I2:I{L},"On time")/(COUNTIF(Data!I2:I{L},"On time")+COUNTIF(Data!I2:I{L},"Delayed"))*100,1)',80,'On time / closed projects'),
('Activities per lead',f'=ROUND(AVERAGE(Data!F2:F{L}),1)',6,'Team effort')]
for j,(a,f,t,df) in enumerate(K,2): w.append([a,f,t,f'=IF(B{j}>=C{j},"On track","Below target")',df])
mw=wb.create_sheet('Monthly',1); mw.append(['month']+list(m.columns))
for k,v in m.iterrows(): mw.append([k]+v.tolist())
for sh in wb:
    for x in sh[1]: x.font=Font(bold=True,color='FFFFFF'); x.fill=PatternFill('solid',fgColor='12344D')
    for x in 'ABCDEFGHI': sh.column_dimensions[x].width=20
ab=wb.create_sheet('About'); ab.append(['Submitted by: Dhivya M | B.Tech Information Technology, 2nd Year | Dhanalakshmi College of Engineering']); ab.append(['Data: simulated sample data']); ab.column_dimensions['A'].width=110
wb.save(O+'3_KPI_sheet.xlsx')
def chart(name,ser,title,kind):
    plt.figure(figsize=(7,3)); ser.plot(kind=kind,color='#139fb0'); plt.title(title); plt.xlabel(''); plt.tight_layout(); plt.savefig(name,dpi=130); plt.close()
chart('a.png',m.revenue,'Monthly revenue (INR)','line'); chart('b.png',m['conv_%'],'Monthly conversion %','bar'); chart('c.png',s['conv_%'],'Conversion % by source','bar')
NOTE='Data note: this study uses simulated sample data created for demonstration. It is not data from a real company.'
def report(file,title,secs):
    D=Document(); D.add_heading(title,0); D.add_paragraph('Project 26T-M2-DA-P02: Business Performance Intelligence'); D.add_paragraph('Submitted by: Dhivya M | B.Tech Information Technology, 2nd Year | Dhanalakshmi College of Engineering'); D.add_paragraph(NOTE)
    for h,items in secs:
        D.add_heading(h,1)
        for x in items:
            if isinstance(x,pd.DataFrame):
                t=D.add_table(rows=1,cols=len(x.columns)+1,style='Light Grid Accent 1')
                for j,v in enumerate([x.index.name]+list(x.columns)): t.rows[0].cells[j].text=str(v)
                for k,v in zip(x.index,x.values.tolist()):
                    for j,val in enumerate([k]+v): t.add_row if False else None
                    cells=t.add_row().cells
                    for j,val in enumerate([k]+v): cells[j].text=f'{val:,.1f}' if isinstance(val,float) and val%1 else (f'{int(val):,}' if not isinstance(val,str) else val)
            elif x.endswith('.png'): D.add_picture(x,width=Inches(6))
            else: D.add_paragraph(x,style='List Bullet')
    D.save(O+file)
F=[f'{best} converts best ({s.loc[best,"conv_%"]}%), {worst} worst ({s.loc[worst,"conv_%"]}%).',
f'Leads with 7+ activities convert at {hi:.1f}% vs {lo:.1f}% for fewer (association, not proof of cause).',
f'Unusually low conversion month(s), z-score below -1.5: {", ".join(bad) or "none"}.',
f'Overall: {n:,} leads, {conv:.1f}% conversion, INR {rev:,.0f} revenue, {ontime:.1f}% on-time delivery.']
report('2_EDA_report.docx','EDA and Insight Report',[('Data preparation (T1)',[f'Raw rows: {len(raw)}; duplicates removed: {len(raw)-n}.','Source text standardised; missing regions marked Unknown.','Validated: unique IDs, no missing source, no negative revenue.']),('Trends',['a.png','b.png']),('Source patterns',['c.png',s]),('Key insights',F)])
report('5_findings_report.docx','Analytical Findings Report',[('Method',['Monthly conversion z-scores for anomalies; group comparison for performance.']),('Findings',F),('Monthly trend',[m]),('Team performance',[o]),('Regional performance',[reg]),('Business issues',[f'{worst} leads convert poorly.',f'On-time delivery is {ontime:.1f}% against an 80% target.','Low months need a cause review; the data alone does not explain them.'])])
report('6_decision_report.docx','Management Decision Report (AI-assisted)',[('Evidence',['c.png','b.png']+F),('Recommendations',[f'Review {worst} targeting; test moving part of its budget to {best}. Measure conversion after 6 weeks.','Trial a minimum of 7 follow-ups on half of new leads and compare results.','Investigate the low-conversion month(s) and set a monthly alert.','Hold a weekly review of delayed projects to reach 80% on-time.']),('Limitations',['Simulated data; cost per source is not included, so ROI cannot be judged.'])])
# T4 dashboard
rows=c[['month','source','region','owner','converted','revenue']].values.tolist()
H='''<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Business Performance Intelligence</title>
<style>body{font-family:sans-serif;background:#f3f6f8;color:#12344d;margin:16px}select{padding:8px;margin:4px}.c{background:#fff;border-radius:8px;padding:12px;margin:10px 0}.k{display:inline-block;margin-right:24px;font-size:22px}.r{display:flex;align-items:center;cursor:pointer;margin:4px 0}.r span{width:80px}.r i{height:16px;background:#139fb0;margin-right:6px}small{display:block}</style>
<h2>Business Performance Intelligence</h2><p>Submitted by: Dhivya M | B.Tech Information Technology, 2nd Year | Dhanalakshmi College of Engineering</p><small>Simulated sample data. Tap a bar to drill down.</small><div id="f"></div><button onclick="sel={};draw()">Reset</button><div id="o"></div>
<script>const D=__D__,N=['month','source','region','owner'];let sel={};
function draw(){f.innerHTML='';N.forEach((n,i)=>{let s=document.createElement('select');s.add(new Option('All '+n,''));[...new Set(D.map(r=>r[i]))].sort().forEach(v=>s.add(new Option(v,v)));s.value=sel[i]||'';s.onchange=()=>{sel[i]=s.value;draw()};f.append(s)});
let x=D.filter(r=>N.every((n,i)=>!sel[i]||r[i]==sel[i])),sum=(a,j)=>a.reduce((t,r)=>t+r[j],0),w=sum(x,4);
o.innerHTML=`<div class="c"><span class="k">Leads <b>${x.length}</b></span><span class="k">Won <b>${w}</b></span><span class="k">Conv <b>${(w/x.length*100||0).toFixed(1)}%</b></span><span class="k">Revenue <b>₹${sum(x,5).toLocaleString('en-IN')}</b></span></div>`;
[[0,5,'Revenue by month'],[1,4,'Conversions by source'],[2,5,'Revenue by region'],[3,4,'Conversions by owner']].forEach(([i,j,t])=>{let g={};x.forEach(r=>g[r[i]]=(g[r[i]]||0)+r[j]);let max=Math.max(1,...Object.values(g)),c=document.createElement('div');c.className='c';c.innerHTML='<b>'+t+'</b>';Object.keys(g).sort().forEach(k=>{let d=document.createElement('div');d.className='r';d.innerHTML=`<span>${k}</span><i style="width:${g[k]/max*50}%"></i>${g[k].toLocaleString('en-IN')}`;d.onclick=()=>{sel[i]=k;draw()};c.append(d)});o.append(c)})}draw()</script>'''
open(O+'4_dashboard.html','w').write(H.replace('__D__',json.dumps(rows)))
print('\n'.join(F)); print(len(raw),len(raw)-n)
