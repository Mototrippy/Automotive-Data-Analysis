import numpy as np, pandas as pd, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from pathlib import Path
ROOT=Path(__file__).resolve().parent.parent
r=np.random.default_rng(7)
dealers=[('D01','Salem Central','Salem','West'),('D02','Coimbatore Motors','Coimbatore','West'),('D03','Chennai South','Chennai','North'),('D04','Madurai Auto Hub','Madurai','South'),('D05','Trichy Wheels','Tiruchirappalli','Central')]
veh=[('Astra','Base','Hatchback','Petrol',620000),('Astra','Top','Hatchback','CNG',760000),('Nova','Mid','Sedan','Petrol',1050000),('Terra','Mid','SUV','Diesel',1420000),('Terra','Top','SUV','Petrol',1680000),('Volt','Top','SUV','Electric',1850000)]
people=['Arun','Divya','Karthik','Meena','Suresh','Priya','Vijay','Lakshmi','Ravi','Anitha']
dates=pd.date_range('2025-01-01','2026-11-30')
w=np.where(dates.month.isin([1,10,11]),1.5,1.0)*np.where(dates.year==2026,1.12,1.0)
rows=[]
for i,d in enumerate(sorted(r.choice(dates,3000,p=w/w.sum()))):
    k=r.choice(5,p=[.2,.25,.3,.13,.12]); v=veh[r.choice(6,p=[.22,.16,.17,.2,.15,.1])]; dl=dealers[k]
    units=int(r.choice([1,2,3],p=[.93,.05,.02])); price=int(round(v[4]*r.uniform(.98,1.03),-2))
    cost=int(round(v[4]*r.uniform(.89,.94),-2)); disc=int(round(price*units*r.uniform(0,.075),-2))
    rows.append([f'INV{i+1:05d}',pd.Timestamp(d).date(),dl[0],dl[1],dl[2],dl[3],v[0],v[1],v[2],v[3],people[k*2+r.integers(2)],units,price,cost,disc])
cols='InvoiceNo InvoiceDate DealerID Dealer City Region Model Variant Segment FuelType Salesperson Units SellingPrice UnitCost Discount'.split()
s=pd.DataFrame(rows,columns=cols)
m=s.assign(Month=pd.to_datetime(s.InvoiceDate).dt.to_period('M'),Rev=s.Units*s.SellingPrice-s.Discount).groupby(['DealerID','Month']).Rev.sum().reset_index()
t=pd.DataFrame({'DealerID':m.DealerID,'MonthStart':m.Month.dt.to_timestamp().dt.date,'TargetRevenue':(m.Rev*r.uniform(.88,1.15,len(m))).round(-5).astype(int)})
# messy raw file for Power Query practice
raw=s.copy()
idx=r.choice(len(raw),300,replace=False)
raw.loc[idx[:100],'Dealer']=raw.loc[idx[:100],'Dealer'].str.upper()
raw.loc[idx[100:200],'Model']='  '+raw.loc[idx[100:200],'Model'].str.lower()+' '
raw.loc[idx[200:],'City']=raw.loc[idx[200:],'City']+'  '
raw=pd.concat([raw,raw.sample(40,random_state=1)]).sample(frac=1,random_state=2)
raw.to_csv(ROOT/'data'/'raw_sales.csv',index=False); t.to_csv(ROOT/'data'/'targets.csv',index=False)

wb=Workbook(); D=wb.active; D.title='Dashboard'
H=PatternFill('solid',fgColor='1F3864'); hf=Font(name='Arial',bold=True,color='FFFFFF'); f=Font(name='Arial'); b=Font(name='Arial',bold=True)
def sheet(name,df,extra=()):
    ws=wb.create_sheet(name); ws.append(list(df.columns)+[e[0] for e in extra])
    for n,row in enumerate(df.itertuples(index=False),2):
        ws.append(list(row)+[e[1].format(n=n) for e in extra])
    for row in ws.iter_rows():
        for c in row: c.font=f
    for i,h in enumerate(ws[1]):
        ws.column_dimensions[h.column_letter].width=18
        if h.value in('InvoiceDate','MonthStart'):
            for c in ws[h.column_letter][1:]: c.number_format='dd-mmm-yyyy'
    tb=Table(displayName=name,ref=ws.dimensions); tb.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True); ws.add_table(tb); ws.freeze_panes='A2'
    return ws
sheet('Sales',s,[('Revenue','=L{n}*M{n}-O{n}'),('TotalCost','=L{n}*N{n}'),('GrossProfit','=P{n}-Q{n}')])
sheet('Targets',t)
N=len(s)+1
rng=lambda c:f'Sales!${c}$2:${c}${N}'
REV,GP,DT,U=rng('P'),rng('R'),rng('B'),rng('L')
D['A1']='Automotive Retail Sales & Profitability Dashboard (sample data, INR)'; D['A1'].font=Font(name='Arial',bold=True,size=16,color='1F3864')
D['A2']='Select year:'; D['B2']=2026; D['B2'].fill=PatternFill('solid',fgColor='FFF2CC'); D['B2'].font=Font(name='Arial',color='0000FF',bold=True)
from openpyxl.worksheet.datavalidation import DataValidation
dv=DataValidation(type='list',formula1='"2025,2026"'); D.add_data_validation(dv); dv.add('B2')
D['C2']='All figures cover Jan–Nov of the selected year, so years compare like for like.'; D['C2'].font=Font(name='Arial',italic=True,size=9)
per=f'{DT},">="&DATE($B$2,1,1),{DT},"<"&DATE($B$2,12,1)'
money='[>=10000000]₹0.00,,," B";₹#,##0'
money='₹#,##0'
def put(c,v,fmt=None,font=f):
    D[c]=v; D[c].font=font
    if fmt: D[c].number_format=fmt
def head(row,labels):
    for i,l in enumerate(labels):
        c=D.cell(row,i+1,l); c.font=hf; c.fill=H; c.alignment=Alignment(horizontal='center')
head(4,['Revenue','Gross Profit','Margin %','Units','Target Achieved %','Revenue YoY %'])
tper=f'Targets!$B$2:$B${len(t)+1},">="&DATE($B$2,1,1),Targets!$B$2:$B${len(t)+1},"<"&DATE($B$2,12,1)'
put('A5',f'=SUMIFS({REV},{per})',money,b); put('B5',f'=SUMIFS({GP},{per})',money,b); put('C5','=IFERROR(B5/A5,0)','0.0%',b)
put('D5',f'=SUMIFS({U},{per})','#,##0',b); put('E5',f'=IFERROR(A5/SUMIFS(Targets!$C$2:$C${len(t)+1},{tper}),0)','0.0%',b)
put('F5',f'=IFERROR(A5/SUMIFS({REV},{DT},">="&DATE($B$2-1,1,1),{DT},"<"&DATE($B$2-1,12,1))-1,"n/a")','0.0%',b)
def block(start,label,col,items):
    head(start,[label,'Revenue','Gross Profit','Margin %','Units'])
    for i,x in enumerate(items):
        n=start+1+i; crit=f'{rng(col)},A{n},{per}'
        put(f'A{n}',x); put(f'B{n}',f'=SUMIFS({REV},{crit})',money); put(f'C{n}',f'=SUMIFS({GP},{crit})',money)
        put(f'D{n}',f'=IFERROR(C{n}/B{n},0)','0.0%'); put(f'E{n}',f'=SUMIFS({U},{crit})','#,##0')
    return start+len(items)
e1=block(7,'Dealer','D',[d[1] for d in dealers])
e2=block(e1+2,'Model','G',['Astra','Nova','Terra','Volt'])
ms=e2+2; head(ms,['Month','Revenue','Gross Profit'])
for k in range(1,12):
    n=ms+k; put(f'A{n}',dt.date(2000,k,1),'mmm')
    for c,src in (('B',REV),('C',GP)):
        put(f'{c}{n}',f'=SUMIFS({src},{DT},">="&DATE($B$2,{k},1),{DT},"<"&DATE($B$2,{k+1},1))',money)
def chart(C,title,hr,last,cols,pos):
    c=C(); c.title=title; c.add_data(Reference(D,min_col=2,max_col=cols,min_row=hr,max_row=last),titles_from_data=True)
    c.set_categories(Reference(D,min_col=1,min_row=hr+1,max_row=last)); c.width=18; c.height=7
    c.roundedCorners=False; c.title.overlay=False; c.legend.overlay=False; c.legend.position='b'
    c.x_axis.delete=False; c.y_axis.delete=False; c.y_axis.number_format='#,##0,,"M"'; c.x_axis.number_format='mmm'; D.add_chart(c,pos)
chart(BarChart,'Revenue and gross profit by dealer',7,e1,3,'H4')
chart(BarChart,'Revenue and gross profit by model',e1+2,e2,3,'H19')
chart(LineChart,'Monthly trend',ms,ms+11,3,'H34')
for c,wd in zip('ABCDEF',[22,18,18,13,20,18]): D.column_dimensions[c].width=wd
D.page_setup.orientation='landscape'; D.sheet_properties.pageSetUpPr.fitToPage=True
wb.save(ROOT/'excel'/'Automotive_Sales_Dashboard.xlsx')
