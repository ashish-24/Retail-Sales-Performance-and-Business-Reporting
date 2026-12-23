import random, sqlite3, pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
random.seed(7)
P={'Laptop':('Electronics',45000),'Headphones':('Electronics',2500),'Office Chair':('Furniture',7000),'Desk':('Furniture',9500),'Notebook Pack':('Stationery',250),'Pen Set':('Stationery',180),'Mixer Grinder':('Appliances',3500),'Kettle':('Appliances',1200)}
rows=[]
for i in range(1,3001):
    p=random.choices(list(P),[6,18,9,6,22,18,11,10])[0]; m=random.choices(range(1,13),[7,6,8,7,7,6,7,8,8,12,13,11])[0]
    rows.append([f'ORD{i:05d}',f'{2024 if i<=1350 else 2025}-{m:02d}-{random.randint(1,28):02d}',random.choice(['North','South','East','West']),p,P[p][0],random.randint(1,5),P[p][1],random.choice([0,0,0,5,10,20]),int(P[p][1]*(.82 if P[p][0]=='Electronics' else .65)),random.choice(['Store','Online','Online']),f'C{random.randint(1,600):04d}'])
cols=['order_id','order_date','region','product','category','quantity','unit_price','discount_pct','unit_cost','channel','customer_id']
raw=pd.DataFrame(rows,columns=cols).astype(object)
for i in random.sample(range(3000),25): raw.at[i,'region']=random.choice([' north','SOUTH','east ','west'])
for i in random.sample(range(3000),15): raw.at[i,'quantity']=None
raw=pd.concat([raw,raw.sample(20,random_state=1)],ignore_index=True)
raw.to_csv('raw_sales.csv',index=False)
df=raw.copy(); fixed=int((df.region!=df.region.str.strip().str.title()).sum()); df.region=df.region.str.strip().str.title()
dups=int(df.duplicated().sum()); df=df.drop_duplicates()
miss=int(df.quantity.isna().sum()); df=df.dropna().sort_values('order_date').reset_index(drop=True)
df.quantity=df.quantity.astype(int); df.unit_price=df.unit_price.astype(int); df['sales']=(df.quantity*df.unit_price*(1-df.discount_pct.astype(int)/100)).round(2); df['profit']=(df.sales-df.quantity*df.unit_cost.astype(int)).round(2); df['year']=df.order_date.str[:4].astype(int)
df.to_csv('clean_sales.csv',index=False)
sql='''-- Table: sales (import clean_sales.csv). SQLite syntax.
-- 1. Overall KPIs
SELECT COUNT(DISTINCT order_id) orders, SUM(quantity) units, SUM(sales) revenue, ROUND(AVG(sales),2) avg_order_value FROM sales;
-- 2. Monthly trend
SELECT substr(order_date,1,7) month, COUNT(*) orders, SUM(sales) revenue FROM sales GROUP BY month ORDER BY month;
-- 3. Product performance
SELECT product, category, COUNT(*) orders, SUM(quantity) units, SUM(sales) revenue FROM sales GROUP BY product, category ORDER BY revenue DESC;
-- 4. Region performance
SELECT region, COUNT(*) orders, SUM(sales) revenue FROM sales GROUP BY region ORDER BY revenue DESC;
-- 5. Filter: Q4 products with revenue above 100000
SELECT product, SUM(sales) revenue FROM sales WHERE order_date BETWEEN '2025-10-01' AND '2025-12-31' GROUP BY product HAVING SUM(sales)>100000 ORDER BY revenue DESC;
'''
sql+='''-- 6. Year-on-year growth (CTE + window)
WITH y AS (SELECT year, SUM(sales) revenue, SUM(profit) profit FROM sales GROUP BY year)
SELECT year, revenue, profit, ROUND(100.0*(revenue/LAG(revenue) OVER (ORDER BY year)-1),1) yoy_pct FROM y;
-- 7. Month-on-month growth
WITH m AS (SELECT substr(order_date,1,7) month, SUM(sales) revenue FROM sales GROUP BY month)
SELECT month, revenue, ROUND(100.0*(revenue/LAG(revenue) OVER (ORDER BY month)-1),1) mom_pct FROM m;
-- 8. Top 3 products in each region
WITH p AS (SELECT region, product, SUM(sales) revenue, RANK() OVER (PARTITION BY region ORDER BY SUM(sales) DESC) rnk FROM sales GROUP BY region, product)
SELECT * FROM p WHERE rnk<=3;
-- 9. Discount impact on margin
SELECT discount_pct, COUNT(*) orders, ROUND(100.0*SUM(profit)/SUM(sales),1) margin_pct FROM sales GROUP BY discount_pct;
-- 10. Repeat customer rate
WITH c AS (SELECT customer_id, COUNT(*) n FROM sales GROUP BY customer_id)
SELECT ROUND(100.0*SUM(n>1)/COUNT(*),1) repeat_pct FROM c;
'''
open('queries.sql','w').write(sql)
db=sqlite3.connect(':memory:'); df.to_sql('sales',db,index=False)
for q in sql.split(';')[:-1]: print(pd.read_sql(q,db).head(12).to_string(index=False))

wb=Workbook(); ws=wb.active; ws.title='Report'; d=wb.create_sheet('Clean_Data'); r=wb.create_sheet('Raw_Data'); n=wb.create_sheet('Data_Checks')
d.append(cols+['sales','profit','month','year'])
for k,row in enumerate(df.values.tolist(),2): d.append(row[:11]+[f'=ROUND(F{k}*G{k}*(1-H{k}/100),2)',f'=ROUND(L{k}-F{k}*I{k},2)',int(row[1][5:7]),int(row[1][:4])])
r.append(cols)
for row in raw.where(raw.notna(),None).values.tolist(): r.append(row)
for row in [['Check','Rows affected','Action'],['Inconsistent region entries',fixed,'Trimmed spaces, standardised case'],['Duplicate records',dups,'Removed'],['Missing quantity',miss,'Removed (not guessed)'],['Raw rows',len(raw),''],['Clean rows',len(df),'']]: n.append(row)
L=len(df)+1; rng=lambda c:f'Clean_Data!${c}$2:${c}${L}'
L=len(df)+1; rng=lambda c:f'Clean_Data!${c}$2:${c}${L}'
ws['A1']='Retail Sales Dashboard (synthetic sample data, ₹)'
for j,h in enumerate(['KPI','2024','2025','Change'],1): ws.cell(2,j,h).font=Font(name='Arial',bold=True)
for i,(k,f) in enumerate([('Revenue','=SUMIFS('+rng('L')+','+rng('O')+',{y})'),('Profit','=SUMIFS('+rng('M')+','+rng('O')+',{y})'),('Orders','=COUNTIFS('+rng('O')+',{y})')],3):
    ws.cell(i,1,k); ws.cell(i,2,f.format(y=2024)); ws.cell(i,3,f.format(y=2025)); ws.cell(i,4,f'=C{i}/B{i}-1').number_format='0.0%'
    for c in (2,3): ws.cell(i,c).number_format='#,##0'
ws['A6']='Profit margin'; ws['B6']='=B4/B3'; ws['C6']='=C4/C3'; ws['B6'].number_format=ws['C6'].number_format='0.0%'
def table(start,title,keys,col):
    for j,h in enumerate([title,'Revenue 2025','Profit 2025','Margin'],1): c=ws.cell(start,j,h); c.font=Font(name='Arial',bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F4E78')
    for i,(label,key) in enumerate(keys,start+1):
        crit=key if isinstance(key,int) else f'A{i}'; ws.cell(i,1,label)
        for j,v in ((2,'L'),(3,'M')): ws.cell(i,j,f'=SUMIFS({rng(v)},{rng(col)},{crit},{rng("O")},2025)').number_format='₹#,##0'
        ws.cell(i,4,f'=IFERROR(C{i}/B{i},0)').number_format='0.0%'
    return start+len(keys)
full=df; df=full[full.year==2025]
months='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
prod=df.groupby('product').sales.sum().sort_values(ascending=False); reg=df.groupby('region').sales.sum().sort_values(ascending=False)
mon=df.groupby(df.order_date.str[5:7]).sales.sum()
a=table(8,'Month',[(m,i) for i,m in enumerate(months,1)],'N')
b=table(a+2,'Product',[(p,p) for p in prod.index],'D')
c=table(b+2,'Region',[(x,x) for x in reg.index],'C')
for cls,s,e,title,pos in [(LineChart,8,a,'Monthly revenue','F3'),(BarChart,a+2,b,'Revenue by product','F19'),(BarChart,b+2,c,'Revenue by region','F35')]:
    ch=cls(); ch.title=title; ch.title.overlay=False; ch.roundedCorners=False; ch.legend=None; ch.width=18
    ch.add_data(Reference(ws,min_col=2,min_row=s,max_row=e),titles_from_data=True); ch.set_categories(Reference(ws,min_col=1,min_row=s+1,max_row=e))
    ch.x_axis.delete=False; ch.y_axis.delete=False; ws.add_chart(ch,pos)
for s in wb:
    for row in s.iter_rows():
        for x in row:
            if not x.font.b: x.font=Font(name='Arial')
    for k in 'ABCDEFGHI': s.column_dimensions[k].width=18
    if s!=ws:
        s.freeze_panes='A2'
        for x in s[1]: x.font=Font(name='Arial',bold=True)
ws['A1'].font=Font(name='Arial',bold=True,size=14); ws['B3'].number_format=ws['B5'].number_format='₹#,##0'
n.column_dimensions['A'].width=30; n.column_dimensions['C'].width=36
from openpyxl.pivot.table import TableDefinition,Location,PivotField,FieldItem,RowColField,DataField
from openpyxl.pivot.cache import CacheDefinition,CacheSource,WorksheetSource,CacheField,SharedItems
from openpyxl.pivot.fields import Text
heads=[x.value for x in d[1]]
for num,field in enumerate(['product','region','channel']):
    vals=sorted(full[field].unique()); ix=heads.index(field)
    cache=CacheDefinition(cacheSource=CacheSource(type='worksheet',worksheetSource=WorksheetSource(ref=f'A1:O{len(full)+1}',sheet='Clean_Data')),refreshOnLoad=True,
        cacheFields=[CacheField(name=h,sharedItems=SharedItems(_fields=[Text(v=v) for v in vals]) if h==field else SharedItems()) for h in heads])
    fields=[PivotField(axis='axisRow',showAll=False,items=[FieldItem(x=i) for i in range(len(vals))]+[FieldItem(t='default')]) if h==field else PivotField(dataField=h=='sales',showAll=False) for h in heads]
    pv=wb.create_sheet(f'Pivot_{field.title()}')
    pt=TableDefinition(name=f'pt_{field}',cacheId=num+1,dataCaption='Values',location=Location(ref=f'A3:B{len(vals)+4}',firstHeaderRow=1,firstDataRow=1,firstDataCol=1),
        pivotFields=fields,rowFields=[RowColField(x=ix)],dataFields=[DataField(name='Sum of sales',fld=heads.index('sales'),baseField=0,baseItem=0)])
    pt.cache=cache; pv.add_pivot(pt); pv.column_dimensions['A'].width=24; pv.column_dimensions['B'].width=18
wb.save('Retail_Sales_Report.xlsx')

L_=lambda v:f'₹{v/1e5:.1f} lakh'
tot=df.sales.sum(); q4=mon.loc[['10','11','12']].sum()/tot; best=months[int(mon.idxmax())-1]; low=months[int(mon.idxmin())-1]
units=df.groupby('product').quantity.sum()
prs=Presentation()
def slide(title,bullets=None,chart=None):
    s=prs.slides.add_slide(prs.slide_layouts[1 if bullets else 5]); s.shapes.title.text=title; s.shapes.title.text_frame.paragraphs[0].font.size=Pt(28)
    if bullets:
        tf=s.placeholders[1].text_frame; tf.text='\n'.join(bullets)
        for p in tf.paragraphs: p.font.size=Pt(20)
    if chart is not None:
        cd=CategoryChartData(); cd.categories=chart[1]; cd.add_series('Revenue (₹ lakh)',[round(v/1e5,1) for v in chart[2]])
        g=s.shapes.add_chart(chart[0],Inches(.6),Inches(1.7),Inches(8.8),Inches(5.3),cd).chart; g.has_legend=False; g.has_title=True; g.chart_title.text_frame.text='Revenue (₹ lakh)'; g.font.size=Pt(12)
prev=full[full.year==2024]; yoy=tot/prev.sales.sum()-1; margin=df.profit.sum()/tot
dm=df.groupby('discount_pct')[['profit','sales']].sum(); dm=dm.profit/dm.sales
pm=df.groupby('product')[['profit','sales']].sum(); pm=pm.profit/pm.sales
slide('Executive summary, 2025',[f'Revenue {L_(tot)} ({yoy:+.1%} vs 2024)',f'Profit {L_(df.profit.sum())}, margin {margin:.1%}',f'{len(df):,} orders',f'{prod.index[0]} is the largest revenue driver','Based on synthetic sample data'])
slide(f'{best} was the strongest month, {low} the weakest',chart=(4,months,mon.values))
slide(f'{prod.index[0]} leads revenue',chart=(57,list(prod.index[::-1]),prod.values[::-1]))
slide(f'{reg.index[0]} is the top region',chart=(51,list(reg.index),reg.values))
slide('Recommendations',[f'Cap discounts: margin is {dm.loc[0]:.0%} at 0% off, {dm.loc[20]:.0%} at 20% off',f'{prod.index[0]}: {prod.iloc[0]/tot:.0%} of revenue at {pm[prod.index[0]]:.0%} margin, so grow other lines',f'Promote {pm.idxmax()}, the highest-margin product ({pm.max():.0%})',f'Q4 is {q4:.0%} of revenue: plan stock early',f'{reg.index[-1]} trails: review its product mix','Validate region and quantity at data entry'])
prs.save('Retail_Sales_Summary.pptx')
open('README.md','w').write('''# Retail Sales Performance and Business Reporting
Synthetic sample data (2024-2025, INR). Sheets include a dashboard and three PivotTables, generated by build.py.
- raw_sales.csv -> clean_sales.csv (checks logged in the Data_Checks sheet)
- queries.sql: filtering, grouping, aggregates
- Retail_Sales_Report.xlsx: formula summaries and charts
- Retail_Sales_Summary.pptx: stakeholder summary
Run: pip install pandas openpyxl python-pptx; python build.py
''')
print(yoy,margin,prod.index[0],prod.iloc[0]/tot,reg.index[0],best,q4,dm.to_dict(),dups,miss,fixed,len(full))
