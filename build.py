import pandas as pd,openpyxl,subprocess,glob,shutil,json
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.chart import BarChart,LineChart,Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
raw=pd.read_csv('input/retail-sales-raw__1_.csv')
d=raw.copy()
for c in ['region','category']: d[c]=d[c].str.strip().str.title()
log=[('Raw rows',len(d))]
d=d.drop_duplicates(); log.append(('Exact duplicates removed',len(raw)-len(d)))
bad=d.date=='invalid-date'; log.append(('Invalid-date rows excluded',int(bad.sum()))); d=d[~bad]
m=d.unit_price.isna(); log.append(('Missing-price rows excluded',int(m.sum()))); d=d[~m]
assert not d.order_id.duplicated().any()
log.append(('Rows used (returns included, valued at 0)',len(d)))
d=d.sort_values(['date','order_id']); d.insert(2,'month',d.date.str[:7])
N=len(d)+1
months=sorted(d.month.unique()); regions=sorted(d.region.unique()); cats=sorted(d.category.unique())
empty=str(pd.Period(months[-1],'M')+1)
def kpi(r,mo):
    x=d[d.returned==0]
    if r!='All': x=x[x.region==r]
    if mo!='All': x=x[x.month==mo]
    s=(x.quantity*x.unit_price).sum(); g=s-(x.quantity*x.unit_cost).sum()
    return round(float(s),2),round(float(g),2),(float(g/s) if s else 0),len(x)
NAVY='14213D';BLUE='2563EB';W='FFFFFF'
F=lambda **k:Font(name='Arial',**k)
fill=lambda c:PatternFill('solid',fgColor=c)
def head(ws,row,vals):
    for i,v in enumerate(vals,1):
        c=ws.cell(row,i,v);c.font=F(bold=True,color=W);c.fill=fill(NAVY)
def make(region,month,path):
    wb=openpyxl.Workbook(); s=wb.active; s.title='Dashboard'
    data=wb.create_sheet('Data'); calc=wb.create_sheet('Calc'); rec=wb.create_sheet('Reconciliation'); notes=wb.create_sheet('Notes')
    head(data,1,list(d.columns)+['net_sales','net_cost'])
    for i,row in enumerate(d.itertuples(index=False),2):
        for j,v in enumerate(row,1): data.cell(i,j,v)
        data.cell(i,10,f'=IF(I{i}=1,0,F{i}*G{i})'); data.cell(i,11,f'=IF(I{i}=1,0,F{i}*H{i})')
    for col in 'ABCDEFGHIJK': data.column_dimensions[col].width=14
    data.freeze_panes='A2'
    rg=lambda c:f'Data!${c}$2:${c}${N}'
    R='IF(Dashboard!$C$4="All","*",Dashboard!$C$4)'; M='IF(Dashboard!$G$4="All","*",Dashboard!$G$4)'
    sf=lambda col,r,mo,extra='':f'SUMIFS({rg(col)},{rg("D")},{r},{rg("C")},{mo}{extra})'
    head(calc,1,['Month','Net sales'])
    for i,mo in enumerate(months,2): calc.cell(i,1,mo); calc.cell(i,2,'='+sf('J',R,f'A{i}'))
    head(calc,9,['Category','Gross margin'])
    for i,c in enumerate(cats,10):
        e=f',{rg("E")},A{i}'; calc.cell(i,1,c); calc.cell(i,2,f'={sf("J",R,M,e)}-{sf("K",R,M,e)}')
    head(calc,16,['Region','Net sales'])
    for i,r in enumerate(regions,17): calc.cell(i,1,r); calc.cell(i,2,'='+sf('J',f'A{i}',M))
    for i,v in enumerate(['All']+regions,1): calc.cell(i,4,v)
    for i,v in enumerate(['All']+months+[empty],1): calc.cell(i,5,v)
    calc.column_dimensions['A'].width=16; calc.column_dimensions['B'].width=16
    for row in calc.iter_rows(min_col=2,max_col=2):
        for c in row: c.number_format='#,##0'
    for i in range(1,13): s.column_dimensions[openpyxl.utils.get_column_letter(i)].width=12
    s.sheet_view.showGridLines=False
    def merged(rng,v,font,bg=None,fmt=None):
        s.merge_cells(rng); c=s[rng.split(':')[0]]; c.value=v; c.font=font
        c.alignment=Alignment(horizontal='center',vertical='center')
        if bg: c.fill=fill(bg)
        if fmt: c.number_format=fmt
    merged('A1:L1','Retail Sales: Management KPI Dashboard',F(size=18,bold=True,color=W),NAVY); s.row_dimensions[1].height=34
    merged('A2:L2',f'SYNTHETIC practice data | Currency units (CU), no currency given in source | Order dates {d.date.min()} to {d.date.max()}',F(size=9,italic=True))
    for a,t in (('A4:B4','Region ▼'),('E4:F4','Month ▼')): merged(a,t,F(bold=True))
    for a,v in (('C4:D4',region),('G4:H4',month)): merged(a,v,F(bold=True,size=12),'FFF2CC')
    merged('I4:L4','Reset: set both filters to All',F(size=9,italic=True))
    dv1=DataValidation(type='list',formula1=f'Calc!$D$1:$D${len(regions)+1}',showErrorMessage=True)
    dv2=DataValidation(type='list',formula1=f'Calc!$E$1:$E${len(months)+2}',showErrorMessage=True)
    s.add_data_validation(dv1); s.add_data_validation(dv2); dv1.add('C4'); dv2.add('G4')
    cnt=f'COUNTIFS({rg("D")},{R},{rg("C")},{M},{rg("I")},0)'
    cards=[('A','C','NET SALES (CU)',f'={sf("J",R,M)}','#,##0'),('D','F','GROSS MARGIN (CU)',f'=A7-{sf("K",R,M)}','#,##0'),
           ('G','I','GROSS MARGIN %','=IF(A7=0,0,D7/A7)','0.0%'),('J','L','ORDERS (NOT RETURNED)','='+cnt,'#,##0')]
    for a,b,t,f,fmt in cards:
        merged(f'{a}6:{b}6',t,F(size=9,bold=True,color=W),BLUE); merged(f'{a}7:{b}8',f,F(size=22,bold=True,color=NAVY),'EAF1FE',fmt)
    merged('A9:L9',f'=IF(J7=0,"No data for this selection. Change a filter or reset to All.","Showing: region "&C4&", month "&G4)',F(bold=True))
    s.conditional_formatting.add('A9',FormulaRule(formula=['$J$7=0'],fill=PatternFill('solid',bgColor='FECACA')))
    def chart(kind,title,r1,r2,anchor,w):
        c=kind(); c.title=title; c.add_data(Reference(calc,min_col=2,min_row=r1,max_row=r2),titles_from_data=True)
        c.set_categories(Reference(calc,min_col=1,min_row=r1+1,max_row=r2)); c.legend=None; c.width=w; c.height=6.5
        c.roundedCorners=False; c.title.overlay=False; c.x_axis.delete=False; c.y_axis.delete=False; c.y_axis.number_format='#,##0'
        if kind is LineChart: c.series[0].graphicalProperties.line.solidFill=BLUE; c.series[0].graphicalProperties.line.width=30000; c.series[0].smooth=False
        else: c.series[0].graphicalProperties.solidFill=BLUE
        s.add_chart(c,anchor)
    chart(LineChart,'Monthly net sales, CU (region filter)',1,len(months)+1,'A11',26)
    chart(BarChart,'Gross margin by category, CU',9,9+len(cats),'A25',13)
    chart(BarChart,'Net sales by region, CU (month filter)',16,16+len(regions),'G25',13)
    s.print_area='A1:L38'; s.page_setup.orientation='landscape'; s.sheet_properties.pageSetUpPr.fitToPage=True
    s.page_margins.left=s.page_margins.right=s.page_margins.top=s.page_margins.bottom=0.2
    head(rec,1,['filter','expected_net_sales','actual_net_sales','difference','status'])
    cases=[('All','All','All')]+[(r,r,'All') for r in regions]+[(x,'All',x) for x in months]+[('North + '+months[2],'North',months[2]),(empty+' (no data)','All',empty)]
    for i,(n,r,mo) in enumerate(cases,2):
        rr='"*"' if r=='All' else f'"{r}"'; mm='"*"' if mo=='All' else f'"{mo}"'
        rec.append([n,kpi(r,mo)[0],'='+sf('J',rr,mm),f'=ROUND(C{i}-B{i},2)',f'=IF(ABS(D{i})<0.01,"PASS","FAIL")'])
        for col in 'BCD': rec[f'{col}{i}'].number_format='#,##0.00'
    rec.append([]); rec.append(['Expected values: separate pandas calculation from the raw CSV (stored as fixed numbers). Actual: live workbook formulas.'])
    for col in 'ABCDE': rec.column_dimensions[col].width=22
    head(notes,1,['Cleaning step','Rows'])
    for x in log: notes.append(list(x))
    for t in ['Net sales = quantity x unit_price, returned orders = 0','Gross margin = net sales - quantity x unit_cost of non-returned orders','Region and category text trimmed and title-cased']: notes.append([t])
    notes.column_dimensions['A'].width=75
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.font.name!='Arial': c.font=F()
    wb.save(path)
    subprocess.run(['python','/mnt/skills/public/xlsx/scripts/recalc.py',path,'90'],capture_output=True,check=True)
    v=openpyxl.load_workbook(path,data_only=True)
    errs=[c.coordinate for ws in v for row in ws.iter_rows() for c in row if str(c.value).startswith('#')]
    assert not errs,errs
    return v
final='output/Task03_KPI_Dashboard.xlsx'
v=make('All','All',final)
print([tuple(c.value for c in r) for r in v['Reconciliation'].iter_rows(max_row=13)])
states=[('All','All'),('North','All'),('North',months[2]),('All',empty),('All','All')]
results=[]
for i,(r,mo) in enumerate(states,1):
    p=f'evidence/state{i}.xlsx'; v=make(r,mo,p); s=v['Dashboard']
    obs=(s['A7'].value,s['D7'].value,s['G7'].value,s['J7'].value); exp=kpi(r,mo)
    ok=all(abs(a-b)<0.01 for a,b in zip(obs,exp))
    results.append(dict(i=i,region=r,month=mo,exp=exp,obs=obs,ok=ok,msg=s['A9'].value))
    # render dashboard only
    w=openpyxl.load_workbook(p)
    for n in w.sheetnames[1:]: w[n].sheet_state='hidden'
    w.save(f'/tmp/s{i}.xlsx')
    # openpyxl drops nothing needed: charts are rebuilt below
    subprocess.run(['soffice','--headless','--convert-to','pdf','--outdir','/tmp/r',p],capture_output=True,check=True)
    subprocess.run(['pdftoppm','-png','-r','130','-f','1','-l','1','-singlefile',f'/tmp/r/state{i}.pdf',f'evidence/screen{i}'],check=True)
    pathlib=__import__('os').remove(p)
json.dump(results,open('/tmp/res.json','w'))
for x in results: print(x)
print(log)
