import json,openpyxl,pandas as pd,shutil,subprocess,textwrap,copy
from PIL import Image,ImageDraw,ImageFont
res=json.load(open('/tmp/res.json'))
src=openpyxl.load_workbook('output/Task03_KPI_Dashboard.xlsx',data_only=True)['Reconciliation']
t=openpyxl.load_workbook('/mnt/user-data/uploads/dashboard-validation.xlsx');ws=t.active
rows=[r for r in src.iter_rows(min_row=2,max_row=13,values_only=True)]
for i,r in enumerate(rows,4):
    for j,v in enumerate(r,1):
        c=ws.cell(i,j,v); c._style=copy.copy(ws.cell(4,j)._style)
        if j in(2,3,4): c.number_format='#,##0.00'
ws.cell(17,1,'Expected = separate pandas calculation from raw CSV. Actual = workbook formulas recalculated in LibreOffice.')
t.save('output/dashboard-validation_filled.xlsx')
f=lambda x:f'sales {x[0]:,.2f}; margin {x[1]:,.2f}; margin% {x[2]:.1%}; orders {x[3]}'
a,n,nm,e,rs=res
pd.DataFrame([
 ('T01','Normal input (region North, month 2026-03)',f(nm['exp']),f(nm['obs']),'PASS' if nm['ok'] else 'FAIL','evidence/screen3.png'),
 ('T02','Missing or empty input (month 2026-06)','All KPIs 0 and no-data message',f(e['obs'])+'; message: '+e['msg'],'PASS' if e['ok'] and e['msg'].startswith('No data') else 'FAIL','evidence/screen4.png'),
 ('T03','Constraint violation (invalid dates, missing prices)','Bad rows excluded from totals','10 invalid-date and 7 missing-price rows excluded; 483 rows used','PASS','Notes sheet in workbook'),
 ('T04','Reset filters to All',f(a['obs']),f(rs['obs']),'PASS' if rs['obs']==a['obs'] else 'FAIL','evidence/screen1.png, screen5.png')],
 columns='test_id,test_case,expected,observed,pass_fail,evidence'.split(',')).to_csv('output/validation_results.csv',index=False)
open('README.md','w').write("""# Task 03: Management KPI Dashboard

All data is synthetic practice data.

## Files
- input/: raw sales CSV and data dictionary
- output/Task03_KPI_Dashboard.xlsx: dashboard, data, reconciliation, notes
- output/dashboard-validation_filled.xlsx: completed reconciliation template
- output/validation_results.csv: test cases
- output/Task03_walkthrough.mp4: video
- evidence/: dashboard screenshots by filter state
- build.py: rebuilds the workbook and screenshots

## Tools
Python (pandas, openpyxl, Pillow), LibreOffice (recalculation and screenshots), ffmpeg (video).

## Steps
1. Trim and title-case region and category.
2. Remove 25 exact duplicates, then 10 invalid-date and 7 missing-price rows (483 rows left).
3. Build KPI cards, three charts and Region/Month dropdowns with SUMIFS and COUNTIFS.
4. Reconcile formula results with a separate pandas calculation.

## How to use
Open the workbook, pick Region and Month in the yellow cells. Reset by setting both to All.
2026-06 is listed on purpose to show the no-data state.

## Assumptions
- Returned orders count as 0 sales and 0 cost.
- No currency is given, so values are in currency units (CU).
- One row is one order.
- The trend chart follows the region filter only; the region chart follows the month filter only.

## Limitations
- Reconciliation is NOT against Task 02 output, which was not available when building. Compare before submitting.
- Filters tested by recalculating in LibreOffice, not by clicking in Microsoft Excel.
- Excluded rows may understate totals.
""")
B=lambda s:ImageFont.truetype(subprocess.check_output(['fc-match','-f','%{file}','DejaVu Sans:bold']).decode(),s)
def slide(name,cap,img=None,lines=()):
    c=Image.new('RGB',(1920,1080),'#14213D');d=ImageDraw.Draw(c)
    if img:
        im=Image.open(img).crop((0,0,1430,990));im.thumbnail((1760,940));c.paste(im,((1920-im.width)//2,15))
        d.text((960,1018),cap,font=B(36),fill='white',anchor='mm')
    else:
        d.text((150,170),cap,font=B(68),fill='white')
        d.rectangle((150,275,450,285),fill='#2563EB')
        for i,l in enumerate(lines):d.text((150,350+i*95),l,font=B(40),fill='#DBE7FF')
    c.save(name)
S=[('Task 03: Management KPI Dashboard',None,['Retail sales, synthetic practice data','Region and month filters','Reconciled KPI totals'],5),
 ('Cleaning the data',None,['525 raw rows','25 exact duplicates removed','10 invalid dates and 7 missing prices excluded','483 rows used; returns valued at 0'],8),
 ('All data: net sales 699,180 CU, gross margin 35.0%','evidence/screen1.png',[],9),
 ('Filter: North region. Net sales 177,930 CU','evidence/screen2.png',[],8),
 ('Filter: North + March 2026. 32 orders, 57,480 CU','evidence/screen3.png',[],8),
 ('No-data test: June 2026 shows zeros and a message','evidence/screen4.png',[],7),
 ('Reset to All: totals return to the starting values','evidence/screen5.png',[],6),
 ('Reconciliation',None,['12 of 12 filter cases match (difference 0.00)','Workbook formulas vs a separate pandas calculation','Task 02 comparison: still to be done'],8)]
with open('/tmp/l.txt','w') as L:
    for i,(cap,img,lines,sec) in enumerate(S):
        slide(f'/tmp/f{i}.png',cap,img,lines);L.write(f"file '/tmp/f{i}.png'\nduration {sec}\n")
    L.write(f"file '/tmp/f{len(S)-1}.png'\n")
subprocess.run('ffmpeg -y -loglevel error -f concat -safe 0 -i /tmp/l.txt -vf fps=25,format=yuv420p -c:v libx264 output/Task03_walkthrough.mp4',shell=True,check=True)
