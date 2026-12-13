import json,sys
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import os
ROOT=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','mazad2026')
RAW=json.load(open(os.path.join(ROOT,'results.json')))
MAXD=RAW.get('_meta',{}).get('days',2)
OFFICIAL=RAW.get('_meta',{}).get('official_totals',{})
DATES={1:'2026/11/29',2:'2026/11/30',3:'2026/12/01',4:'2026/12/02',5:'2026/12/06',6:'2026/12/13'}
rows=[dict(lot=c['n'],day=c['d'],sexcol=c['sx'],name=c['nm'],sire_ar=c['s'],dam_ar=c['m'],sire_en=c['se'],dam_en=c['me'],dob=c['dob'],country=c['c'],origin=c['o'],origin_basis=c['ob'],owner=c['sel'],summary=c['sm']) for c in json.load(open(os.path.join(ROOT,'catalog.json'))) if c['d']<=MAXD]
AR_CAT=os.path.join(ROOT,'catalog_ar.json'); AR_RES=os.path.join(ROOT,'results_ar.json')
HASAR=os.path.exists(AR_CAT)
RAWA=json.load(open(AR_RES)) if HASAR else {}
if HASAR:
    for c in json.load(open(AR_CAT)):
        rows.append(dict(lot=c['n'],day=6,sexcol=c['sx'],name=c['nm'],sire_ar=c['s'],dam_ar=c['m'],sire_en='',dam_en='',dob=c['dob'],country=c['c'],origin=c['o'],origin_basis=c['ob'],owner=c['sel'],summary=c['sm'],ar=True))
    if RAWA.get('_meta',{}).get('official_total'): OFFICIAL=dict(OFFICIAL); OFFICIAL['6']=RAWA['_meta']['official_total']
res={k:dict(status=v['st'],price=v['p'],buyer=v['b'],seller=v['sel'],src=v['src']) for k,v in RAW.items() if k!='_meta'}
res.update({'a'+k:dict(status=v['st'],price=v['p'],buyer=v['b'],seller=v['sel'],src=v['src']+(f' · سعر آخر مزايدة {v["hb"]:,} ريال' if v.get('hb') else '')) for k,v in RAWA.items() if k!='_meta'})
wb=Workbook()
F='Arial'; H=PatternFill('solid',fgColor='1F3B2D'); HF=Font(name=F,bold=True,color='FFFFFF',size=11)
thin=Side(style='thin',color='D0D0D0'); B=Border(left=thin,right=thin,top=thin,bottom=thin)
ws=wb.active; ws.title='النتائج'; ws.sheet_view.rightToLeft=True
cols=['رقم الجواد','اليوم','التاريخ','الوصف','الاسم','الأب','الأم','الأب (EN)','الأم (EN)','تاريخ الولادة','بلد الولادة','المنشأ','أساس تصنيف المنشأ','الحالة','قيمة الصفقة (ريال)','البائع / المالك','المشتري','ملخص الجواد','مصدر النتيجة']
W=[9,6,11,13,14,22,24,18,20,15,11,16,24,14,15,24,22,90,22]
ws.append(cols)
for i,c in enumerate(cols,1):
    x=ws.cell(1,i); x.font=HF; x.fill=H; x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); ws.column_dimensions[get_column_letter(i)].width=W[i-1]
ws.row_dimensions[1].height=32
for r in rows:
    R=res.get(('a' if r.get('ar') else '')+str(r['lot']),{})
    st=R.get('status','بانتظار التحقق')
    ws.append([r['lot'],r['day'],DATES[r['day']],r['sexcol'],r['name'],r['sire_ar'],r['dam_ar'],r['sire_en'],r['dam_en'],r['dob'],r['country'],r['origin'],r['origin_basis'],st,R.get('price'),R.get('seller') or r['owner'],R.get('buyer',''),r['summary'],R.get('src','')])
n=len(rows)+1
for row in ws.iter_rows(min_row=2,max_row=n):
    for c in row:
        c.font=Font(name=F,size=10); c.border=B; c.alignment=Alignment(vertical='top',wrap_text=c.column in (6,7,13,16,17,18),horizontal='right' if c.column>2 else 'center')
    row[14].number_format='#,##0;-#,##0;"-"'
    row[13].font=Font(name=F,size=10,bold=True,color={'تم البيع':'1B7F3A','لم يتم البيع':'B3261E','مسحوب':'6B7280'}.get(row[13].value,'8A6D00'))
ws.freeze_panes='B2'; ws.auto_filter.ref=f'A1:{get_column_letter(len(cols))}{n}'
dv=DataValidation(type='list',formula1='"تم البيع,لم يتم البيع,مسحوب,بانتظار التحقق"',allow_blank=True); ws.add_data_validation(dv); dv.add(f'N2:N{n}')
# Summary sheet
s=wb.create_sheet('الملخص اليومي'); s.sheet_view.rightToLeft=True
NAMES=['اليوم الأول','اليوم الثاني','اليوم الثالث','اليوم الرابع','اليوم الخامس','الخيل العربية']
DL=list(range(1,MAXD+1))+([6] if HASAR else [])
ND=len(DL)
hdr=['المؤشر']+[NAMES[d-1]+' '+DATES[d][5:] for d in DL]+['الإجمالي']
s.append(hdr)
for i,c in enumerate(hdr,1):
    x=s.cell(1,i); x.font=HF; x.fill=H; x.alignment=Alignment(horizontal='center'); s.column_dimensions[get_column_letter(i)].width=30 if i==1 else 18
rng=lambda col:f"'النتائج'!${col}$2:${col}${n}"
D,N,P=rng('B'),rng('N'),rng('O')
T=get_column_letter(ND+2)
def L(d): return get_column_letter(DL.index(d)+2)
LAST=get_column_letter(ND+1)
items=[('عدد الجياد المعروضة',lambda d:f'=COUNTIF({D},{d})',f'=SUM(B2:{LAST}2)','0'),
('عدد الجياد المباعة (مؤكد)',lambda d:f'=COUNTIFS({D},{d},{N},"تم البيع")',f'=SUM(B3:{LAST}3)','0'),
('لم يتم البيع',lambda d:f'=COUNTIFS({D},{d},{N},"لم يتم البيع")',f'=SUM(B4:{LAST}4)','0'),
('بانتظار التحقق',lambda d:f'=COUNTIFS({D},{d},{N},"بانتظار التحقق")',f'=SUM(B5:{LAST}5)','0'),
('نسبة المباع المؤكد من المعروض',lambda d:f'=IFERROR({L(d)}3/{L(d)}2,0)',f'=IFERROR({T}3/{T}2,0)','0.0%'),
('إجمالي المبيعات المؤكدة (ريال)',lambda d:f'=SUMIFS({P},{D},{d},{N},"تم البيع")',f'=SUM(B7:{LAST}7)','#,##0'),
('متوسط سعر الجواد المباع (ريال)',lambda d:f'=IFERROR({L(d)}7/{L(d)}3,0)',f'=IFERROR({T}7/{T}3,0)','#,##0'),
('أعلى سعر (ريال)',lambda d:f'=_xlfn.MAXIFS({P},{D},{d},{N},"تم البيع")',f'=MAX(B9:{LAST}9)','#,##0'),
]
for i,(lab,f,tot,fmt) in enumerate(items,2):
    s.cell(i,1,lab).font=Font(name=F,bold=True)
    for j,d in enumerate(DL): c=s.cell(i,j+2,f(d)); c.number_format=fmt; c.font=Font(name=F)
    c=s.cell(i,ND+2,tot); c.number_format=fmt; c.font=Font(name=F,bold=True)
s.cell(10,1,'الإجمالي المعلن رسمياً (ريال)').font=Font(name=F,bold=True)
for j,d in enumerate(DL):
    v=OFFICIAL.get(str(d))
    if v: c=s.cell(10,j+2,v); c.number_format='#,##0'; c.font=Font(name=F,color='0000FF')
s.cell(11,1,'المصدر: تغريدات مزاد أبو عبيد. الفرق عن المؤكد = صفقات لم تُنشر لها تغريدة.').font=Font(name=F,italic=True,color='666666')
s.cell(12,1,'ملاحظة: الأرقام تُحسب تلقائياً من ورقة «النتائج». الجياد «بانتظار التحقق» لم تُحسب كمباعة.').font=Font(name=F,italic=True,color='666666')
s.cell(14,1,'حسب المنشأ').font=Font(name=F,bold=True,size=12)
s.append(['المنشأ','المعروض','المباع','إجمالي المبيعات (ريال)'])
for c in s[15]: c.font=HF; c.fill=H
O=rng('L')
for j,o in enumerate(['إنتاج محلي','إنتاج محلي (يحتاج تأكيد)','توليد خارجي','مستورد','خيل عربية أصيلة'],16):
    s.cell(j,1,o).font=Font(name=F)
    s.cell(j,2,f'=COUNTIF({O},A{j})'); s.cell(j,3,f'=COUNTIFS({O},A{j},{N},"تم البيع")'); c=s.cell(j,4,f'=SUMIFS({P},{O},A{j},{N},"تم البيع")'); c.number_format='#,##0'
s.cell(22,1,'جمع النتائج وتصديرها بواسطة فهد الحريري ‎@xfahadzx — https://xfahadzx.github.io/mazad2026').font=Font(name=F,bold=True,color='1F3B2D')
# Sire table
s2=wb.create_sheet('حسب الفحل'); s2.sheet_view.rightToLeft=True
s2.append(['الفحل (EN)','المعروض','المباع','إجمالي المبيعات (ريال)','متوسط السعر (ريال)'])
for c in s2[1]: c.font=HF; c.fill=H
from collections import Counter
sires=Counter(r['sire_en'].upper() for r in rows if r['sire_en'])
S=rng('H')
for k,(sire,_) in enumerate(sires.most_common(),2):
    s2.cell(k,1,sire); s2.cell(k,2,f'=COUNTIF({S},A{k})'); s2.cell(k,3,f'=COUNTIFS({S},A{k},{N},"تم البيع")')
    c=s2.cell(k,4,f'=SUMIFS({P},{S},A{k},{N},"تم البيع")'); c.number_format='#,##0'
    c=s2.cell(k,5,f'=IFERROR(D{k}/C{k},0)'); c.number_format='#,##0'
for i,w in enumerate([26,10,10,20,18],1): s2.column_dimensions[get_column_letter(i)].width=w
# Notes
s3=wb.create_sheet('المصادر والتعريفات'); s3.sheet_view.rightToLeft=True; s3.column_dimensions['A'].width=28; s3.column_dimensions['B'].width=110
for a,b in [('جمع النتائج وتصديرها','فهد الحريري — ‎@xfahadzx — https://x.com/XfahadzX'),('التقرير التفاعلي','https://xfahadzx.github.io/mazad2026'),('',''),('المصادر',''),('كتيب المزاد','كتاب مزاد نادي سباقات الخيل 2026 (النسخة النهائية) — الرقم، الوصف، الأب والأم، المالك، النسب'),('نتائج البيع','حساب مزاد أبو عبيد في X ‎@ABDULAZIZ04980 — تغريدة لكل جواد مباع (المشتري، البائع، المبلغ)'),('بث المزاد','https://www.youtube.com/watch?v=U6wPr217LbQ (بث اليوم الثاني — بلا تفريغ نصي)'),('',''),('التعريفات',''),('إنتاج محلي','مولود في المملكة من أبوين فيها'),('مستورد','مولود خارج المملكة ثم استُورد (بلد الولادة غير السعودية)'),('توليد خارجي','الأم لُقّحت خارج المملكة ووُلد المهر في المملكة — مستنتج من كون الأب فحلاً مقيماً خارج المملكة'),('إنتاج محلي (يحتاج تأكيد)','مولود في السعودية، ولم يُذكر للأب إنتاج سعودي في الكتيب؛ يحتاج تأكيد مكان إقامة الفحل'),('بانتظار التحقق','لم تُجمع نتيجته بعد من المصدر — ليست «لم يتم البيع»'),('',''),('ملاحظة','الكتيب يسمّي «المالك» = البائع. إذا ذكرت تغريدة المزاد بائعاً مختلفاً يُعتمد ما في التغريدة.')]:
    s3.append([a,b])
for r in s3.iter_rows():
    for c in r: c.font=Font(name=F,bold=(c.column==1),size=11); c.alignment=Alignment(wrap_text=True,vertical='top')
wb.properties.creator='فهد الحريري @xfahadzx'; wb.properties.title='نتائج مزاد نادي سباقات الخيل 2026'
wb.move_sheet('المصادر والتعريفات',0) if False else None
wb.save(sys.argv[1])
