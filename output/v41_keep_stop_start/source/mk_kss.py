import openpyxl, datetime as dt
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart,Reference
F='Arial'; NAVY='14205A'
OUT='/home/user/-/output/v41_keep_stop_start/نموذج_نبقي_نوقف_نبدأ.xlsx'
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
CEN=Alignment(horizontal='center',vertical='center',wrap_text=True,readingOrder=2)
RIT=Alignment(horizontal='right',vertical='center',wrap_text=True,readingOrder=2)
INP=PatternFill('solid',fgColor='FFF2CC'); HDR=PatternFill('solid',fgColor=NAVY)
def fill(c): return PatternFill('solid',fgColor=c)
TYPES=[('نُبقي','2F7D4F','E2F0D9'),('نوقف','C00000','FBE2E2'),('نبدأ','1F5FBF','DDEBFA')]
STAT=['لم يبدأ','قيد التنفيذ','مكتمل','متعثر']
wb=openpyxl.Workbook()
def sheet(name,widths,tab):
    ws=wb.create_sheet(name); ws.sheet_view.rightToLeft=True; ws.sheet_properties.tabColor=tab
    for i,w in enumerate(widths): ws.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width=w
    return ws
def title(ws,t,n,sub=None):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n)
    c=ws.cell(1,1,t); c.font=Font(name=F,bold=True,size=16,color='FFFFFF'); c.fill=HDR; c.alignment=CEN; ws.row_dimensions[1].height=36
    if sub:
        ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=n)
        c=ws.cell(2,1,sub); c.font=Font(name=F,italic=True,size=10,color='595959'); c.alignment=CEN
def hdr(ws,r,c,v,col=NAVY):
    x=ws.cell(r,c,v); x.font=Font(name=F,bold=True,color='FFFFFF'); x.fill=fill(col); x.alignment=CEN; x.border=BOX; return x
def cell(ws,r,c,v=None,fmt=None,inp=False,b=False,al=CEN):
    x=ws.cell(r,c,v); x.font=Font(name=F,bold=b,color='0000FF' if inp else '000000'); x.alignment=al; x.border=BOX
    if inp: x.fill=INP
    if fmt: x.number_format=fmt
    return x
# ---------- how to
H=sheet('طريقة_الاستخدام',[4,110],'7F7F7F'); wb.remove(wb['Sheet'])
title(H,'نموذج «نُبقي • نوقف • نبدأ» — قرارات الفصل الدراسي الثاني من بيانات الفصل الأول',2)
steps=['الخلايا الصفراء فقط تُعبّأ (الخط الأزرق)، وكل ما سواها يُحسب تلقائيًا بالدوال.',
'(مؤشرات_الفصل_الأول): اكتبي المجال أو المادة أو المهارة، والنسبة السابقة (مثل نتيجة العام الماضي أو الاختبار القبلي) ونسبة الفصل الأول؛ فيظهر الفرق والاتجاه و«اقتراح أولي»: نُبقي عند ارتفاع ٥٪ فأكثر، ونبدأ بمعالجة عند انخفاض ٥٪ فأكثر أو نسبة أقل من الحد المحدد.',
'الاقتراح الأولي مجرد مؤشر للنقاش، والقرار النهائي لفريق المدرسة بعد قراءة الأسباب.',
'(القرارات): لكل قرار اختاري النوع (نُبقي/نوقف/نبدأ)، واكتبي القرار، والدليل من البيانات، والمسؤول، وتاريخ البدء والموعد النهائي، ومؤشر النجاح، ثم حدّثي الحالة أولًا بأول.',
'يحسب النموذج الأيام المتبقية ويُظهر تنبيه «متأخر» أو «يقترب الموعد» تلقائيًا.',
'(لوحة_القرارات): تعرض القرارات في ثلاثة أعمدة ملوّنة مع المسؤول والحالة، ونسبة الإنجاز لكل عمود، وتنبيهًا إذا زادت القرارات عن ٣ في العمود الواحد.',
'القاعدة الذهبية: قرار واحد إلى ثلاثة في كل عمود يكفي؛ ثلاثة قرارات تُنفَّذ أفضل من عشرة تبقى على الورق.',
'البيانات والأمثلة الموجودة افتراضية للتوضيح فقط؛ امسحيها واكتبي بيانات مدرستك. ويُفضّل استخدام الرموز بدل أسماء الطلبة، والعمل على الملف في جهازك حفاظًا على خصوصية البيانات.']
for i,s in enumerate(steps):
    cell(H,3+i,1,i+1,b=True); x=cell(H,3+i,2,s,al=RIT); H.row_dimensions[3+i].height=34
# ---------- indicators
I=sheet('مؤشرات_الفصل_الأول',[5,30,14,14,12,12,24,34],'BF8F00')
title(I,'مؤشرات الفصل الأول ← اقتراح أولي للقرار',8,'البيانات أدناه افتراضية للتوضيح — استبدليها ببيانات مدرستك')
I['B3']='حد الارتفاع الملحوظ:'; I['C3']=0.05; I['D3']='الحد الأدنى المقبول:'; I['E3']=0.6
for c in ('B3','D3'): I[c].font=Font(name=F,bold=True); I[c].alignment=RIT
for c in ('C3','E3'): cell(I,3,openpyxl.utils.column_index_from_string(c[0]),I[c].value,'0%',inp=True)
heads=['#','المجال / المادة / المهارة','النسبة السابقة','نسبة الفصل الأول','الفرق','الاتجاه','اقتراح أولي','ملاحظة الفريق']
for j,h in enumerate(heads): hdr(I,5,1+j,h)
ex=[('الرياضيات – الصف السادس',0.62,0.73,'طُبّقت استراتيجية التعلم بالأقران'),('العلوم – الصف الخامس',0.66,0.58,'ضعف في مهارة تفسير الرسوم'),
    ('اللغة العربية – القراءة الجهرية',0.64,0.65,'حصص تقوية أسبوعية بلا تغيّر واضح'),('اللغة الإنجليزية – الكتابة',0.55,0.52,'المهارة ضعيفة في أكثر من صف'),('الدراسات الاجتماعية',0.61,0.68,'')]
N=30
for i in range(N):
    r=6+i; cell(I,r,1,i+1)
    e=ex[i] if i<len(ex) else (None,None,None,None)
    cell(I,r,2,e[0],inp=True,al=RIT); cell(I,r,3,e[1],'0%',inp=True); cell(I,r,4,e[2],'0%',inp=True)
    cell(I,r,5,f'=IF(OR(C{r}="",D{r}=""),"",D{r}-C{r})','+0%;-0%;0%')
    cell(I,r,6,f'=IF(E{r}="","",IF(E{r}>=$C$3,"ارتفاع ▲",IF(E{r}<=-$C$3,"انخفاض ▼","ثبات ●")))')
    cell(I,r,7,f'=IF(E{r}="","",IF(E{r}>=$C$3,"نُبقي (وربما نعمّم)",IF(OR(E{r}<=-$C$3,D{r}<$E$3),"نبدأ بمعالجة","راجعي: نوقف أو نغيّر؟")))',b=True)
    cell(I,r,8,e[3],inp=True,al=RIT)
last=6+N-1
for txt,col,bg in (('نُبقي','2F7D4F','E2F0D9'),('نبدأ','1F5FBF','DDEBFA'),('راجعي','C00000','FBE2E2')):
    I.conditional_formatting.add(f'G6:G{last}',FormulaRule(formula=[f'LEFT($G6,{len(txt)})="{txt}"'],fill=fill(bg),font=Font(bold=True,color=col)))
I.conditional_formatting.add(f'E6:E{last}',FormulaRule(formula=['AND(ISNUMBER($E6),$E6>=$C$3)'],font=Font(bold=True,color='2F7D4F')))
I.conditional_formatting.add(f'E6:E{last}',FormulaRule(formula=['AND(ISNUMBER($E6),$E6<=-$C$3)'],font=Font(bold=True,color='C00000')))
I.freeze_panes='C6'
ch=BarChart(); ch.type='col'; ch.title='السابقة مقابل الفصل الأول'; ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1
ch.add_data(Reference(I,min_col=3,max_col=4,min_row=5,max_row=5+len(ex)),titles_from_data=True); ch.set_categories(Reference(I,min_col=2,min_row=6,max_row=5+len(ex)))
ch.width=22; ch.height=9; ch.roundedCorners=False; ch.title.overlay=False; ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
I.add_chart(ch,'J5')
# ---------- decisions
D=sheet('القرارات',[5,11,36,34,16,13,13,28,13,11,16,5,5,5],'1F5FBF')
title(D,'قرارات الفصل الدراسي الثاني',11,'لكل قرار: دليل من البيانات + مسؤول + موعد + مؤشر نجاح — الأمثلة افتراضية')
heads=['#','النوع','القرار','الدليل من البيانات','المسؤول','تاريخ البدء','الموعد النهائي','مؤشر النجاح','الحالة','الأيام المتبقية','تنبيه']
for j,h in enumerate(heads): hdr(D,4,1+j,h)
d0=dt.date(2027,1,10)
exd=[('نُبقي','تعميم التعلم بالأقران على رياضيات الخامس','رياضيات السادس ارتفعت من ٦٢٪ إلى ٧٣٪','منسقة الرياضيات',d0,dt.date(2027,2,28),'إتقان رياضيات الخامس ٧٠٪ فأكثر','قيد التنفيذ'),
     ('نوقف','إيقاف حصص التقوية بصيغتها الحالية واستبدالها بمجموعات مهارية قصيرة','القراءة الجهرية ٦٤٪ ← ٦٥٪ رغم الحصص الأسبوعية','مشرفة اللغة العربية',d0,dt.date(2027,1,31),'تحسّن ٥٪ في اختبار القراءة القصير','لم يبدأ'),
     ('نبدأ','خطة مركّزة لمهارة الكتابة في الإنجليزي لكل الصفوف','الكتابة ٥٥٪ ← ٥٢٪ وضعفها في أكثر من صف','رئيسة قسم اللغة الإنجليزية',d0,dt.date(2027,3,15),'إتقان الكتابة ٦٠٪ فأكثر','قيد التنفيذ'),
     ('نبدأ','أنشطة تفسير الرسوم البيانية في علوم الخامس','العلوم ٦٦٪ ← ٥٨٪','معلمة العلوم',d0,dt.date(2027,1,5),'إتقان مهارة التفسير ٦٥٪','متعثر')]
NR=40
for i in range(NR):
    r=5+i; e=exd[i] if i<len(exd) else (None,)*8
    cell(D,r,1,f'=IF(C{r}="","",ROW()-4)')
    cell(D,r,2,e[0],inp=True,b=True); cell(D,r,3,e[1],inp=True,al=RIT); cell(D,r,4,e[2],inp=True,al=RIT); cell(D,r,5,e[3],inp=True)
    cell(D,r,6,e[4],'yyyy/mm/dd',inp=True); cell(D,r,7,e[5],'yyyy/mm/dd',inp=True); cell(D,r,8,e[6],inp=True,al=RIT); cell(D,r,9,e[7],inp=True)
    cell(D,r,10,f'=IF(OR(G{r}="",I{r}="مكتمل"),"",G{r}-TODAY())','0')
    cell(D,r,11,f'=IF(C{r}="","",IF(I{r}="مكتمل","✔ مكتمل",IF(G{r}="","حدّدي موعدًا",IF(G{r}<TODAY(),"⚠ متأخر",IF(G{r}-TODAY()<=7,"يقترب الموعد","في الوقت")))))',b=True)
    for k,(t,_,_) in enumerate(TYPES):
        D.cell(r,12+k,f'=IF(AND($B{r}="{t}",$C{r}<>""),COUNTIFS($B$5:$B{r},"{t}",$C$5:$C{r},"<>"),"")')
D.column_dimensions['L'].hidden=D.column_dimensions['M'].hidden=D.column_dimensions['N'].hidden=True
LR=4+NR
dv=DataValidation(type='list',formula1='"نُبقي,نوقف,نبدأ"'); D.add_data_validation(dv); dv.add(f'B5:B{LR}')
dv=DataValidation(type='list',formula1='"'+','.join(STAT)+'"'); D.add_data_validation(dv); dv.add(f'I5:I{LR}')
for t,col,bg in TYPES: D.conditional_formatting.add(f'B5:B{LR}',FormulaRule(formula=[f'$B5="{t}"'],fill=fill(bg),font=Font(bold=True,color=col)))
for s,bg,col in (('مكتمل','C6EFCE','006100'),('قيد التنفيذ','FFEB9C','7F6000'),('متعثر','FFC7CE','9C0006'),('لم يبدأ','EDEDED','404040')):
    D.conditional_formatting.add(f'I5:I{LR}',FormulaRule(formula=[f'$I5="{s}"'],fill=fill(bg),font=Font(bold=True,color=col)))
D.conditional_formatting.add(f'K5:K{LR}',FormulaRule(formula=['LEFT($K5,3)="⚠ م"'],fill=fill('FFC7CE'),font=Font(bold=True,color='9C0006')))
D.conditional_formatting.add(f'K5:K{LR}',FormulaRule(formula=['$K5="يقترب الموعد"'],fill=fill('FFEB9C'),font=Font(bold=True,color='7F6000')))
D.conditional_formatting.add(f'K5:K{LR}',FormulaRule(formula=['LEFT($K5,1)="✔"'],fill=fill('C6EFCE'),font=Font(bold=True,color='006100')))
D.freeze_panes='D5'
# ---------- board
B=sheet('لوحة_القرارات',[2]+[30,16,14,2]*3,'FF0066')
title(B,'لوحة «نُبقي • نوقف • نبدأ» — الفصل الدراسي الثاني',12,'تتحدّث تلقائيًا من ورقة القرارات')
K=5
for k,(t,col,bg) in enumerate(TYPES):
    c0=2+4*k; L=openpyxl.utils.get_column_letter; a,b,cc=L(c0),L(c0+1),L(c0+2)
    B.merge_cells(start_row=4,start_column=c0,end_row=4,end_column=c0+2)
    x=B.cell(4,c0,['✔ نُبقي — ما نجح بالدليل','✖ نوقف — ما استهلك الوقت بلا أثر','➕ نبدأ — فجوة لم نعالجها'][k]); x.font=Font(name=F,bold=True,size=14,color='FFFFFF'); x.fill=fill(col); x.alignment=CEN
    B.row_dimensions[4].height=34
    hc=L(12+k)
    labs=[('عدد القرارات',f'=COUNTIFS(\'القرارات\'!$B$5:$B${LR},"{t}",\'القرارات\'!$C$5:$C${LR},"<>")','0'),
          ('المكتمل',f'=COUNTIFS(\'القرارات\'!$B$5:$B${LR},"{t}",\'القرارات\'!$I$5:$I${LR},"مكتمل")','0'),
          ('نسبة الإنجاز',f'=IF({a}5=0,"",{a}6/{a}5)'.replace(f'{a}5',f'{cc}5').replace(f'{a}6',f'{cc}6'),'0%')]
    for j,(lab,f,fmt) in enumerate(labs):
        B.merge_cells(start_row=5+j,start_column=c0,end_row=5+j,end_column=c0+1)
        x=B.cell(5+j,c0,lab); x.font=Font(name=F,bold=True,color=col); x.fill=fill(bg); x.alignment=CEN; x.border=BOX
        cell(B,5+j,c0+2,f,fmt,b=True).fill=fill(bg)
    B.merge_cells(start_row=8,start_column=c0,end_row=8,end_column=c0+2)
    x=B.cell(8,c0,f'=IF({cc}5>3,"⚠ ركّزي: ٣ قرارات كحد أقصى",IF({cc}5=0,"لا توجد قرارات بعد","✔ عدد مناسب"))'); x.font=Font(name=F,bold=True,color='595959'); x.alignment=CEN
    B.conditional_formatting.add(f'{a}8:{cc}8',FormulaRule(formula=[f'${cc}$5>3'],fill=fill('FFC7CE'),font=Font(bold=True,color='9C0006')))
    for j,h in enumerate(['القرار','المسؤول','الحالة']): hdr(B,10,c0+j,h,col)
    for n in range(10):
        r=11+n; m=f"MATCH({n+1},'القرارات'!${hc}$5:${hc}${LR},0)"
        for j,src in enumerate('CEI'):
            x=cell(B,r,c0+j,f"=IFERROR(INDEX('القرارات'!${src}$5:${src}${LR},{m}),\"\")",al=RIT if j==0 else CEN)
        B.row_dimensions[r].height=34
    for s,sbg,scol in (('مكتمل','C6EFCE','006100'),('قيد التنفيذ','FFEB9C','7F6000'),('متعثر','FFC7CE','9C0006'),('لم يبدأ','EDEDED','404040')):
        B.conditional_formatting.add(f'{cc}11:{cc}20',FormulaRule(formula=[f'{cc}11="{s}"'],fill=fill(sbg),font=Font(bold=True,color=scol)))
    B.conditional_formatting.add(f'{a}11:{a}20',FormulaRule(formula=[f'{a}11<>""'],fill=fill(bg)))
B.merge_cells('B22:L22'); x=B['B22']; x.value='القاعدة الذهبية: ثلاثة قرارات تُنفَّذ… أفضل من عشرة تبقى على الورق'; x.font=Font(name=F,bold=True,size=13,color='FFFFFF'); x.fill=HDR; x.alignment=CEN; B.row_dimensions[22].height=30
B.merge_cells('B23:L23'); x=B['B23']; x.value=f'=" قرارات متأخرة: "&COUNTIF(\'القرارات\'!$K$5:$K${LR},"⚠ متأخر")&"   |   متعثرة: "&COUNTIF(\'القرارات\'!$I$5:$I${LR},"متعثر")&"   |   مكتملة: "&COUNTIF(\'القرارات\'!$I$5:$I${LR},"مكتمل")&" من "&COUNTA(\'القرارات\'!$C$5:$C${LR})'; x.font=Font(name=F,bold=True,color='C00000'); x.alignment=CEN
wb.move_sheet('لوحة_القرارات',-2); wb.active=1
wb.save(OUT); print(OUT)
