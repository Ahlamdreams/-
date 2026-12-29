import openpyxl, random
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as CL
random.seed(7)
OUT='/home/user/-/output/v36_mastery_template/قالب_نسب_الإتقان.xlsx'
F='Arial'; NAVY='1F2A5A'; GOLD='F2B632'
def font(b=False,c='000000',s=11): return Font(name=F,bold=b,color=c,size=s)
thin=Side(style='thin',color='BFC5D2'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HDR=PatternFill('solid',fgColor=NAVY); INP=PatternFill('solid',fgColor='FFF2CC'); SUB=PatternFill('solid',fgColor='E8ECF7')
CEN=Alignment(horizontal='center',vertical='center',wrap_text=True)
def hdr(ws,r,c,v):
    x=ws.cell(r,c,v); x.font=font(True,'FFFFFF'); x.fill=HDR; x.alignment=CEN; x.border=BOX; return x
def cell(ws,r,c,v,fmt=None,inp=False,b=False,fill=None):
    x=ws.cell(r,c,v); x.font=font(b,'0000FF' if inp else '000000'); x.alignment=CEN; x.border=BOX
    if inp: x.fill=INP
    elif fill: x.fill=fill
    if fmt: x.number_format=fmt
    return x
def title(ws,text,span):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=span)
    x=ws.cell(1,1,text); x.font=font(True,'FFFFFF',15); x.fill=PatternFill('solid',fgColor=NAVY); x.alignment=CEN; ws.row_dimensions[1].height=32
def setup(ws,widths):
    ws.sheet_view.rightToLeft=True
    for i,w in enumerate(widths,1): ws.column_dimensions[CL(i)].width=w
wb=openpyxl.Workbook()
# ---------------- settings ----------------
S=wb.active; S.title='الإعدادات'; setup(S,[24]+[11]*12+[3,26,14])
title(S,'الإعدادات — عدّلي الخلايا الصفراء فقط',16)
CLS=[('الصف الخامس','خامس %d'%i) for i in range(1,7)]+[('الصف السادس','سادس %d'%i) for i in range(1,7)]
S['A3']='١) الفصول وعدد الطالبات (الفصل الذي لا يوجد ضعي له صفرًا)'; S['A3'].font=font(True,NAVY,12)
for j,h in enumerate(['الرقم','المرحلة','الفصل','إجمالي الطالبات']): hdr(S,4,j+1,h)
for i,(g,c) in enumerate(CLS):
    r=5+i; cell(S,r,1,i+1); cell(S,r,2,g,inp=True); cell(S,r,3,c,inp=True); cell(S,r,4,random.randint(24,31),inp=True)
S['O3']='٢) سلّم الحكم (حسب المعتمد في مدرستك)'; S['O3'].font=font(True,NAVY,12)
hdr(S,4,15,'الحكم'); hdr(S,4,16,'من نسبة')
JUD=[('متميز',0.70),('جيد',0.60),('ملائم',0.50),('غير ملائم',0.40),('تحتاج إلى تدخل سريع',0)]
for i,(j,v) in enumerate(JUD): cell(S,5+i,15,j,inp=True); cell(S,5+i,16,v,'0%',inp=True)
S['A19']='٣) المواد والمعلمة المسندة لكل مادة في كل فصل'; S['A19'].font=font(True,NAVY,12)
hdr(S,20,1,'المادة')
for k in range(12): hdr(S,20,2+k,'=C%d'%(5+k))
SUBJ=['التربية الإسلامية','اللغة العربية','الرياضيات','العلوم','الدراسات الاجتماعية','اللغة الإنجليزية']
TEACH=['معلمة %d'%i for i in range(1,13)]
for i,s in enumerate(SUBJ):
    cell(S,21+i,1,s,inp=True)
    for k in range(12): cell(S,21+i,2+k,TEACH[(i*2+(k//6))%12],inp=True)
S['O19']='٤) قائمة المعلمات'; S['O19'].font=font(True,NAVY,12); hdr(S,20,15,'اسم المعلمة')
for i,t in enumerate(TEACH): cell(S,21+i,15,t,inp=True)
hdr(S,28,1,'إجمالي الطالبات (تلقائي)')
for k in range(12): cell(S,28,2+k,'=D%d'%(5+k),fill=SUB)
S['A29']='صف مساعد تستخدمه الدوال — لا تعدّليه.'; S['A29'].font=font(False,'808080',9)
S['A31']='* الأسماء والأرقام الحالية افتراضية للتوضيح فقط؛ استبدليها ببيانات مدرستك.'; S['A31'].font=font(True,'C00000',10)
SET="'الإعدادات'"
# ---------------- input sheets ----------------
def input_sheet(name,sem,base):
    W=wb.create_sheet(name); setup(W,[24]+[11]*12+[14])
    title(W,f'إدخال عدد المتقنات — {sem}',14)
    W['A2']='اكتبي في كل خلية صفراء عدد الطالبات المتقنات (لا النسبة). الخلية تتلوّن بالأحمر إن زاد العدد عن إجمالي الفصل.'; W['A2'].font=font(False,'595959',10)
    hdr(W,3,1,'المادة')
    for k in range(12): hdr(W,3,2+k,f'={SET}!C{5+k}')
    hdr(W,3,14,'مجموع المتقنات')
    for i in range(6):
        r=4+i; cell(W,r,1,f'={SET}!A{21+i}',b=True,fill=SUB)
        for k in range(12):
            tot=base[k]; cell(W,r,2+k,int(tot*random.uniform(0.38,0.95)),inp=True)
        cell(W,r,14,f'=SUM(B{r}:M{r})',b=True)
    dv=DataValidation(type='whole',operator='between',formula1='0',formula2='100',showErrorMessage=True,error='أدخلي عددًا صحيحًا')
    W.add_data_validation(dv); dv.add('B4:M9')
    W.conditional_formatting.add('B4:M9',FormulaRule(formula=[f"B4>INDEX({SET}!$B$28:$M$28,1,COLUMN(B4)-1)"],fill=PatternFill('solid',fgColor='FFC7CE')))
    W.freeze_panes='B4'
    return W
base=[S.cell(5+k,4).value for k in range(12)]
input_sheet('إدخال_ف1','الفصل الدراسي الأول',base); input_sheet('إدخال_ف2','الفصل الدراسي الثاني',base)
# ---------------- calculations ----------------
C=wb.create_sheet('الحسابات'); setup(C,[24]+[10]*12+[12,12,12])
title(C,'الحسابات التلقائية — نسب الإتقان (لا تعدّلي هذه الورقة)',16)
def judge(ref):
    return (f'IF({ref}="","",IF({ref}>={SET}!$P$5,{SET}!$O$5,IF({ref}>={SET}!$P$6,{SET}!$O$6,'
            f'IF({ref}>={SET}!$P$7,{SET}!$O$7,IF({ref}>={SET}!$P$8,{SET}!$O$8,{SET}!$O$9)))))')
CALC={}
for b,(inp,sem) in enumerate((("'إدخال_ف1'",'الفصل الأول'),("'إدخال_ف2'",'الفصل الثاني'))):
    r0=3+b*11; C.cell(r0,1,f'نسب الإتقان — {sem}').font=font(True,NAVY,12)
    hdr(C,r0+1,1,'المادة')
    for k in range(12): hdr(C,r0+1,2+k,f'={SET}!C{5+k}')
    for j,h in enumerate(['إتقان الخامس','إتقان السادس','إتقان المرحلة']): hdr(C,r0+1,14+j,h)
    for i in range(6):
        r=r0+2+i; ir=4+i; cell(C,r,1,f'={SET}!A{21+i}',b=True,fill=SUB)
        for k in range(12):
            col=CL(2+k); cell(C,r,2+k,f'=IF({SET}!{col}$28=0,"",{inp}!{col}{ir}/{SET}!{col}$28)','0%')
        cell(C,r,14,f'=IF(SUM({SET}!$B$28:$G$28)=0,"",SUM({inp}!B{ir}:G{ir})/SUM({SET}!$B$28:$G$28))','0%',b=True)
        cell(C,r,15,f'=IF(SUM({SET}!$H$28:$M$28)=0,"",SUM({inp}!H{ir}:M{ir})/SUM({SET}!$H$28:$M$28))','0%',b=True)
        cell(C,r,16,f'=IF(SUM({SET}!$B$28:$M$28)=0,"",SUM({inp}!B{ir}:M{ir})/SUM({SET}!$B$28:$M$28))','0%',b=True)
    r=r0+8; cell(C,r,1,'إتقان الفصل (جميع المواد)',b=True,fill=SUB)
    for k in range(12):
        col=CL(2+k); cell(C,r,2+k,f'=IF({SET}!{col}$28=0,"",SUM({inp}!{col}4:{col}9)/({SET}!{col}$28*COUNTA({SET}!$A$21:$A$26)))','0%',b=True)
    cell(C,r,14,f'=IF(SUM({SET}!$B$28:$G$28)=0,"",SUM({inp}!B4:G9)/(SUM({SET}!$B$28:$G$28)*COUNTA({SET}!$A$21:$A$26)))','0%',b=True)
    cell(C,r,15,f'=IF(SUM({SET}!$H$28:$M$28)=0,"",SUM({inp}!H4:M9)/(SUM({SET}!$H$28:$M$28)*COUNTA({SET}!$A$21:$A$26)))','0%',b=True)
    cell(C,r,16,f'=IF(SUM({SET}!$B$28:$M$28)=0,"",SUM({inp}!B4:M9)/(SUM({SET}!$B$28:$M$28)*COUNTA({SET}!$A$21:$A$26)))','0%',b=True)
    CALC[b]=r0+2   # first subject row; overall row = r0+8
# ---------------- comparison ----------------
M=wb.create_sheet('المقارنة'); setup(M,[22,14,13,18,13,18,11,13,12,18])
title(M,'مقارنة نسب الإتقان بين الفصلين الدراسيين',10)
for j,h in enumerate(['المادة','المستوى','إتقان ف١','الحكم','إتقان ف٢','الحكم','الفرق (+/-)','اتجاه التغير','المتوسط','الحكم']): hdr(M,3,j+1,h)
r=4; GC={'الصف الخامس':14,'الصف السادس':15,'المرحلة':16}
for i in range(7):
    for g,(lab,cc) in enumerate(GC.items()):
        col=CL(cc)
        src1=f"'الحسابات'!{col}{CALC[0]+i}"; src2=f"'الحسابات'!{col}{CALC[1]+i}"
        cell(M,r,1,(f'={SET}!A{21+i}' if i<6 else 'جميع المواد') if g==0 else '',b=True,fill=SUB)
        cell(M,r,2,lab,fill=SUB if lab=='المرحلة' else None,b=lab=='المرحلة')
        cell(M,r,3,f'={src1}','0%'); cell(M,r,4,'='+judge(f'C{r}'))
        cell(M,r,5,f'={src2}','0%'); cell(M,r,6,'='+judge(f'E{r}'))
        cell(M,r,7,f'=IF(OR(C{r}="",E{r}=""),"",E{r}-C{r})','+0%;-0%;0%')
        cell(M,r,8,f'=IF(G{r}="","",IF(G{r}>0,"تحسّن ▲",IF(G{r}<0,"تراجع ▼","ثبات ●")))')
        cell(M,r,9,f'=IF(OR(C{r}="",E{r}=""),"",AVERAGE(C{r},E{r}))','0%'); cell(M,r,10,'='+judge(f'I{r}'))
        r+=1
MLAST=r-1
M.freeze_panes='C4'
# ---------------- by teacher ----------------
T=wb.create_sheet('حسب_المعلمة'); setup(T,[18,14,14,14,12,18,14,12,18,11,13])
title(T,'نسب الإتقان على مستوى كل معلمة',11)
T['A2']='تُحسب من جدول الإسناد في الإعدادات: مجموع المتقنات في فصول المعلمة ÷ مجموع طالبات تلك الفصول.'; T['A2'].font=font(False,'595959',10)
for j,h in enumerate(['المعلمة','عدد الإسنادات','الطالبات المقيّمات','المتقنات ف١','إتقان ف١','الحكم','المتقنات ف٢','إتقان ف٢','الحكم','الفرق','الاتجاه']): hdr(T,3,j+1,h)
A=f"{SET}!$B$21:$M$26"; TOT=f"{SET}!$B$28:$M$28"
for i in range(12):
    r=4+i; cell(T,r,1,f'=IF({SET}!O{21+i}="","",{SET}!O{21+i})',b=True,fill=SUB)
    cell(T,r,2,f'=IF(A{r}="","",COUNTIF({A},A{r}))')
    cell(T,r,3,f'=IF(A{r}="","",SUMPRODUCT(({A}=A{r})*{TOT}))')
    cell(T,r,4,f"=IF(A{r}=\"\",\"\",SUMPRODUCT(({A}=A{r})*'إدخال_ف1'!$B$4:$M$9))")
    cell(T,r,5,f'=IF(OR(A{r}="",C{r}=0),"",D{r}/C{r})','0%'); cell(T,r,6,'='+judge(f'E{r}'))
    cell(T,r,7,f"=IF(A{r}=\"\",\"\",SUMPRODUCT(({A}=A{r})*'إدخال_ف2'!$B$4:$M$9))")
    cell(T,r,8,f'=IF(OR(A{r}="",C{r}=0),"",G{r}/C{r})','0%'); cell(T,r,9,'='+judge(f'H{r}'))
    cell(T,r,10,f'=IF(OR(E{r}="",H{r}=""),"",H{r}-E{r})','+0%;-0%;0%')
    cell(T,r,11,f'=IF(J{r}="","",IF(J{r}>0,"تحسّن ▲",IF(J{r}<0,"تراجع ▼","ثبات ●")))')
# ---------------- dashboard ----------------
D=wb.create_sheet('لوحة_المؤشرات',0); setup(D,[16,12,12,11,10,3,22,12,12,11])
title(D,'لوحة مؤشرات نسب الإتقان',10)
O1=CALC[0]+6; O2=CALC[1]+6
KP=[('إتقان الخامس ف٢',f"='الحسابات'!N{O2}",'0%'),('إتقان السادس ف٢',f"='الحسابات'!O{O2}",'0%'),('إتقان المرحلة ف٢',f"='الحسابات'!P{O2}",'0%'),
    ('التغير عن ف١',f"=IF(OR('الحسابات'!P{O1}=\"\",'الحسابات'!P{O2}=\"\"),\"\",'الحسابات'!P{O2}-'الحسابات'!P{O1})",'+0%;-0%;0%'),('إجمالي الطالبات',f"=SUM({SET}!D5:D16)",'0')]
for j,(lab,f,fmt) in enumerate(KP):
    c=1+j*2
    D.merge_cells(start_row=3,start_column=c,end_row=3,end_column=c+1); D.merge_cells(start_row=4,start_column=c,end_row=4,end_column=c+1)
    x=D.cell(3,c,lab); x.font=font(True,'FFFFFF'); x.fill=HDR; x.alignment=CEN
    y=D.cell(4,c,f); y.font=Font(name=F,bold=True,size=22,color=NAVY); y.alignment=CEN; y.number_format=fmt; y.fill=PatternFill('solid',fgColor='F4F6FB')
D.cell(5,7,f'=IF(\'الحسابات\'!P{O2}="","","حكم المرحلة: "&'+judge(f"'الحسابات'!P{O2}")+')').font=font(True,NAVY,12)
D.row_dimensions[4].height=44
for j,h in enumerate(['الفصل','إتقان ف١','إتقان ف٢','الفرق','الترتيب']): hdr(D,7,1+j,h)
for k in range(12):
    r=8+k; col=CL(2+k)
    cell(D,r,1,f'={SET}!C{5+k}',b=True,fill=SUB); cell(D,r,2,f"='الحسابات'!{col}{O1}",'0%'); cell(D,r,3,f"='الحسابات'!{col}{O2}",'0%')
    cell(D,r,4,f'=IF(OR(B{r}="",C{r}=""),"",C{r}-B{r})','+0%;-0%;0%'); cell(D,r,5,f'=IF(C{r}="","",RANK(C{r},$C$8:$C$19))')
for j,h in enumerate(['المادة (المرحلة)','إتقان ف١','إتقان ف٢','الفرق']): hdr(D,7,7+j,h)
for i in range(6):
    r=8+i; cell(D,r,7,f'={SET}!A{21+i}',b=True,fill=SUB); cell(D,r,8,f"='الحسابات'!P{CALC[0]+i}",'0%'); cell(D,r,9,f"='الحسابات'!P{CALC[1]+i}",'0%')
    cell(D,r,10,f'=IF(OR(H{r}="",I{r}=""),"",I{r}-H{r})','+0%;-0%;0%')
D['G15']='الألوان: أخضر متميز • أزرق جيد • أصفر ملائم • برتقالي غير ملائم • أحمر تدخل سريع'; D['G15'].font=font(False,'595959',9)
def chart(t,cats,data,anchor,w=17,h=8):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1
    ch.add_data(data,titles_from_data=True); ch.set_categories(cats); ch.width=w; ch.height=h
    ch.roundedCorners=False; ch.legend.overlay=False; ch.title.overlay=False if ch.title else None
    ch.x_axis.delete=False; ch.y_axis.delete=False; ch.legend.position='b'
    D.add_chart(ch,anchor)
chart('إتقان الفصول: ف١ مقابل ف٢',Reference(D,min_col=1,min_row=8,max_row=19),Reference(D,min_col=2,max_col=3,min_row=7,max_row=19),'A22',w=13)
chart('إتقان المواد على مستوى المرحلة',Reference(D,min_col=7,min_row=8,max_row=13),Reference(D,min_col=8,max_col=9,min_row=7,max_row=13),'G22',w=15)
ch=BarChart(); ch.type='bar'; ch.title='إتقان المعلمات (ف٢)'; ch.x_axis.number_format='0%'
ch.add_data(Reference(T,min_col=8,min_row=3,max_row=15),titles_from_data=True); ch.set_categories(Reference(T,min_col=1,min_row=4,max_row=15))
ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1; ch.width=28; ch.height=9
ch.roundedCorners=False; ch.legend=None; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
D.add_chart(ch,'A40')
# ---------------- judgement colour rules ----------------
COL=[('C6EFCE','006100'),('DDEBF7','1F4E78'),('FFF2CC','7F6000'),('FCE4D6','C65911'),('FFC7CE','9C0006')]
def colorize(ws,rng,first):
    for i,(bg,fg) in enumerate(COL):
        if i<4: f=f'AND(ISNUMBER({first}),{first}>={SET}!$P${5+i}' + (f',{first}<{SET}!$P${4+i})' if i>0 else ')')
        else: f=f'AND(ISNUMBER({first}),{first}<{SET}!$P$8)'
        ws.conditional_formatting.add(rng,FormulaRule(formula=[f],fill=PatternFill('solid',fgColor=bg),font=Font(color=fg,bold=True)))
def colorize_text(ws,rng,first):
    for i,(bg,fg) in enumerate(COL):
        ws.conditional_formatting.add(rng,FormulaRule(formula=[f'{first}={SET}!$O${5+i}'],fill=PatternFill('solid',fgColor=bg),font=Font(color=fg,bold=True)))
for b in (0,1):
    r0=CALC[b]; colorize(C,f'B{r0}:P{r0+6}',f'B{r0}')
for c in 'CEI': colorize(M,f'{c}4:{c}{MLAST}',f'{c}4')
for c in 'DFJ': colorize_text(M,f'{c}4:{c}{MLAST}',f'{c}4')
for c in 'EH': colorize(T,f'{c}4:{c}15',f'{c}4')
for c in 'FI': colorize_text(T,f'{c}4:{c}15',f'{c}4')
colorize(D,'B8:C19','B8'); colorize(D,'H8:I13','H8')
for ws,rng in ((M,f'G4:H{MLAST}'),(T,'J4:K15'),(D,'D8:D19'),(D,'J8:J13')):
    a=rng.split(':')[0]; col=''.join(ch for ch in a if ch.isalpha()); row=''.join(ch for ch in a if ch.isdigit())
    num=f'{col}{row}'
    ws.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER(${col}{row}),${col}{row}>0)'],font=Font(color='008000',bold=True)))
    ws.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER(${col}{row}),${col}{row}<0)'],font=Font(color='C00000',bold=True)))
# ---------------- how to ----------------
H=wb.create_sheet('طريقة_الاستخدام',0); setup(H,[4,95])
title(H,'قالب متابعة نسب الإتقان — طريقة الاستخدام',2)
steps=['الخلايا الصفراء فقط هي التي تُعدَّل، وكل ما سواها يُحسب تلقائيًا بالدوال.',
 'ورقة (الإعدادات): أسماء الفصول وعدد طالبات كل فصل، وسلّم الحكم، والمواد، والمعلمة المسندة لكل مادة في كل فصل، وقائمة المعلمات.',
 'ورقة (إدخال_ف1) و(إدخال_ف2): اكتبي عدد الطالبات المتقنات لكل مادة في كل فصل (عددًا لا نسبة). تتلوّن الخلية بالأحمر إن زاد العدد عن إجمالي الفصل.',
 'ورقة (الحسابات): نسبة الإتقان لكل فصل ومادة، ولكل صف (الخامس، السادس)، وللمرحلة، ولكل فصل في جميع المواد.',
 'ورقة (المقارنة): إتقان ف١ وف٢ والحكم والفرق واتجاه التغير والمتوسط لكل مادة على مستوى الصف والمرحلة.',
 'ورقة (حسب_المعلمة): نسبة إتقان كل معلمة من جدول الإسناد، في الفصلين، مع الفرق والاتجاه.',
 'ورقة (لوحة_المؤشرات): البطاقات والترتيب والرسوم البيانية تتحدث وحدها.',
 'معادلة الإتقان: عدد المتقنات ÷ إجمالي الطالبات. والحكم يُقرأ من سلّم الحكم في الإعدادات، ويمكن تعديل حدوده.',
 'لاستخدام القالب في اختبار أو عام جديد: احفظي نسخة، ثم امسحي الأعداد الصفراء في ورقتي الإدخال وأدخلي الجديدة.',
 'تنبيه: كل الأسماء والأرقام الموجودة افتراضية للتوضيح. الملف يعمل على جهازك ولا يحتاج إرسال أي بيانات لأي أداة.']
for i,s in enumerate(steps):
    a=H.cell(3+i,1,i+1); a.font=font(True,'FFFFFF'); a.fill=PatternFill('solid',fgColor=GOLD if i else 'C00000'); a.alignment=CEN
    b=H.cell(3+i,2,s); b.font=font(i==0 or i==9,'000000',12); b.alignment=Alignment(wrap_text=True,vertical='center',horizontal='right'); H.row_dimensions[3+i].height=36
H.cell(14,2,'مثال الإدخال: إذا كان في (خامس 1) ثمانٍ وعشرون طالبة، وأتقنت الرياضيات إحدى وعشرون، اكتبي 21 فتظهر النسبة 75% بحكم «متميز».').font=font(False,NAVY,11)
H.cell(14,2).alignment=Alignment(wrap_text=True,horizontal='right'); H.row_dimensions[14].height=34
for ws in wb.worksheets:
    ws.sheet_properties.tabColor={'طريقة_الاستخدام':'C00000','لوحة_المؤشرات':GOLD,'الإعدادات':'FFC000','إدخال_ف1':'70AD47','إدخال_ف2':'70AD47'}.get(ws.title,'4472C4')
wb.active=0
wb.save(OUT); print(OUT)
