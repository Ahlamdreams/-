import openpyxl, random
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as CL
random.seed(11)
OUT='/home/user/-/output/v37_flexible_mastery_template/قالب_نسب_الإتقان_المرن_v2.xlsx'
F='Arial'; NAVY='1F2A5A'; GOLD='F2B632'
def font(b=False,c='000000',s=11): return Font(name=F,bold=b,color=c,size=s)
thin=Side(style='thin',color='BFC5D2'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
HDR=PatternFill('solid',fgColor=NAVY); INP=PatternFill('solid',fgColor='FFF2CC'); SUB=PatternFill('solid',fgColor='E8ECF7'); AUTO=PatternFill('solid',fgColor='F4F6FB')
CEN=Alignment(horizontal='center',vertical='center',wrap_text=True)
def hdr(ws,r,c,v):
    x=ws.cell(r,c,v); x.font=font(True,'FFFFFF'); x.fill=HDR; x.alignment=CEN; x.border=BOX; return x
def cell(ws,r,c,v,fmt=None,inp=False,b=False,fill=None):
    x=ws.cell(r,c,v); x.font=font(b,'0000FF' if inp else '000000'); x.alignment=CEN; x.border=BOX
    if inp: x.fill=INP
    elif fill: x.fill=fill
    if fmt: x.number_format=fmt
    return x
def title(ws,text,span,sub=None):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=span)
    x=ws.cell(1,1,text); x.font=font(True,'FFFFFF',15); x.fill=HDR; x.alignment=CEN; ws.row_dimensions[1].height=32
    if sub:
        ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=span)
        y=ws.cell(2,1,sub); y.font=font(False,'595959',10); y.alignment=Alignment(horizontal='right',vertical='center',wrap_text=True); ws.row_dimensions[2].height=30
def setup(ws,widths):
    ws.sheet_view.rightToLeft=True
    for i,w in enumerate(widths,1): ws.column_dimensions[CL(i)].width=w
PCT='0%'; DIFF='+0%;-0%;0%'
NG,NC,NS,NT,NR=6,60,30,60,1000   # capacities
wb=openpyxl.Workbook()
# ================= settings =================
S=wb.active; S.title='الإعدادات'; setup(S,[18,3,16,14,12,3,24,3,20,3,22,12,3,12])
title(S,'الإعدادات — أضيفي وعدّلي بحرية في الخلايا الصفراء',14,'أضيفي المراحل والفصول والمواد والمعلمين في الصفوف الفارغة، بلا ترتيب معيّن ولا حدّ لعدد فصول كل مرحلة (حتى ٦٠ فصلًا و٣٠ مادة و٦٠ معلمًا). غيّري الأسماء متى شئتِ؛ كل الأوراق تتحدّث تلقائيًا.')
hdr(S,4,1,'المراحل / الصفوف')
for i in range(NG): cell(S,5+i,1,['الصف الخامس','الصف السادس'][i] if i<2 else None,inp=True)
for j,h in enumerate(['المرحلة','الفصل','عدد الطلبة']): hdr(S,4,3+j,h)
classes=[('الصف الخامس','خامس %d'%i) for i in range(1,8)]+[('الصف السادس','سادس %d'%i) for i in range(1,7)]
sizes={}
for i in range(NC):
    r=5+i
    if i<len(classes):
        g,c=classes[i]; n=random.randint(24,32); sizes[c]=n
        cell(S,r,3,g,inp=True); cell(S,r,4,c,inp=True); cell(S,r,5,n,inp=True)
    else:
        for c in (3,4,5): cell(S,r,c,None,inp=True)
hdr(S,4,7,'المواد')
SUBJ=['التربية الإسلامية','اللغة العربية','الرياضيات','العلوم','الدراسات الاجتماعية','اللغة الإنجليزية','تقنية المعلومات','المهارات الحياتية','الفنون التشكيلية','المهارات الموسيقية','الرياضة المدرسية']
for i in range(NS): cell(S,5+i,7,SUBJ[i] if i<len(SUBJ) else None,inp=True)
hdr(S,4,9,'المعلمون / المعلمات')
TEACH=['معلم %d'%i for i in range(1,23)]
for i in range(NT): cell(S,5+i,9,TEACH[i] if i<len(TEACH) else None,inp=True)
hdr(S,4,11,'سلّم الحكم'); hdr(S,4,12,'من نسبة')
JUD=[('متميز',0.70),('جيد',0.60),('ملائم',0.50),('غير ملائم',0.40),('تحتاج إلى تدخل سريع',0)]
for i,(j,v) in enumerate(JUD): cell(S,5+i,11,j,inp=True); cell(S,5+i,12,v,PCT,inp=True)
hdr(S,4,14,'قائمة التصفية')
cell(S,5,14,'الكل',fill=AUTO)
for i in range(NG): cell(S,6+i,14,f'=IF(A{5+i}="","",A{5+i})',fill=AUTO)
hdr(S,4,16,'قائمة المواد')
cell(S,5,16,'الكل',fill=AUTO)
for i in range(NS): cell(S,6+i,16,f'=IF(G{5+i}="","",G{5+i})',fill=AUTO)
S.column_dimensions['P'].width=20
S['K12']='* الأسماء والأرقام الحالية افتراضية للتوضيح؛ استبدليها ببيانات مدرستك.'; S['K12'].font=font(True,'C00000',10); S['K12'].alignment=Alignment(wrap_text=True)
S.merge_cells('K12:L15')
S.freeze_panes='A5'
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)
SET="'الإعدادات'"
name('Grades',f"{SET}!$A$5:$A${4+NG}"); name('ClassGrade',f"{SET}!$C$5:$C${4+NC}"); name('Classes',f"{SET}!$D$5:$D${4+NC}")
name('ClassSize',f"{SET}!$E$5:$E${4+NC}"); name('Subjects',f"{SET}!$G$5:$G${4+NS}"); name('Teachers',f"{SET}!$I$5:$I${4+NT}")
name('SubjFilter',f"{SET}!$P$5:$P${5+NS}"); name('FilterList',f"{SET}!$N$5:$N${5+NG}")
for i in range(5): name(f'Lab{i+1}',f"{SET}!$K${5+i}")
for i in range(4): name(f'Thr{i+1}',f"{SET}!$L${5+i}")
dvg=DataValidation(type='list',formula1='=Grades',allow_blank=True); S.add_data_validation(dvg); dvg.add(f'C5:C{4+NC}')
dvn=DataValidation(type='whole',operator='between',formula1='1',formula2='60',allow_blank=True,showErrorMessage=True,error='عدد صحيح من 1 إلى 60'); S.add_data_validation(dvn); dvn.add(f'E5:E{4+NC}')
def judge(ref): return f'IF({ref}="","",IF({ref}>=Thr1,Lab1,IF({ref}>=Thr2,Lab2,IF({ref}>=Thr3,Lab3,IF({ref}>=Thr4,Lab4,Lab5)))))'
def trend(ref): return f'IF({ref}="","",IF({ref}>0,"تحسّن ▲",IF({ref}<0,"تراجع ▼","ثبات ●")))'
COL=[('C6EFCE','006100'),('DDEBF7','1F4E78'),('FFF2CC','7F6000'),('FCE4D6','C65911'),('FFC7CE','9C0006')]
def helpers(ws):
    if ws['Z1'].value: return
    for i in range(4): ws[f'Z{1+i}']=f"='الإعدادات'!$L${5+i}"
    for i in range(5): ws[f'Z{5+i}']=f"='الإعدادات'!$K${5+i}"
    for i in range(9): ws[f'Z{1+i}'].font=Font(name=F,color='FFFFFF',size=8)
    ws.column_dimensions['Z'].hidden=True
def colorize(ws,rng,first):
    helpers(ws)
    for i,(bg,fg) in enumerate(COL):
        if i==0: f=f'AND(ISNUMBER({first}),{first}>=$Z$1)'
        elif i<4: f=f'AND(ISNUMBER({first}),{first}>=$Z${i+1},{first}<$Z${i})'
        else: f=f'AND(ISNUMBER({first}),{first}<$Z$4)'
        ws.conditional_formatting.add(rng,FormulaRule(formula=[f],fill=PatternFill('solid',fgColor=bg),font=Font(color=fg,bold=True)))
def colorize_text(ws,rng,first):
    helpers(ws)
    for i,(bg,fg) in enumerate(COL):
        ws.conditional_formatting.add(rng,FormulaRule(formula=[f'AND({first}<>"",{first}=$Z${5+i})'],fill=PatternFill('solid',fgColor=bg),font=Font(color=fg,bold=True)))
def diffcol(ws,rng,first):
    ws.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER({first}),{first}>0)'],font=Font(color='008000',bold=True)))
    ws.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER({first}),{first}<0)'],font=Font(color='C00000',bold=True)))
# ================= input (long table) =================
I=wb.create_sheet('الإدخال'); setup(I,[13,20,14,12,12,14,10,10,18,10,18,10,12])
title(I,'الإدخال — كل صف = مادة واحدة في فصل واحد',13,'اختاري الفصل والمادة والمعلم من القوائم، واكتبي عدد المتقنين في الفصل الأول والثاني. الأعمدة الرمادية تُحسب وحدها. أضيفي صفوفًا حتى 1000 صف. تتلوّن الخلية بالأحمر إن زاد العدد عن عدد طلبة الفصل.')
H=['الفصل','المادة','المعلم/ة','المتقنون ف١','المتقنون ف٢','المرحلة','عدد الطلبة','إتقان ف١','الحكم ف١','إتقان ف٢','الحكم ف٢','الفرق','الاتجاه']
for j,h in enumerate(H): hdr(I,4,1+j,h)
rows=[]
for gi,(g,c) in enumerate(classes):
    for si,s in enumerate(SUBJ):
        n=sizes[c]; p=random.uniform(0.42,0.95); a=int(n*p); b=max(0,min(n,a+random.randint(-3,4)))
        t=TEACH[(si*2+(1 if g=='الصف السادس' else 0))%len(TEACH)]
        rows.append((c,s,t,a,b))
for i in range(NR):
    r=5+i
    v=rows[i] if i<len(rows) else (None,)*5
    for j in range(5): cell(I,r,1+j,v[j],inp=True)
    cell(I,r,6,f'=IF(A{r}="","",IFERROR(INDEX(ClassGrade,MATCH(A{r},Classes,0)),"؟"))',fill=AUTO)
    cell(I,r,7,f'=IF(A{r}="","",IFERROR(INDEX(ClassSize,MATCH(A{r},Classes,0)),""))',fill=AUTO)
    cell(I,r,8,f'=IF(OR(D{r}="",N(G{r})=0),"",D{r}/G{r})',PCT,fill=AUTO); cell(I,r,9,'='+judge(f'H{r}'),fill=AUTO)
    cell(I,r,10,f'=IF(OR(E{r}="",N(G{r})=0),"",E{r}/G{r})',PCT,fill=AUTO); cell(I,r,11,'='+judge(f'J{r}'),fill=AUTO)
    cell(I,r,12,f'=IF(OR(H{r}="",J{r}=""),"",J{r}-H{r})',DIFF,fill=AUTO); cell(I,r,13,'='+trend(f'L{r}'),fill=AUTO)
LR=4+NR
for rng,src in ((f'A5:A{LR}','=Classes'),(f'B5:B{LR}','=Subjects'),(f'C5:C{LR}','=Teachers')):
    dv=DataValidation(type='list',formula1=src,allow_blank=True); I.add_data_validation(dv); dv.add(rng)
dvw=DataValidation(type='whole',operator='between',formula1='0',formula2='60',allow_blank=True,showErrorMessage=True,error='عدد صحيح'); I.add_data_validation(dvw); dvw.add(f'D5:E{LR}')
for col in 'DE':
    I.conditional_formatting.add(f'{col}5:{col}{LR}',FormulaRule(formula=[f'AND(ISNUMBER({col}5),ISNUMBER($G5),{col}5>$G5)'],fill=PatternFill('solid',fgColor='FF7C80'),font=Font(color='9C0006',bold=True)))
I.conditional_formatting.add(f'F5:F{LR}',FormulaRule(formula=['F5="؟"'],fill=PatternFill('solid',fgColor='FF7C80')))
I.freeze_panes='A5'; I.auto_filter.ref=f'A4:M{LR}'
INP_="'الإدخال'"; RA=f"{INP_}!$A$5:$A${LR}"; RB=f"{INP_}!$B$5:$B${LR}"; RC=f"{INP_}!$C$5:$C${LR}"; RD=f"{INP_}!$D$5:$D${LR}"; RE=f"{INP_}!$E$5:$E${LR}"; RF=f"{INP_}!$F$5:$F${LR}"; RG=f"{INP_}!$G$5:$G${LR}"
def mastery(keyrange,key,sem,extra=''):
    num=RD if sem==1 else RE
    return f'IFERROR(SUMIFS({num},{keyrange},{key}{extra})/SUMIFS({RG},{keyrange},{key},{num},"<>"{extra}),"")'
# ================= aggregate sheets =================
def agg_sheet(title_,label,src_range_col,n,keyrange,extra_cols):
    W=wb.create_sheet(title_); 
    heads=[label]+[h for h,_ in extra_cols]+['إتقان ف١','الحكم ف١','إتقان ف٢','الحكم ف٢','الفرق','الاتجاه','الترتيب (ف٢)','مساعد']
    setup(W,[18]+[13]*len(extra_cols)+[11,18,11,18,10,12,11,6])
    title(W,f'نسب الإتقان على مستوى {label}',len(heads),'تُحسب تلقائيًا من ورقة الإدخال: مجموع المتقنين ÷ مجموع الطلبة في الصفوف المُدخلة. لا تعدّلي هذه الورقة.')
    for j,h in enumerate(heads): hdr(W,4,1+j,h)
    k=len(extra_cols); cE=CL(2+k); cG=CL(4+k); cI=CL(6+k); cK=CL(8+k); last=4+n
    for i in range(n):
        r=5+i; cell(W,r,1,f'=IF({src_range_col}{5+i}="","",{src_range_col}{5+i})',b=True,fill=SUB)
        for j,(_,f) in enumerate(extra_cols): cell(W,r,2+j,f.format(r=r))
        cell(W,r,2+k,f'=IF(A{r}="","",{mastery(keyrange,f"A{r}",1)})',PCT); cell(W,r,3+k,'='+judge(f'{cE}{r}'))
        cell(W,r,4+k,f'=IF(A{r}="","",{mastery(keyrange,f"A{r}",2)})',PCT); cell(W,r,5+k,'='+judge(f'{cG}{r}'))
        cell(W,r,6+k,f'=IF(OR({cE}{r}="",{cG}{r}=""),"",{cG}{r}-{cE}{r})',DIFF); cell(W,r,7+k,'='+trend(f'{cI}{r}'))
        cell(W,r,8+k,f'=IF({cG}{r}="","",RANK({cG}{r},${cG}$5:${cG}${last}))')
        x=cell(W,r,9+k,f'=IF({cG}{r}="","",{cG}{r}-ROW()/10000000)'); x.font=font(False,'BFBFBF',8)
    W.freeze_panes='B5'
    return W,cE,cG,cI,CL(9+k),last
CLS_S,clsE,clsG,clsI,clsH,clsL=agg_sheet('حسب_الفصل','الفصل',f"{SET}!D",NC,RA,
    [('المرحلة',f'=IF(A{{r}}="","",INDEX(ClassGrade,MATCH(A{{r}},Classes,0)))'),('عدد الطلبة',f'=IF(A{{r}}="","",INDEX(ClassSize,MATCH(A{{r}},Classes,0)))'),('مواد مُدخلة',f'=IF(A{{r}}="","",COUNTIFS({RA},A{{r}},{RD},"<>"))')])
SUB_S,subE,subG,subI,subH,subL=agg_sheet('حسب_المادة','المادة',f"{SET}!G",NS,RB,[('فصول مُدخلة',f'=IF(A{{r}}="","",COUNTIFS({RB},A{{r}},{RD},"<>"))')])
GR_S,grE,grG,grI,grH,grL=agg_sheet('حسب_الصف','الصف',f"{SET}!A",NG,RF,[('عدد الفصول',f'=IF(A{{r}}="","",COUNTIF(ClassGrade,A{{r}}))'),('عدد الطلبة',f'=IF(A{{r}}="","",SUMIF(ClassGrade,A{{r}},ClassSize))')])
TE_S,teE,teG,teI,teH,teL=agg_sheet('حسب_المعلم','المعلم/ة',f"{SET}!I",NT,RC,[('صفوف مُسندة',f'=IF(A{{r}}="","",COUNTIF({RC},A{{r}}))')])
# ================= subject report (copyable) =================
R=wb.create_sheet('تقرير_مادة'); setup(R,[16,14,14,11,11,11,18,11,11,18,10,12])
title(R,'تقرير مادة — اختاري المادة والمرحلة من القائمتين',12,'لمادة أخرى: انقري بالزر الأيمن على اسم الورقة ← نقل أو نسخ ← إنشاء نسخة، ثم اختاري مادة ثانية. كل نسخة تعمل وحدها.')
R['A3']='المادة:'; R['A3'].font=font(True,NAVY,13)
c=R['B3']; c.value=SUBJ[2]; c.fill=INP; c.font=font(True,'0000FF',13); c.border=BOX; R.merge_cells('B3:C3')
R['D3']='المرحلة:'; R['D3'].font=font(True,NAVY,13)
c=R['E3']; c.value='الكل'; c.fill=INP; c.font=font(True,'0000FF',13); c.border=BOX; R.merge_cells('E3:F3')
dv=DataValidation(type='list',formula1='=Subjects'); R.add_data_validation(dv); dv.add('B3')
dv=DataValidation(type='list',formula1='=FilterList'); R.add_data_validation(dv); dv.add('E3')
EX=f'IF($E$3="الكل","*",$E$3)'
R['G3']='إتقان المادة ف١:'; R['G3'].font=font(True,NAVY,12)
c=R['H3']; c.value=f'=IFERROR(SUMIFS({RD},{RB},$B$3,{RF},{EX})/SUMIFS({RG},{RB},$B$3,{RF},{EX},{RD},"<>"),"")'; c.number_format=PCT; c.font=font(True,NAVY,13); c.border=BOX
R['J3']='إتقان المادة ف٢:'; R['J3'].font=font(True,NAVY,12)
c=R['K3']; c.value=f'=IFERROR(SUMIFS({RE},{RB},$B$3,{RF},{EX})/SUMIFS({RG},{RB},$B$3,{RF},{EX},{RE},"<>"),"")'; c.number_format=PCT; c.font=font(True,NAVY,13); c.border=BOX
for j,h in enumerate(['الفصل','المرحلة','المعلم/ة','عدد الطلبة','المتقنون ف١','إتقان ف١','الحكم ف١','المتقنون ف٢','إتقان ف٢','الحكم ف٢','الفرق','الاتجاه']): hdr(R,5,1+j,h)
for i in range(NC):
    r=6+i; s=5+i
    cell(R,r,1,f'=IF({SET}!D{s}="","",IF(OR($E$3="الكل",{SET}!C{s}=$E$3),IF(COUNTIFS({RA},{SET}!D{s},{RB},$B$3)>0,{SET}!D{s},""),""))',b=True,fill=SUB)
    cell(R,r,2,f'=IF(A{r}="","",{SET}!C{s})')
    cell(R,r,3,f'=IF(A{r}="","",IFERROR(INDEX({RC},MATCH(1,INDEX(({RA}=A{r})*({RB}=$B$3),0),0)),""))')
    cell(R,r,4,f'=IF(A{r}="","",{SET}!E{s})')
    cell(R,r,5,f'=IF(A{r}="","",SUMIFS({RD},{RA},A{r},{RB},$B$3))'); cell(R,r,6,f'=IF(OR(A{r}="",N(D{r})=0),"",E{r}/D{r})',PCT); cell(R,r,7,'='+judge(f'F{r}'))
    cell(R,r,8,f'=IF(A{r}="","",SUMIFS({RE},{RA},A{r},{RB},$B$3))'); cell(R,r,9,f'=IF(OR(A{r}="",N(D{r})=0),"",H{r}/D{r})',PCT); cell(R,r,10,'='+judge(f'I{r}'))
    cell(R,r,11,f'=IF(OR(F{r}="",I{r}=""),"",I{r}-F{r})',DIFF); cell(R,r,12,'='+trend(f'K{r}'))
R.freeze_panes='A6'
# ================= dashboard =================
D=wb.create_sheet('لوحة_المؤشرات',0); setup(D,[6,16,11,11,10,3,6,20,11,11,10])
title(D,'لوحة مؤشرات نسب الإتقان',11)
tot1=f'IFERROR(SUM({RD})/SUMIFS({RG},{RD},"<>"),"")'; tot2=f'IFERROR(SUM({RE})/SUMIFS({RG},{RE},"<>"),"")'
KP=[('إتقان المدرسة ف١','='+tot1,PCT),('إتقان المدرسة ف٢','='+tot2,PCT),('التغير',f'=IF(OR(C4="",E4=""),"",E4-C4)',DIFF),('عدد الفصول','=COUNTIF(Classes,"?*")','0'),('عدد الطلبة','=SUM(ClassSize)','0')]
cols=[2,4,6,8,10]
for (lab,f,fmt),c in zip(KP,[2,4,6,8,10]):
    pass
# place KPIs in pairs of merged cells: B:C, D:E, F:G?  use explicit spans
spans=[(2,3),(4,5),(7,8),(9,9),(10,11)]
for (lab,f,fmt),(a,b) in zip(KP,spans):
    if b>a: D.merge_cells(start_row=3,start_column=a,end_row=3,end_column=b); D.merge_cells(start_row=4,start_column=a,end_row=4,end_column=b)
    x=D.cell(3,a,lab); x.font=font(True,'FFFFFF'); x.fill=HDR; x.alignment=CEN
    y=D.cell(4,a,f); y.font=Font(name=F,bold=True,size=20,color=NAVY); y.alignment=CEN; y.number_format=fmt; y.fill=AUTO
D['G4'].value='=IF(OR(B4="",D4=""),"",D4-B4)'  # change (B4=f1, D4=f2)
D['G3'].value='التغير'
D.row_dimensions[4].height=42
for col,ref,lab in (('B','B4','حكم المدرسة (ف١): '),('H','D4','حكم المدرسة (ف٢): ')):
    D[f'{col}6']=f'=IF({ref}="","","{lab}"&{judge(ref)})'; D[f'{col}6'].font=font(True,NAVY,13)
for j,h in enumerate(['الصف','حكم ف١','حكم ف٢','الاتجاه']): hdr(D,11,8+j,h)
for i in range(NG):
    r=12+i; s=5+i
    cell(D,r,8,f"='حسب_الصف'!A{s}",b=True,fill=SUB); cell(D,r,9,f"='حسب_الصف'!{CL(openpyxl.utils.column_index_from_string(grE)+1)}{s}")
    cell(D,r,10,f"='حسب_الصف'!{CL(openpyxl.utils.column_index_from_string(grG)+1)}{s}"); cell(D,r,11,f"='حسب_الصف'!{CL(openpyxl.utils.column_index_from_string(grI)+1)}{s}")
# best / lowest
BL=[('أعلى فصل (ف٢)',f"'حسب_الفصل'",clsH,'MAX'),('أدنى فصل (ف٢)',f"'حسب_الفصل'",clsH,'MIN'),('أعلى مادة (ف٢)',f"'حسب_المادة'",subH,'MAX'),('أدنى مادة (ف٢)',f"'حسب_المادة'",subH,'MIN')]
for j,(lab,sh,hc,fn) in enumerate(BL):
    a=2+j*2 if j<2 else 7+(j-2)*2
    a=[2,4,8,10][j]
    D.merge_cells(start_row=8,start_column=a,end_row=8,end_column=a+1); D.merge_cells(start_row=9,start_column=a,end_row=9,end_column=a+1)
    x=D.cell(8,a,lab); x.font=font(True,'FFFFFF'); x.fill=PatternFill('solid',fgColor='2F7D4F' if fn=='MAX' else 'B23A3A'); x.alignment=CEN
    last=clsL if 'فصل' in lab else subL
    y=D.cell(9,a,f'=IFERROR(INDEX({sh}!$A$5:$A${last},MATCH({fn}({sh}!${hc}$5:${hc}${last}),{sh}!${hc}$5:${hc}${last},0)),"")'); y.font=font(True,NAVY,13); y.alignment=CEN; y.fill=AUTO
# grade table
for j,h in enumerate(['الصف','إتقان ف١','إتقان ف٢','الفرق']): hdr(D,11,2+j,h)
for i in range(NG):
    r=12+i; s=5+i
    cell(D,r,2,f"='حسب_الصف'!A{s}",b=True,fill=SUB); cell(D,r,3,f"='حسب_الصف'!{grE}{s}",PCT); cell(D,r,4,f"='حسب_الصف'!{grG}{s}",PCT); cell(D,r,5,f"='حسب_الصف'!{grI}{s}",DIFF)
# ranked tables
def ranked(start_col,label,sh,last,hcol,ecol,gcol,n=15,top=20):
    for j,h in enumerate(['#',label,'إتقان ف١','إتقان ف٢']): hdr(D,top,start_col+j,h)
    for k in range(n):
        r=top+1+k; sc=f'LARGE({sh}!${hcol}$5:${hcol}${last},{k+1})'
        cell(D,r,start_col,k+1,fill=SUB)
        cell(D,r,start_col+1,f'=IFERROR(INDEX({sh}!$A$5:$A${last},MATCH({sc},{sh}!${hcol}$5:${hcol}${last},0)),"")',b=True)
        cell(D,r,start_col+2,f'=IFERROR(INDEX({sh}!${ecol}$5:${ecol}${last},MATCH({sc},{sh}!${hcol}$5:${hcol}${last},0)),"")',PCT)
        cell(D,r,start_col+3,f'=IFERROR(INDEX({sh}!${gcol}$5:${gcol}${last},MATCH({sc},{sh}!${hcol}$5:${hcol}${last},0)),"")',PCT)
    return top,top+n
D.cell(19,1,'ترتيب الفصول (أعلى ١٥ في ف٢)').font=font(True,NAVY,12); D.cell(19,7,'ترتيب المواد (ف٢)').font=font(True,NAVY,12)
t0,t1=ranked(1,'الفصل',"'حسب_الفصل'",clsL,clsH,clsE,clsG)
ranked(7,'المادة',"'حسب_المادة'",subL,subH,subE,subG)
def chart(t,cat_col,c1,anchor,w):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1
    ch.add_data(Reference(D,min_col=c1,max_col=c1+1,min_row=20,max_row=35),titles_from_data=True); ch.set_categories(Reference(D,min_col=cat_col,min_row=21,max_row=35))
    ch.width=w; ch.height=8.5; ch.roundedCorners=False; ch.legend.overlay=False; ch.legend.position='b'; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
    D.add_chart(ch,anchor)
chart('ترتيب الفصول: ف١ مقابل ف٢',2,3,'A38',13); chart('ترتيب المواد: ف١ مقابل ف٢',8,9,'G38',14)
# ================= subject x grade =================
M=wb.create_sheet('المادة_حسب_الصف'); setup(M,[22]+[11,17]*NG+[3,11,17])
title(M,'نسبة الإتقان والحكم: كل مادة في كل صف + الحكم العام للمادة + المدرسة',2+2*NG+3,'كل مادة في كل صف مع حكمها، ثم الحكم العام للمادة على مستوى المدرسة، وفي آخر صف حكم المدرسة لجميع المواد. الجدول الأول للفصل الدراسي الأول والثاني للفصل الدراسي الثاني.')
MB=[]
def mblock(top,sem,label):
    num=RD if sem==1 else RE
    M.merge_cells(start_row=top,start_column=1,end_row=top,end_column=1+2*NG+3)
    x=M.cell(top,1,label); x.font=font(True,'FFFFFF',14); x.fill=PatternFill('solid',fgColor='C00000' if sem==1 else '2F7D4F'); x.alignment=CEN
    hdr(M,top+1,1,'المادة'); hdr(M,top+2,1,'')
    for g in range(NG):
        c=2+2*g; M.merge_cells(start_row=top+1,start_column=c,end_row=top+1,end_column=c+1)
        hdr(M,top+1,c,f"=IF('الإعدادات'!A{5+g}=\"\",\"\",'الإعدادات'!A{5+g})"); hdr(M,top+2,c,'النسبة'); hdr(M,top+2,c+1,'الحكم')
    cA=2+2*NG+1; M.merge_cells(start_row=top+1,start_column=cA,end_row=top+1,end_column=cA+1)
    hdr(M,top+1,cA,'المادة (عام)'); hdr(M,top+2,cA,'النسبة'); hdr(M,top+2,cA+1,'الحكم')
    first=top+3
    for i in range(NS+1):
        r=first+i; last=(i==NS)
        if last: cell(M,r,1,'المدرسة (جميع المواد)',b=True,fill=PatternFill('solid',fgColor='FFE699'))
        else: cell(M,r,1,f"=IF('الإعدادات'!G{5+i}=\"\",\"\",'الإعدادات'!G{5+i})",b=True,fill=SUB)
        for g in range(NG):
            c=2+2*g; gref=f"'الإعدادات'!$A${5+g}"; pc=CL(c)
            if last: f=f'=IF({gref}="","",IFERROR(SUMIFS({num},{RF},{gref})/SUMIFS({RG},{RF},{gref},{num},"<>"),""))'
            else: f=f'=IF(OR($A{r}="",{gref}=""),"",IFERROR(SUMIFS({num},{RB},$A{r},{RF},{gref})/SUMIFS({RG},{RB},$A{r},{RF},{gref},{num},"<>"),""))'
            cell(M,r,c,f,PCT,b=last); cell(M,r,c+1,'='+judge(f'{pc}{r}'),b=last)
        pc=CL(cA)
        if last: f=f'=IFERROR(SUM({num})/SUMIFS({RG},{num},"<>"),"")'
        else: f=f'=IF($A{r}="","",IFERROR(SUMIFS({num},{RB},$A{r})/SUMIFS({RG},{RB},$A{r},{num},"<>"),""))'
        cell(M,r,cA,f,PCT,b=True); cell(M,r,cA+1,'='+judge(f'{pc}{r}'),b=True)
    lastr=first+NS
    for g in range(NG+1):
        c=2+2*g if g<NG else cA
        colorize(M,f'{CL(c)}{first}:{CL(c)}{lastr}',f'{CL(c)}{first}'); colorize_text(M,f'{CL(c+1)}{first}:{CL(c+1)}{lastr}',f'{CL(c+1)}{first}')
    MB.append((first,lastr))
    return lastr
e1=mblock(4,1,'الفصل الدراسي الأول')
e2=mblock(e1+3,2,'الفصل الدراسي الثاني')
def yblock(top):
    M.merge_cells(start_row=top,start_column=1,end_row=top,end_column=1+2*NG+3)
    x=M.cell(top,1,'الحكم العام للعام الدراسي (متوسط الفصلين)'); x.font=font(True,'FFFFFF',14); x.fill=PatternFill('solid',fgColor=NAVY); x.alignment=CEN
    hdr(M,top+1,1,'المادة'); hdr(M,top+2,1,'')
    for g in range(NG):
        c=2+2*g; M.merge_cells(start_row=top+1,start_column=c,end_row=top+1,end_column=c+1)
        hdr(M,top+1,c,f"=IF('الإعدادات'!A{5+g}=\"\",\"\",'الإعدادات'!A{5+g})"); hdr(M,top+2,c,'النسبة'); hdr(M,top+2,c+1,'الحكم')
    cA=2+2*NG+1; M.merge_cells(start_row=top+1,start_column=cA,end_row=top+1,end_column=cA+1)
    hdr(M,top+1,cA,'المادة (عام)'); hdr(M,top+2,cA,'النسبة'); hdr(M,top+2,cA+1,'الحكم')
    first=top+3; (f1,_),(f2,_)=MB
    for i in range(NS+1):
        r=first+i; last=(i==NS)
        if last: cell(M,r,1,'المدرسة (جميع المواد)',b=True,fill=PatternFill('solid',fgColor='FFE699'))
        else: cell(M,r,1,f'=A{f1+i}',b=True,fill=SUB)
        for c in [2+2*g for g in range(NG)]+[cA]:
            pc=CL(c)
            cell(M,r,c,f'=IF($A{r}="","",IFERROR(AVERAGE({pc}{f1+i},{pc}{f2+i}),""))',PCT,b=last or c==cA); cell(M,r,c+1,'='+judge(f'{pc}{r}'),b=last or c==cA)
    lastr=first+NS
    for c in [2+2*g for g in range(NG)]+[cA]:
        colorize(M,f'{CL(c)}{first}:{CL(c)}{lastr}',f'{CL(c)}{first}'); colorize_text(M,f'{CL(c+1)}{first}:{CL(c+1)}{lastr}',f'{CL(c+1)}{first}')
    return lastr
YL=yblock(e2+3)
M.freeze_panes='B7'

# ================= interactive dashboard =================
X=wb.create_sheet('لوحة_تفاعلية'); setup(X,[2,24]+[9,15]*NG+[10,16])
LASTC=2+2*NG+2
title(X,'لوحة مؤشرات تفاعلية: اختاري الفصل الدراسي والمرحلة والمادة من الخلايا الصفراء',LASTC)
MSH="'المادة_حسب_الصف'"
f1r,f2r,f3r=MB[0][0],MB[1][0],YL-NS
def sel(cellref,lab,val,dv):
    c0=openpyxl.utils.cell.coordinate_from_string(cellref)
    X.cell(3,openpyxl.utils.column_index_from_string(c0[0])-1 if False else 0+1,None)
X['B3']='الفصل الدراسي:'; X['B3'].font=font(True,NAVY,13); X['B3'].alignment=CEN
X.merge_cells('C3:E3'); X['C3']='العام (متوسط الفصلين)'
X['F3']='المرحلة:'; X['F3'].font=font(True,NAVY,13); X['F3'].alignment=CEN
X.merge_cells('G3:H3'); X['G3']='الكل'
X['I3']='المادة:'; X['I3'].font=font(True,NAVY,13); X['I3'].alignment=CEN
X.merge_cells('J3:L3'); X['J3']='الكل'
for c in ('C3','G3','J3'):
    X[c].fill=INP; X[c].font=font(True,'0000FF',14); X[c].alignment=CEN; X[c].border=BOX
X.row_dimensions[3].height=34
dv=DataValidation(type='list',formula1='"الفصل الأول,الفصل الثاني,العام (متوسط الفصلين)"'); X.add_data_validation(dv); dv.add('C3')
dv=DataValidation(type='list',formula1='=FilterList'); X.add_data_validation(dv); dv.add('G3')
dv=DataValidation(type='list',formula1='=SubjFilter'); X.add_data_validation(dv); dv.add('J3')
# hidden helpers in columns T..Y
X['T1']='=IF($C$3="الفصل الأول",1,IF($C$3="الفصل الثاني",2,3))'
X['T2']='=IF($G$3="الكل","*",$G$3)'; X['T3']='=IF($J$3="الكل","*",$J$3)'
X['T4']=f'=IFERROR(SUMIFS({RD},{RF},$T$2,{RB},$T$3)/SUMIFS({RG},{RF},$T$2,{RB},$T$3,{RD},"<>"),"")'
X['T5']=f'=IFERROR(SUMIFS({RE},{RF},$T$2,{RB},$T$3)/SUMIFS({RG},{RF},$T$2,{RB},$T$3,{RE},"<>"),"")'
X['T6']='=CHOOSE($T$1,T4,T5,IFERROR(AVERAGE(T4,T5),""))'
# KPI cards row 5-6
KP=[('B','C','الإتقان (حسب الاختيار)','=T6',PCT),('D','E','الحكم','='+judge('T6'),None),('F','G','إتقان ف١','=T4',PCT),('H','I','إتقان ف٢','=T5',PCT),('J','K','التغير (ف٢ - ف١)','=IF(OR(T4="",T5=""),"",T5-T4)',DIFF)]
for a,b,lab,f,fmt in KP:
    X.merge_cells(f'{a}5:{b}5'); X.merge_cells(f'{a}6:{b}6')
    x=X[f'{a}5']; x.value=lab; x.font=font(True,'FFFFFF'); x.fill=HDR; x.alignment=CEN
    y=X[f'{a}6']; y.value=f; y.font=Font(name=F,bold=True,size=20,color=NAVY); y.alignment=CEN; y.fill=AUTO
    if fmt: y.number_format=fmt
X.row_dimensions[6].height=42
X.merge_cells('B7:K7'); X['B7']='="المرحلة: "&$G$3&"   |   المادة: "&$J$3&"   |   "&$C$3'; X['B7'].font=font(True,'595959',11); X['B7'].alignment=CEN
# subject x grade table
X.merge_cells(start_row=9,start_column=2,end_row=9,end_column=LASTC)
x=X.cell(9,2,'="الحكم لكل مادة في كل صف + الحكم العام  —  "&$C$3'); x.font=font(True,'FFFFFF',13); x.fill=PatternFill('solid',fgColor='C00000'); x.alignment=CEN
hdr(X,10,2,'المادة'); hdr(X,11,2,'')
for g in range(NG+1):
    c=3+2*g; X.merge_cells(start_row=10,start_column=c,end_row=10,end_column=c+1)
    hdr(X,10,c,f"=IF('الإعدادات'!A{5+g}=\"\",\"\",'الإعدادات'!A{5+g})" if g<NG else 'المادة (عام)'); hdr(X,11,c,'النسبة'); hdr(X,11,c+1,'الحكم')
for i in range(NS+1):
    r=12+i; last=(i==NS)
    if last: cell(X,r,2,'المدرسة (جميع المواد)',b=True,fill=PatternFill('solid',fgColor='FFE699'))
    else: cell(X,r,2,f'={MSH}!A{f1r+i}',b=True,fill=SUB)
    for g in range(NG+1):
        c=3+2*g; src=CL(2+2*g) if g<NG else CL(2+2*NG+1)
        cell(X,r,c,f'=IF($B{r}="","",CHOOSE($T$1,{MSH}!{src}{f1r+i},{MSH}!{src}{f2r+i},{MSH}!{src}{f3r+i}))',PCT,b=last or g==NG)
        cell(X,r,c+1,'='+judge(f'{CL(c)}{r}'),b=last or g==NG)
SL=12+NS
for g in range(NG+1):
    c=3+2*g; colorize(X,f'{CL(c)}12:{CL(c)}{SL}',f'{CL(c)}12'); colorize_text(X,f'{CL(c+1)}12:{CL(c+1)}{SL}',f'{CL(c+1)}12')
X.conditional_formatting.add(f'B12:B{SL}',FormulaRule(formula=['AND($J$3<>"الكل",$B12=$J$3)'],fill=PatternFill('solid',fgColor='F2B632'),font=Font(bold=True,color='000000')))
# class ranking
CR=SL+3
X.merge_cells(start_row=CR,start_column=2,end_row=CR,end_column=6)
x=X.cell(CR,2,'="ترتيب الفصول  —  المرحلة: "&$G$3&"  |  المادة: "&$J$3'); x.font=font(True,'FFFFFF',12); x.fill=PatternFill('solid',fgColor='2F7D4F'); x.alignment=CEN
for j,h in enumerate(['الفصل','الإتقان','الحكم','الترتيب']): hdr(X,CR+1,2+j,h)
H0=CR+2
for i in range(NC):
    r=5+i; s=5+i
    X[f'V{r}']=f"='الإعدادات'!D{s}"; X[f'W{r}']=f"='الإعدادات'!C{s}"
    ex=f'OR(V{r}="",AND($G$3<>"الكل",W{r}<>$G$3))'
    X[f'X{r}']=f'=IF({ex},"",IFERROR(SUMIFS({RD},{RA},V{r},{RB},$T$3)/SUMIFS({RG},{RA},V{r},{RB},$T$3,{RD},"<>"),""))'
    X[f'Y{r}']=f'=IF({ex},"",IFERROR(SUMIFS({RE},{RA},V{r},{RB},$T$3)/SUMIFS({RG},{RA},V{r},{RB},$T$3,{RE},"<>"),""))'
    X[f'U{r}']=f'=IF({ex},"",CHOOSE($T$1,X{r},Y{r},IFERROR(AVERAGE(X{r},Y{r}),"")))'
    X[f'S{r}']=f'=IF(ISNUMBER(U{r}),U{r}-ROW()/10000000,"")'
NR_=30
for k in range(NR_):
    r=H0+k; key=f'LARGE($S$5:$S${4+NC},{k+1})'
    cell(X,r,2,f'=IFERROR(INDEX($V$5:$V${4+NC},MATCH({key},$S$5:$S${4+NC},0)),"")',b=True,fill=SUB)
    cell(X,r,3,f'=IFERROR(INDEX($U$5:$U${4+NC},MATCH({key},$S$5:$S${4+NC},0)),"")',PCT)
    cell(X,r,4,'='+judge(f'C{r}')); cell(X,r,5,f'=IF(B{r}="","",{k+1})')
colorize(X,f'C{H0}:C{H0+NR_-1}',f'C{H0}'); colorize_text(X,f'D{H0}:D{H0+NR_-1}',f'D{H0}'); colorize(X,'B6:C6','$T$6'); colorize(X,'D6:E6','$T$6'); colorize(X,'F6:G6','$T$4'); colorize(X,'H6:I6','$T$5'); diffcol(X,'J6:K6','$J$6')
for col in 'STUVWXY': X.column_dimensions[col].hidden=True
for c in ('T1','T2','T3','T4','T5','T6'): X[c].font=Font(name=F,color='FFFFFF',size=8)
def xchart(t,cat,val,r0,r1,anchor,w,h=9):
    ch=BarChart(); ch.type='col'; ch.title=t; ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1
    ch.add_data(Reference(X,min_col=val,min_row=r0-1,max_row=r1),titles_from_data=True); ch.set_categories(Reference(X,min_col=cat,min_row=r0,max_row=r1))
    ch.width=w; ch.height=h; ch.roundedCorners=False; ch.legend=None; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
    X.add_chart(ch,anchor)
xchart('ترتيب الفصول حسب الاختيار',2,3,H0,H0+19,f'G{CR}',20,10)
X.cell(11,2+2*NG+2).value='الحكم'  # keep header
xchart('الإتقان العام لكل مادة',2,3+2*NG,12,11+NS,f'B{H0+NR_+2}',30,9)
X.freeze_panes='C12' if False else None
# ================= prompts sheet =================
P=wb.create_sheet('أفكار_وطلبات'); setup(P,[24,110])
title(P,'طلبات جاهزة للذكاء الاصطناعي — صمّم القالب، والبيانات تبقى على جهازك',2,'قاعدة ذهبية: ابدأ بدور واضح، ثم المطلوب، ثم الشكل، ثم «استخدم بيانات تجريبية فقط واشرح الدوال». لا ترسل أي بيانات حقيقية للطلبة.')
PR=[('قالب نسب الإتقان','أنت محلل بيانات تعليمية وخبير في Excel. صمّم لي قالبًا مرنًا لمتابعة نسب الإتقان: ورقة إعدادات أضيف فيها ما أشاء من المراحل والفصول والمواد والمعلمين، وورقة إدخال كل صف فيها (فصل، مادة، معلم، عدد المتقنين ف1 وف2)، وأوراق تحسب الإتقان بالدوال على مستوى الفصل والصف والمادة والمعلم مع سلّم حكم ملوّن ومقارنة بين الفصلين ولوحة مؤشرات. استخدم بيانات تجريبية فقط واشرح الدوال.'),
 ('تحليل المفردات','أنت خبير قياس وتقويم تربوي. صمّم قالب Excel لتحليل مفردات اختبار: أدخل فيه رموز الطلبة وإجاباتهم ومفتاح الإجابة، فيحسب معامل الصعوبة والتمييز لكل سؤال، ويلوّن الأسئلة الضعيفة، ويربط كل سؤال بمهارته ليعطي نسبة إتقان كل مهارة. بيانات تجريبية فقط.'),
 ('متابعة الحضور والغياب','أنت مستشار إداري مدرسي. صمّم قالب Excel لمتابعة الحضور اليومي لكل فصل، يحسب نسبة الحضور لكل طالب (بالرمز) ولكل فصل وشهر، ويلوّن من تجاوز حد الغياب، مع لوحة مؤشرات شهرية.'),
 ('خطط العلاج والإثراء','أنت مشرف تربوي متخصص في التعلم العلاجي. صمّم قالب Excel يصنّف الطلبة (بالرمز) حسب مستوى الإتقان إلى ثلاث مجموعات، ويقترح لكل مجموعة نوع الدعم، ويتابع تقدّمهم عبر ثلاث قياسات، مع رسم يوضح التحسن.'),
 ('الزيارات الإشرافية','أنت قائد مدرسي خبير في الجودة. صمّم قالب Excel لتوثيق الزيارات الصفية: مؤشرات الأداء، الدرجة لكل مؤشر، متوسط كل معلم ومجال، نقاط القوة والأولويات تلقائيًا، ولوحة مؤشرات للمدرسة.'),
 ('استبيان رضا','أنت محلل بيانات. صمّم قالب Excel أصب فيه نتائج استبيان (مقياس ليكرت)، فيحسب المتوسط والنسبة لكل عبارة ومحور، ويرتّب العبارات من الأعلى للأدنى، ويرسم النتائج.'),
 ('الخطة التشغيلية','أنت خبير تخطيط استراتيجي في المدارس. صمّم قالب Excel لمتابعة تنفيذ الخطة: الأهداف، المبادرات، المسؤول، نسبة الإنجاز، الحالة الملوّنة (متأخر/في الموعد/منجز)، ولوحة إنجاز عامة.')]
hdr(P,4,1,'الفكرة'); hdr(P,4,2,'الطلب (انسخه كما هو)')
for i,(a,b) in enumerate(PR):
    x=P.cell(5+i,1,a); x.font=font(True,NAVY,12); x.alignment=CEN; x.fill=SUB; x.border=BOX
    y=P.cell(5+i,2,b); y.font=font(False,'000000',11); y.alignment=Alignment(wrap_text=True,horizontal='right',vertical='center'); y.border=BOX
    P.row_dimensions[5+i].height=78
P.cell(13,2,'هذه مجرد أفكار… وهناك غيرها الكثير. أي متابعة تكررها يمكن تحويلها إلى قالب Excel يعمل على جهازك، وبياناتك محفوظة.').font=font(True,'C00000',12)
# ================= colours =================
for c in 'HJ': colorize(I,f'{c}5:{c}{LR}',f'{c}5')
for c in 'IK': colorize_text(I,f'{c}5:{c}{LR}',f'{c}5')
diffcol(I,f'L5:L{LR}','L5')
for W,e,g,i_,last in ((CLS_S,clsE,clsG,clsI,clsL),(SUB_S,subE,subG,subI,subL),(GR_S,grE,grG,grI,grL),(TE_S,teE,teG,teI,teL)):
    for c in (e,g): colorize(W,f'{c}5:{c}{last}',f'{c}5')
    for c in (CL(openpyxl.utils.column_index_from_string(e)+1),CL(openpyxl.utils.column_index_from_string(g)+1)): colorize_text(W,f'{c}5:{c}{last}',f'{c}5')
    diffcol(W,f'{i_}5:{i_}{last}',f'{i_}5')
for c in 'FI': colorize(R,f'{c}6:{c}{5+NC}',f'{c}6')
for c in 'GJ': colorize_text(R,f'{c}6:{c}{5+NC}',f'{c}6')
diffcol(R,f'K6:K{5+NC}','K6')
colorize(D,'C12:D17','C12'); diffcol(D,'E12:E17','E12'); colorize_text(D,'I12:J17','I12'); colorize(D,'B4:E4','B4'); D.merge_cells('B6:F6'); D.merge_cells('H6:K6'); colorize(D,'B6:F6','$B$4'); colorize(D,'H6:K6','$D$4'); colorize(D,'C21:D35','C21'); colorize(D,'I21:J35','I21')
# ================= how-to =================
Hs=wb.create_sheet('طريقة_الاستخدام',0); setup(Hs,[5,100])
title(Hs,'قالب نسب الإتقان المرن — طريقة الاستخدام',2)
steps=['الخلايا الصفراء فقط تُعدَّل، وكل ما سواها يُحسب بالدوال تلقائيًا.',
 '(الإعدادات): اكتبي المراحل، ثم الفصول في أي صف فارغ: المرحلة من القائمة، واسم الفصل كما تريدين، وعدد الطلبة. لا حدّ لعدد فصول كل مرحلة (حتى ٦٠ فصلًا)، ويمكن تغيير الأسماء في أي وقت.',
 '(الإعدادات): أضيفي كل المواد (حتى ٣٠ مادة) وأسماء المعلمين، وعدّلي حدود سلّم الحكم إن لزم.',
 '(الإدخال): كل صف = مادة واحدة في فصل واحد. اختاري الفصل والمادة والمعلم من القوائم، واكتبي عدد المتقنين في ف١ وف٢. تتلوّن الخلية بالأحمر إن زاد العدد عن عدد طلبة الفصل، ويظهر «؟» إن كان اسم الفصل غير موجود في الإعدادات.',
 '(المادة_حسب_الصف): كل مادة في كل صف مع حكمها، والحكم العام للمادة، وحكم المدرسة لجميع المواد؛ جدول للفصل الدراسي الأول، وجدول للثاني، وجدول ثالث للحكم العام للعام الدراسي (متوسط الفصلين).',
 'أوراق (حسب_الفصل، حسب_المادة، حسب_الصف، حسب_المعلم): نسب الإتقان والحكم الملوّن والفرق والاتجاه والترتيب.',
 '(تقرير_مادة): اختاري المادة والمرحلة من القائمتين. ولتقرير ثابت لكل مادة: انسخي الورقة (زر أيمن على اسمها ← نقل أو نسخ ← إنشاء نسخة) واختاري مادة أخرى.',
 '(لوحة_تفاعلية): اختاري من الخلايا الصفراء الفصل الدراسي (الأول/الثاني/العام) والمرحلة والمادة؛ فتتغير البطاقات وجدول حكم كل مادة في كل صف والحكم العام، وترتيب الفصول والرسوم تلقائيًا.',
 '(لوحة_المؤشرات): الحكم العام للمدرسة (متوسط الفصلين) في الأعلى، ثم البطاقات، والأعلى والأدنى، وجدول الصفوف، وترتيب الفصول والمواد، والرسوم البيانية.',
 '(أفكار_وطلبات): طلبات جاهزة تبدأ بدور واضح لتصميم قوالب أخرى بالذكاء الاصطناعي.',
 'نسبة الإتقان = مجموع المتقنين ÷ مجموع الطلبة في الصفوف المُدخلة (المادة التي لم تُدخل لا تُحسب).',
 'لاختبار جديد: احفظي نسخة من الملف، ثم امسحي الأعداد الصفراء في عمودي المتقنين وأدخلي الجديدة.',
 'كل الأسماء والأرقام الحالية افتراضية للتوضيح. الملف يعمل على جهازك ولا يحتاج إرسال أي بيانات لأي أداة.']
for i,s in enumerate(steps):
    a=Hs.cell(3+i,1,i+1); a.font=font(True,'FFFFFF'); a.fill=PatternFill('solid',fgColor='C00000' if i in (0,10) else GOLD); a.alignment=CEN
    b=Hs.cell(3+i,2,s); b.font=font(i in (0,10),'000000',12); b.alignment=Alignment(wrap_text=True,vertical='center',horizontal='right'); Hs.row_dimensions[3+i].height=40
for ws in wb.worksheets:
    ws.sheet_properties.tabColor={'طريقة_الاستخدام':'C00000','لوحة_المؤشرات':GOLD,'الإعدادات':'FFC000','الإدخال':'70AD47','تقرير_مادة':'7030A0','المادة_حسب_الصف':'C00000','لوحة_تفاعلية':'FF0066','أفكار_وطلبات':'00B0F0'}.get(ws.title,'4472C4')
D.merge_cells('B2:E2'); D.merge_cells('F2:G2'); D.merge_cells('H2:K2'); D.row_dimensions[2].height=40
x=D['B2']; x.value='الحكم العام للمدرسة (متوسط الفصلين)'; x.font=Font(name=F,bold=True,color='FFFFFF',size=14); x.fill=PatternFill('solid',fgColor='C00000'); x.alignment=CEN
x=D['F2']; x.value='=IF(AND(B4="",D4=""),"",IFERROR(AVERAGE(B4,D4),""))'; x.number_format=PCT; x.font=Font(name=F,bold=True,size=20,color=NAVY); x.alignment=CEN
x=D['H2']; x.value='='+judge('F2'); x.font=Font(name=F,bold=True,size=20,color=NAVY); x.alignment=CEN
colorize(D,'F2:G2','$F$2'); colorize(D,'H2:K2','$F$2')
order=['طريقة_الاستخدام','لوحة_تفاعلية','لوحة_المؤشرات','الإعدادات','الإدخال','المادة_حسب_الصف','حسب_الفصل','حسب_المادة','حسب_الصف','حسب_المعلم','تقرير_مادة','أفكار_وطلبات']
wb._sheets=[wb[n] for n in order]; wb.active=1
wb.save(OUT); print(OUT)
