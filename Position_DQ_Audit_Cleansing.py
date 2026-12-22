# -*- coding: utf-8 -*-
"""Position DQ audit — meeting 21 Dec 2026, filtered reproduction.
Run: python Position_DQ_Audit_Cleansing.py [source.xlsx] [--output audit.xlsx]
Requires openpyxl (same dependency as the previous audit).
Source workbook is read-only; no data is cleaned, changed, deleted or deduplicated.
Scores are the Informatica snapshot supplied by the user, not live Production scores.
"""
from pathlib import Path
from collections import Counter
from dataclasses import dataclass
import argparse, math, re, datetime as dt, textwrap
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# ---------------------- Editable settings ----------------------
INPUT_FILE = None  # e.g. r'C:\Users\Name\Desktop\Position.xlsx'
SOURCE_SHEET = 'Position Report'
HEADER_ROW = 1
EXPECTED_SCOPE = 12977  # warning only; never truncates or changes the scope
FOCUS_THRESHOLD = .96  # meeting notes when supplied Informatica score < 96%
SCOPE_STATUS = 'effectiveStatus'
SCOPE_CLASS = 'employeeClass (Picklist Label)'
ACTIVE = {'a'}
CLASSES = {'employees', 'civil services'}
# Preserve the approved report mapping. If HRIS confirms a different source
# column for a specific rule, enter its EXACT header(s) in this dictionary.
# Example: 55: ('Level 1 (Code)', 'Level 1 (Label)')
# DO NOT use Parent Position columns merely because their score is close.
COLUMN_OVERRIDES = {}
# Use only confirmed allowed codes (raw source). The meeting showed abbreviations
# such as DIV, DEP, DEPT, SEC, SECT, UNIT; full labels in the report are different.
# Exact full list and code-to-label mapping still require confirmation.
# To enable rule 52 etc., enter confirmed values AND the matching raw header in
# COLUMN_OVERRIDES, e.g. 52: ('cust_l2type',). No guessed allowed values by default.
APPROVED_PICKLISTS = {}
# The 8 source attributes missing in the approved report remain unmeasured.
# After HRIS supplies the exact column, set a COLUMN_OVERRIDES entry for each
# measurable rule. For rules whose expression was not confirmed, first confirm it
# and leave them pending unless deliberately opting in to the documented logic.
ENABLE_DESCRIBED_RULES = set()
# Arabic range from the screenshot appears to be ء–ي. Confirm these endpoints
# in the original expression before using Arabic validity on new raw-source data.
ARABIC_PATTERN = r'[\u0621-\u064A]+'
# -------------------------------------------------------------

SUMMARY = 'نتائج القواعد'
CLEANSING = 'خريطة التنظيف'
DARK = '0B2F86'; WHITE='FFFFFF'; INK='000000'; LINK='1D4E9E'
RED='A71930'; MEASURE_FILL='FCE4E4'
HIGH='F1D4D4'; MEDIUM='F7DFC1'; LOW='F5EDC7'
PENDING = 'لم تُقَس'
BLANK = 'قيمة فارغة'
BOTH_BLANK = 'الكود والمسمى فارغان'
CODE_BLANK = 'الكود فارغ'
LABEL_BLANK = 'المسمى فارغ'
FORMAT = 'مخالفة الصيغة'

@dataclass(frozen=True)
class Rule:
    n: int
    importance: str
    attr: str
    dim: str
    name: str
    description: str
    score: float  # percentage points, as supplied in user's table
    kind: str
    cols: tuple
    note: str = ''
    action: str = ''
    missing: bool = False
    provisional: bool = False
    level: int = 0
    @property
    def ref(self): return f'DQ_HR_{self.n:03d}'


def code(l): return f'Level {l} (Code)'
def label(l): return f'Level {l} (Label)'
def typ(l): return f'Level {l} Type (Picklist Label)'


def registry():
    out=[]
    def add(n,a,d,name,desc,score,kind,cols=(),note='',action='',importance='عالية',missing=False,provisional=False,level=0):
        out.append(Rule(n,importance,a,d,name,desc,score,kind,tuple(cols),note,action,missing,provisional,level))
    # Codes and paired presence checks. Keep the original rule descriptions;
    # the meeting confirmed the implemented consistency test is co-completeness.
    levels=[(1,'businessUnit',54,99.97,55,99.97,56,99.95),
            (2,'division',80,65.15,82,95.26,81,83.99),
            (3,'department',57,90.81,59,85.33,58,63.25),
            (4,'cust_section',70,70.60,71,69.26,72,53.33),
            (5,'cust_Level5',60,46.13,62,46.07,61,38.45),
            (6,'cust_level6',78,78.43,79,23.60,77,77.85)]
    for l,a,num,ns,cond,cs,one,os in levels:
        nnote='الفراغات محسوبة كمخالفات، حتى لو كانت الأكواد المعبأة كلها صحيحة.'
        naction='مراجعة السجلات الفارغة مع OD.'
        if l==2:
            nnote='شرط الأرقام صحيح في Staging؛ سبب فرق النتيجة غير مؤكد.'
            naction='تأكيد عمود القياس والنطاق في Production.'
        elif l==6:
            nnote='المستوى السادس لا ينطبق على جميع الوظائف. سبب فرق النتيجة لم يتأكد.'
            naction='مراجعة انطباق المستوى والربط في Production.'
        elif l>=4:
            nnote='الفراغات تُحسب مخالفة، حتى إذا لم ينطبق المستوى.'
            naction='تحديد الوظائف التي يتطلب هيكلها هذا المستوى.'
        add(num,a,'الصلاحية',f'صيغة كود المستوى {l}','يجب أن يحتوي الكود على أرقام فقط.',ns,'numeric',(code(l),),nnote,naction,level=l)
        pnote='القاعدة تشترط تعبئة الكود والمسمى معًا؛ الفراغات تُحسب مخالفة.'
        pact='مراجعة الحقول الفارغة مع OD.'
        if l>=4:
            pact='تأكيد انطباق المستوى قبل تعبئة الحقول.'
        add(cond,a,'الاتساق',f'اكتمال كود المستوى {l} عند وجود المسمى','إذا كان المسمى معبأً، يجب ألا يكون الكود فارغاً.',cs,'pair',(code(l),label(l)),pnote,pact,level=l)
        add(one,a,'الاتساق',f'ربط كود ومسمى المستوى {l}','يجب أن يرتبط كل كود بمسمى واحد وكل مسمى بكود واحد.',os,'pair',(code(l),label(l)),'المنطق الحالي يفحص تعبئة الحقلين فقط، ولا يقيس One-to-One.',pact,level=l)
    add(117,'businessUnit','الاتساق','اكتمال كود المستوى 1 عند وجود المسمى','إذا كان المسمى معبأً، يجب ألا يكون الكود فارغاً.',99.97,'pair',(code(1),label(1)),level=1)
    for l,a,p,ps,e,es in [(1,'cust_l1type',64,99.99,63,99.99),
                            (2,'cust_l2type',52,0,53,99.76),
                            (3,'cust_l3type',95,97.93,94,7.22),
                            (4,'cust_l4type',76,70.15,75,70.15),
                            (5,'cust_Level5_type',83,46.69,84,46.69),
                            (6,'cust_Cust_Level6_type',89,22.22,90,22.22)]:
        pnote='المصدر يحتوي على اختصارات، بينما التقرير يعرض المسميات الكاملة.'
        pact='تأكيد القائمة والربط مع المسميات.'
        if l==2:
            pnote='ظهر أن المصدر فيه قيم؛ أرسلان رجّح وجود خلل في ربط الـMapplet.'
            pact='التحقق من ربط القاعدة وإعادة تشغيلها.'
        elif l==6:
            pnote='المستوى السادس محدود الانطباق؛ القيم المعتمدة في المصدر اختصارات.'
        add(p,a,'الصلاحية',f'القيم المعتمدة للمستوى {l}','تقتصر القيم على القائمة المعتمدة للمستوى.',ps,'picklist',(typ(l),) if l!=6 else (),pnote,pact,missing=l==6,level=l)
        enote='الشرط يقبل الحروف الإنجليزية فقط؛ الفراغات تُحسب مخالفة.'
        eact='مراجعة الفراغات مع OD.'
        if l==3:
            enote='الشرط صحيح في Staging؛ يُشتبه في ربط Mapplet غير صحيح في Production.'
            eact='مراجعة الربط ومزامنة المصدر ثم إعادة القياس.'
        elif l>=4:
            enote='الفراغات تُحسب مخالفة، حتى إذا لم ينطبق المستوى.'
            eact='تحديد انطباق المستوى ومراجعة القيم الفارغة.'
        add(e,a,'الصلاحية',f'لغة نوع المستوى {l}','يجب أن تحتوي القيمة على حروف إنجليزية فقط.',es,'english',(typ(l),) if l!=6 else (),enote,eact,missing=l==6,level=l)
    # Source fields confirmed absent in the existing approved Position Report.
    add(50,'cust_CS_PayScaleGroup','الاكتمال','اكتمال مجموعة سلم الأجور','يجب ألا تكون القيمة فارغة.',2.43,'complete',note='الحقل قليل التعبئة في Position؛ طُرح نقل المصدر إلى EmpJob.',action='توفير الحقل وتأكيد المصدر المعتمد.',importance='منخفضة',missing=True,provisional=True)
    add(51,'cust_CS_PayScaleGroup','الصلاحية','صيغة مجموعة سلم الأجور','يجب أن تحتوي على حروف إنجليزية وأرقام فقط.',0,'alnum',note='القيم تتضمن رموزًا لا يسمح بها الشرط الحالي.',action='تحديد الرموز المسموح بها والمصدر الصحيح.',importance='منخفضة',missing=True,provisional=True)
    add(65,'regularTemporary','الصلاحية','نوع التوظيف المعتمد','يقبل الحقل Regular أو Temporary فقط.',96.90,'domain',importance='متوسطة',missing=True,provisional=True)
    add(66,'regularTemporary','الاكتمال','اكتمال نوع التوظيف','يجب تعبئة نوع التوظيف للوظائف النشطة.',66.27,'complete',note='المصدر يعرض R وT؛ لم يتأكد فلتر النشاط في Production.',action='توفير الحقل وتأكيد النطاق.',importance='متوسطة',missing=True,provisional=True)
    add(67,'regularTemporary','الصلاحية','لغة نوع التوظيف','يجب أن تحتوي القيمة على حروف إنجليزية فقط.',96.90,'english',importance='متوسطة',missing=True,provisional=True)
    add(68,'jobTitle','الاكتمال','اكتمال المسمى الوظيفي','يجب ألا يكون المسمى الوظيفي فارغاً.',76.82,'complete',note='ظهرت قيم فارغة في عينة Job Title؛ الحقل الفعلي غير متاح لدينا.',action='توفير عمود المصدر.',missing=True,provisional=True)
    add(69,'jobTitle','الصلاحية','لغة المسمى الوظيفي','يجب أن يحتوي المسمى الوظيفي على حروف عربية فقط.',38.25,'arabic',note='توجد مسميات إنجليزية ورموز؛ تعذر فتح تعبير القاعدة أثناء الاجتماع.',action='تأكيد التعبير والحقل الفعلي.',missing=True,provisional=True)
    add(73,'payGrade','الاكتمال','اكتمال مسمى الدرجة الوظيفية','يجب تعبئة مسمى الدرجة الوظيفية للوظائف النشطة.',97.42,'complete',missing=True,provisional=True)
    add(74,'payGrade','الصلاحية','صيغة كود الدرجة الوظيفية','الشرط الحالي: حروف إنجليزية فقط، دون أرقام.',10.52,'english',note='Position يحتوي أكوادًا رقمية ومختلطة، بينما الشرط يطلب حروفًا فقط.',action='تأكيد الكود أو المسمى المقصود ومصدره؛ اقتُرح EmpJob.',missing=True,provisional=True)
    add(85,'cust_career_level','الصلاحية','صيغة المستوى المهني','يجب ألا يحتوي على أرقام أو رموز خاصة.',41.12,'letters',note='يجري العمل على ربط كود المستوى المهني بالمسمى من جدول آخر.',action='تأكيد الحقل والتعبير بعد الربط.',importance='متوسطة',missing=True,provisional=True)
    add(86,'cust_career_level','الاكتمال','اكتمال المستوى المهني','يجب ألا يكون المستوى المهني فارغاً.',60.23,'complete',note='لم يكتمل ربط مسميات المستوى المهني بالمصدر المقصود.',action='توفير الحقل بعد تأكيد الربط.',importance='متوسطة',missing=True,provisional=True)
    add(87,'positionTitle','الصلاحية','لغة مسمى الوظيفة','يجب أن يحتوي مسمى الوظيفة على حروف عربية فقط.',37.44,'arabic',note='الشرط يقبل العربية دون مسافات؛ نتيجته تطابق 088 دون سبب مؤكد.',action='مراجعة المسافات وربط القاعدتين.',missing=True)
    add(88,'positionTitle','الاكتمال','اكتمال مسمى الوظيفة','يجب ألا يكون مسمى الوظيفة فارغاً.',37.44,'complete',note='يقيس الفراغات فقط؛ لم يتأكد سبب تطابق نتيجته مع 087.',action='مراجعة ربط القاعدتين وتوفير الحقل.',missing=True)
    add(91,'standardHours','الاكتمال','اكتمال ساعات العمل الأسبوعية','يجب ألا تكون ساعات العمل الأسبوعية فارغة.',99.93,'complete',importance='منخفضة',missing=True,provisional=True)
    add(92,'standardHours','الدقة','ساعات العمل الأسبوعية','القيمة الافتراضية لساعات العمل الأسبوعية هي 40 ساعة.',83.45,'hours40',note='لم تُراجع هذه القاعدة في الاجتماع.',action='توفير الحقل وتأكيد الحالات المستثناة.',importance='منخفضة',missing=True,provisional=True)
    add(93,'standardHours','الصلاحية','صيغة ساعات العمل الأسبوعية','الوصف يمنع الرموز والأرقام رغم أن الحقل رقمي؛ يلزم تأكيد الشرط.',100,'unconfirmed',importance='منخفضة',missing=True,provisional=True)
    assert {r.n for r in out} == set(range(50,96)) | {117} and len(out)==47
    return sorted(out,key=lambda r:({'عالية':0,'متوسطة':1,'منخفضة':2}[r.importance],r.n))


def raw_text(v):
    if v is None: return ''
    if isinstance(v,float):
        if math.isnan(v): return ''
        if math.isfinite(v) and v.is_integer(): return str(int(v))
    return str(v)


def norm(v): return re.sub(r'\s+',' ',raw_text(v).strip()).casefold()
def missing(v): return not raw_text(v).strip(' ')
def reason(rule, values):
    # Mirrors screenshots: LTRIM/RTRIM is for blank checking, not REG_MATCH.
    if rule.kind=='pair':
        a,b=map(missing,values)
        if a and b: return BOTH_BLANK
        if a: return CODE_BLANK
        if b: return LABEL_BLANK
        return None
    v=values[0]; t=raw_text(v)
    if missing(v): return BLANK
    if rule.kind=='complete': return None
    if rule.kind=='numeric': return None if re.fullmatch(r'[0-9]+',t) else 'الكود لا يحتوي على أرقام إنجليزية فقط'
    if rule.kind=='english': return None if re.fullmatch(r'[A-Za-z]+',t) else 'القيمة لا تحتوي على حروف إنجليزية فقط'
    if rule.kind=='arabic': return None if re.fullmatch(ARABIC_PATTERN,t) else 'القيمة خارج نطاق الحروف العربية المحدد'
    if rule.kind=='alnum': return None if re.fullmatch(r'[A-Za-z0-9]+',t) else 'القيمة بها رموز أو حروف غير مسموحة'
    if rule.kind=='picklist':
        allowed={str(x).strip(' ').upper() for x in APPROVED_PICKLISTS[rule.n]}
        return None if t.strip(' ').upper() in allowed else 'القيمة خارج القائمة المعتمدة'
    if rule.kind=='domain': return None if t in {'R','T'} else 'القيمة ليست R أو T'
    if rule.kind=='letters': return None if t.isalpha() else 'القيمة تحتوي على أرقام أو رموز'
    if rule.kind=='hours40':
        try: return None if float(t)==40 else 'القيمة تختلف عن 40 ساعة'
        except ValueError: return 'قيمة غير رقمية'
    raise ValueError(f'Unconfirmed expression: {rule.ref}')


def read_source(path,sheet):
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        if sheet:
            if sheet not in wb.sheetnames: raise ValueError(f'الورقة غير موجودة: {sheet}')
            ws=wb[sheet]
        else:
            names=[s for s in wb.sheetnames if norm(s) in {norm(SOURCE_SHEET),'postion report'}]
            if len(names)==1: ws=wb[names[0]]
            elif len(wb.sheetnames)==1: ws=wb[wb.sheetnames[0]]
            else: raise ValueError(f'حدد ورقة المصدر باستخدام --sheet. الأوراق: {wb.sheetnames}')
        it=ws.iter_rows(min_row=HEADER_ROW); first=next(it,None)
        if not first: raise ValueError('التقرير فارغ.')
        headers=[raw_text(c.value) for c in first]
        while headers and not headers[-1]: headers.pop()
        if not headers or any(not h.strip() for h in headers): raise ValueError('توجد أسماء أعمدة فارغة؛ تحقق من صف العناوين.')
        hm={}
        for j,h in enumerate(headers):
            if norm(h) in hm: raise ValueError(f'اسم عمود مكرر: {h}')
            hm[norm(h)]=j
        if norm(SCOPE_STATUS) not in hm or norm(SCOPE_CLASS) not in hm:
            raise ValueError(f'أعمدة الفلتر المطلوبة غير متوفرة: {SCOPE_STATUS}, {SCOPE_CLASS}')
        si,ci=hm[norm(SCOPE_STATUS)],hm[norm(SCOPE_CLASS)]
        total=0; active=0; selected=[]; classes=Counter()
        for rownum,cells in enumerate(it,HEADER_ROW+1):
            cells=list(cells[:len(headers)]); vals=tuple(c.value for c in cells)+(None,)*max(0,len(headers)-len(cells))
            if all(missing(v) for v in vals): continue
            total+=1
            if norm(vals[si]) not in ACTIVE: continue
            active+=1
            cls=norm(vals[ci]); classes[cls]+=1
            if cls not in CLASSES: continue
            fmts=tuple(getattr(c,'number_format','General') or 'General' for c in cells)+('General',)*max(0,len(headers)-len(cells))
            selected.append((rownum,vals,fmts))
        if not selected: raise ValueError('لم توجد سجلات مطابقة للفلتر A + Employees / Civil Services.')
        print(f'Source={total:,} | active={active:,} | scoped={len(selected):,} | excluded={total-len(selected):,}',flush=True)
        print(f'Employees={classes["employees"]:,} | Civil Services={classes["civil services"]:,}',flush=True)
        if len(selected)!=EXPECTED_SCOPE: print(f'Warning: previous scope was {EXPECTED_SCOPE:,}; using actual {len(selected):,}.',flush=True)
        return ws.title,headers,hm,selected,total,active,classes
    finally: wb.close()


def resolve(rule,hm,headers):
    explicit=rule.n in COLUMN_OVERRIDES
    cols=tuple(COLUMN_OVERRIDES.get(rule.n,rule.cols))
    if rule.missing and not explicit: return (), 'عمود المصدر غير متوفر في التقرير المعتمد'
    if rule.kind=='picklist' and (not explicit or not APPROVED_PICKLISTS.get(rule.n)):
        return (), 'القائمة الكاملة وربط اختصارات المصدر بالمسميات غير مؤكدين'
    if rule.kind=='unconfirmed' or (rule.provisional and rule.n not in ENABLE_DESCRIBED_RULES):
        return (), 'لم يتأكد التعبير الفعلي للقاعدة'
    if len(cols)!=(2 if rule.kind=='pair' else 1): return (), 'ربط الأعمدة غير مكتمل'
    if any(norm(h) not in hm for h in cols): return (), 'عمود القياس غير متوفر: '+', '.join(h for h in cols if norm(h) not in hm)
    ids=tuple(hm[norm(h)] for h in cols)
    if len(set(ids))!=len(ids): return (), 'لا يجوز قياس الحقل نفسه مرتين'
    return ids,''


# Excel export. Native links, no macros; source strings stay literal.
BODY=Font(name='Calibri',size=11,color=INK)
HEADER=Font(name='Calibri',size=11,bold=True,color=WHITE)
TITLE=Font(name='Calibri',size=14,bold=True,color=DARK)
LINK_FONT=Font(name='Calibri',size=11,bold=True,color=LINK,underline='single')
PY_FONT=Font(name='Calibri',size=11,bold=True,color='B22665')
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)
TEXT=Alignment(horizontal='right',vertical='center',wrap_text=True)
RAW=Alignment(vertical='center',wrap_text=False)
FILLS={x:PatternFill('solid',fgColor=x) for x in (DARK,RED,WHITE,HIGH,MEDIUM,LOW,MEASURE_FILL,'F4F4F4')}

def xc(ws,v=None,font=BODY,fill=None,align=TEXT,fmt=None,link=None):
    c=WriteOnlyCell(ws,value=v)
    if isinstance(v,str): c.data_type='s'
    c.font=font; c.alignment=align
    if fill: c.fill=FILLS[fill]
    if fmt: c.number_format=fmt
    if link: c.hyperlink=Hyperlink(ref='A1',location=link,display=str(v)); c.font=LINK_FONT
    return c

def loc(s,cell='A1'): return "'"+s.replace("'","''")+"'!"+cell

def prepare(ws,widths,freeze,zoom=90):
    ws.sheet_view.rightToLeft=True; ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=zoom
    ws.freeze_panes=freeze; ws.sheet_format.defaultRowHeight=20
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w

def header(ws,values,red=()):
    ws.append([xc(ws,x,HEADER,RED if j in red else DARK,CENTER) for j,x in enumerate(values)])

HEADS=['رقم القاعدة','الأهمية','الحقل (Attribute)','الأعمدة المقاسة','نوع القاعدة','اسم القاعدة','وصف القاعدة','نتيجة Informatica','نتيجة Python','الفرق (نقطة مئوية)','السجلات المقيمة','السجلات المجتازة','السجلات المخالفة (اضغط للانتقال)','خارج الشرط','أسباب المخالفات / الحالات','الإجراء المطلوب','Issue Type','حالة القياس','الملاحظات']
WIDTHS=[17,12,23,35,13,32,43,17,16,16,15,16,20,14,37,43,15,34,52]

# Cases are classified by observable evidence, not merely by a low score.
# A non-applicable hierarchy level is NOT automatically a cleansing task.
# "Both" means the data and the current requirement/implementation need review;
# it does not assert that a specific production defect has been proven.
ISSUES = {
    'pair_gap': ('Cleansing','نقص الكود أو المسمى مع وجود معلومات عن المستوى','مراجعة الحقول الناقصة واستكمالها من الهيكل المعتمد بعد التحقق.',1),
    'type_gap': ('Cleansing','نوع المستوى فارغ رغم وجود معلومات عن المستوى','مراجعة نوع الوحدة مع OD وتعبئته من القائمة المعتمدة عند الانطباق.',1),
    'standalone_blank': ('Cleansing','قيمة مطلوبة لكنها فارغة','التحقق من إلزامية الحقل ثم استكماله من المصدر.',1),
    'edge_space': ('Cleansing','مسافات زائدة حول القيمة','مراجعة القيمة في SAP وإزالة المسافات الزائدة إن لم تكن جزءًا من الكود.',1),
    'numeric_format': ('Cleansing','كود غير مطابق للصيغة الرقمية','مطابقة الكود مع المرجع المعتمد؛ لا يُستبدل أو يُحذف تلقائيًا.',1),
    'hierarchy_blank': ('Rule','المستوى غير معبأ ولا يظهر دليل على انطباقه','تأكيد انطباق المستوى لكل وظيفة قبل طلب التعبئة؛ مراجعة شرط الفراغات.',3),
    'text_words': ('Rule','مسافات داخل مسمى مكوّن من حروف فقط','مراجعة شرط منع المسافات؛ لا تُحذف المسافات من المسميات الصحيحة.',3),
    'format_review': ('Both','قيمة معبأة لا تطابق شرط الصيغة أو القائمة','مطابقة القيمة مع المصدر وتأكيد الصيغة المسموح بها قبل التصحيح.',2),
}

# Explicit meeting findings about logic or linkage. 052/094 are suspected
# production linkage problems, not confirmed root causes.
LINKAGE_REVIEW={52,78,80,94,87,88}
DESIGN_REVIEW={51,69,74,85,89,92,93}

def hierarchy_evidence(hm,values,level,excluded):
    """Return a visible populated sibling or descendant, never a guessed value."""
    # Prefer a sibling at the same level; a populated deeper level also supports
    # investigating a missing intermediary level, without inferring its value.
    for l in range(level,7):
        for h in (code(l),label(l),typ(l)):
            i=hm.get(norm(h))
            if i is not None and i not in excluded and not missing(values[i]):
                return h, l
    return None

def classify_record(rule,fields,rec,problem,hm,headers):
    """One reasons-based case per failed rule/row, with the exact affected fields."""
    values=rec[1]
    empty=tuple(i for i in fields if missing(values[i]))
    if empty:
        affected=empty
        if rule.level:
            ev=hierarchy_evidence(hm,values,rule.level,set(empty))
            if ev:
                h,l=ev
                detail=('يوجد حقل معبأ في المستوى نفسه: ' if l==rule.level else 'يوجد مستوى أدنى معبأ: ')+h
                is_type=rule.kind in ('english','picklist')
                return ('type_gap' if is_type else 'pair_gap'),affected,detail
            return 'hierarchy_blank',affected,'لا توجد قيمة ظاهرة في المستوى أو المستويات الأدنى؛ يلزم تأكيد الانطباق.'
        return 'standalone_blank',affected,'القيمة فارغة؛ تحقق من إلزامية الحقل.'
    t=raw_text(values[fields[0]])
    patterns={'numeric':r'[0-9]+','english':r'[A-Za-z]+','arabic':ARABIC_PATTERN,'alnum':r'[A-Za-z0-9]+'}
    pattern=patterns.get(rule.kind)
    if pattern and t!=t.strip(' ') and re.fullmatch(pattern,t.strip(' ')):
        return 'edge_space',fields,'القيمة تطابق الصيغة بعد إزالة المسافات الطرفية.'
    if rule.kind=='numeric':
        return 'numeric_format',fields,problem
    if rule.kind=='english' and ' ' in t and re.fullmatch(r'[A-Za-z]+(?: +[A-Za-z]+)+',t.strip(' ')):
        return 'text_words',fields,'القيمة مكوّنة من حروف إنجليزية ومسافات بين الكلمات.'
    if rule.kind=='arabic' and ' ' in t and all(re.fullmatch(ARABIC_PATTERN,w) for w in t.split()):
        return 'text_words',fields,'القيمة مكوّنة من حروف عربية ومسافات بين الكلمات.'
    return 'format_review',fields,problem

def make_cleansing_map(results,hm,headers):
    """Deduplicate by source row within each level/issue; retain rule references.
    Also determine Issue Type separately for every audit rule, including the
    high-score rules. Only the below-threshold rules feed the cleansing map.
    """
    cases={}; rule_types={}
    for rule,fields,why,passed,failures,ctr,focused,detail in results:
        rule_side=(rule.kind=='pair' or rule.n in LINKAGE_REVIEW or rule.n in DESIGN_REVIEW)
        data_side=False
        if why:
            # Pending means there is insufficient evidence to determine whether
            # cleaning is necessary. Known/potential rule issues remain visible.
            rule_types[rule.n]='Rule' if rule_side else 'Pending'
            continue
        for rec,problem in failures:
            category,affected,explanation=classify_record(rule,fields,rec,problem,hm,headers)
            itype=ISSUES[category][0]
            data_side |= itype in ('Cleansing','Both')
            rule_side |= itype in ('Rule','Both')
            if not focused: continue
            key=(rule.level,rule.attr if not rule.level else '',category)
            case=cases.setdefault(key,{'level':rule.level,'attr':rule.attr if not rule.level else '',
                                      'category':category,'events':{},'rules':set(),'fields':set()})
            case['rules'].add(rule.ref)
            case['fields'].update(affected)
            # Keyed by physical row, NOT position code: different effective-dated
            # records stay separate. Overlapping rules don't duplicate that row.
            ev=case['events'].setdefault(rec[0],{'rec':rec,'rules':set(),'fields':set(),'evidence':set()})
            ev['rules'].add(rule.ref)
            ev['fields'].update(affected)
            ev['evidence'].add(explanation)
        if focused and not failures:
            # The filtered source is clean for this test, but the reported
            # Production score is below target. Review the scope/connection.
            rule_side=True
        if rule_side and data_side: rule_types[rule.n]='Both'
        elif data_side: rule_types[rule.n]='Cleansing'
        elif rule_side: rule_types[rule.n]='Rule'
        else: rule_types[rule.n]='No Issue'
    ordered=sorted(cases.values(),key=lambda g:(ISSUES[g['category']][3],g['level'] or 7,g['attr'],g['category']))
    # First actionable cleaning cases, then both, then applicability/rule review.
    for i,g in enumerate(ordered,1): g['sheet']=f'Clean_{i:02d}'
    return ordered,rule_types

MAP_HEADS=['المستوى / الحقل','القواعد المرتبطة','المشكلة','Issue Type','عدد السجلات (اضغط للانتقال)','الأعمدة المعنية','الإجراء المطلوب']
MAP_WIDTHS=[22,35,46,18,22,48,58]

def write_cleansing_summary(wb,cases,population,headers):
    ws=wb.create_sheet(CLEANSING); prepare(ws,MAP_WIDTHS,'B5',90)
    ws.row_dimensions[1].height=26; ws.row_dimensions[2].height=32
    ws.row_dimensions[3].height=23; ws.row_dimensions[4].height=40
    ws.merged_cells.add('A1:G1'); ws.merged_cells.add('A2:G2')
    data_unique={rn for g in cases if ISSUES[g['category']][0] in ('Cleansing','Both') for rn in g['events']}
    rule_unique={rn for g in cases if ISSUES[g['category']][0]=='Rule' for rn in g['events']}
    ws.append([xc(ws,'خريطة تنظيف بيانات الوظائف',TITLE)])
    ws.append([xc(ws,f'النطاق: {population:,} سجل | {len(data_unique):,} سجل مرشح لمراجعة البيانات | {len(rule_unique):,} سجل لمراجعة القاعدة أو انطباق المستوى. الأعداد قد تتداخل؛ لا تُجمع. القواعد المستهدفة: Informatica أقل من {FOCUS_THRESHOLD:.0%}.')])
    ws.append([xc(ws,'العودة إلى نتائج القواعد',link=loc(SUMMARY))])
    header(ws,MAP_HEADS); ws.auto_filter.ref=f'A4:G{max(4,len(cases)+4)}'
    if not cases:
        ws.append([xc(ws,'لا توجد سجلات مخالفة قابلة للتصنيف في القواعد المقاسة ضمن النطاق المستهدف.')])
    for x,g in enumerate(cases,5):
        itype,title,action,_=ISSUES[g['category']]
        ws.row_dimensions[x].height=49
        cols=', '.join(headers[i] for i in sorted(g['fields']))
        vals=[f'المستوى {g["level"]}' if g['level'] else g['attr'],'، '.join(sorted(g['rules'])),title,itype,len(g['events']),cols,action]
        ws.append([xc(ws,v,fill={'Cleansing':HIGH,'Both':MEDIUM,'Rule':LOW}.get(itype) if j==3 else None,
                      align=CENTER if j in (3,4) else TEXT,fmt='#,##0' if j==4 else None,
                      link=loc(g['sheet']) if j==4 else None) for j,v in enumerate(vals)])
    ws.close()

def write_cleansing_details(wb,cases,headers,hm,all_columns):
    context=['code','externalName','externalName (Label)','effectiveStartDate',SCOPE_STATUS,SCOPE_CLASS,'Vacant']
    context += [h for l in range(1,7) for h in (code(l),label(l),typ(l))]
    for g in cases:
        fields=set(g['fields']); ds=wb.create_sheet(g['sheet'])
        identity=hm.get(norm('code'))
        lead=list(dict.fromkeys(([identity] if identity is not None else [])+sorted(fields)))
        tail=([i for i in range(len(headers)) if i not in lead] if all_columns else
              list(dict.fromkeys(hm[norm(h)] for h in context if norm(h) in hm and hm[norm(h)] not in lead)))
        display=[headers[i] for i in lead]+['الحقول محل المراجعة','سبب الحالة','القواعد المرتبطة','رقم الصف في المصدر']+[headers[i] for i in tail]
        widths=[24 if i in fields else 18 for i in lead]+[34,52,30,17]+[23]*len(tail)
        prepare(ds,widths,f'{get_column_letter(len(lead)+1)}5')
        end=get_column_letter(min(8,len(display))); ds.merged_cells.add(f'A1:{end}1'); ds.merged_cells.add(f'A2:{end}2')
        ds.row_dimensions[1].height=26; ds.row_dimensions[2].height=30; ds.row_dimensions[4].height=37
        itype,title,action,_=ISSUES[g['category']]
        area=f'المستوى {g["level"]}' if g['level'] else g['attr']
        ds.append([xc(ds,f'{area} | {title}',TITLE)])
        ds.append([xc(ds,f'{len(g["events"]):,} سجل | {itype} | {action}')])
        ds.append([xc(ds,'العودة إلى خريطة التنظيف',link=loc(CLEANSING))])
        header(ds,display,{j for j,i in enumerate(lead) if i in fields})
        ds.auto_filter.ref=f'A4:{get_column_letter(len(display))}{len(g["events"])+4}'
        for detail_row,(rn,ev) in enumerate(sorted(g['events'].items()),5):
            source_row,values,fmts=ev['rec']
            evidence='؛ '.join(sorted(ev['evidence']))
            ds.row_dimensions[detail_row].height=max(28,min(75,13*(len(evidence)//48+1)+6))
            ds.append([xc(ds,values[i],fill=MEASURE_FILL if i in ev['fields'] else None,align=RAW,fmt=fmts[i]) for i in lead]+
                      [xc(ds,', '.join(headers[i] for i in sorted(ev['fields']))),
                       xc(ds,evidence),
                       xc(ds,'، '.join(sorted(ev['rules']))),xc(ds,source_row,align=CENTER,fmt='#,##0')]+
                      [xc(ds,values[i],align=RAW,fmt=fmts[i]) for i in tail])
        ds.close()


def build(source,output,sheet=None,all_columns=False):
    sh,headers,hm,rows,total,active,classes=read_source(source,sheet)
    rules=registry(); population=len(rows); results=[]; cache={}; groups={}
    for rule in rules:
        fields,why=resolve(rule,hm,headers)
        focused=rule.score/100 < FOCUS_THRESHOLD
        if why:
            results.append((rule,fields,why,None,None,None,focused,None))
            continue
        # Cache equal expressions over equal inputs, including paired rules.
        # Picklists are rule-specific; don't collapse across differing domains.
        key=(rule.kind,fields,rule.n if rule.kind=='picklist' else None)
        if key not in cache:
            failures=[]; ctr=Counter()
            for rec in rows:
                problem=reason(rule,tuple(rec[1][j] for j in fields))
                if problem is not None: failures.append((rec,problem)); ctr[problem]+=1
            cache[key]=(failures,ctr)
        failures,ctr=cache[key]
        fails=len(failures); passed=population-fails
        assert passed+fails==population and sum(ctr.values())==fails
        detail=None
        if fails:
            detail=groups.setdefault(key,{'ids':[],'sheet':rule.ref,'fields':fields,'failures':failures,'rules':[]})
            detail['ids'].append(rule.ref); detail['rules'].append(rule)
        results.append((rule,fields,'',passed,failures,ctr,focused,detail))
        print(f'{rule.ref}: {passed:,}/{population:,} = {passed/population:.2%}',flush=True)
    cleansing_cases,issue_types=make_cleansing_map(results,hm,headers)
    wb=Workbook(write_only=True); ws=wb.create_sheet(SUMMARY)
    prepare(ws,WIDTHS,'E4',85)
    ws.row_dimensions[1].height=26; ws.row_dimensions[2].height=34; ws.row_dimensions[3].height=38
    ws.merged_cells.add('A1:S1'); ws.merged_cells.add('A2:S2')
    ws.append([xc(ws,'جودة بيانات الوظائف | نتائج القياس — فتح خريطة التنظيف',TITLE,link=loc(CLEANSING))])
    subtitle=(f'النطاق: الوظائف النشطة (A)، Employees وCivil Services | {population:,} من {total:,} سجل | '
              f'الفراغات مخالفة؛ الملاحظات على نتائج Informatica الأقل من {FOCUS_THRESHOLD:.0%} | '
              'النتائج المرجعية من الجدول المرسل؛ المقارنة وفق منطق Staging المشروح وربط أعمدة التقرير، لا تعني تأكيد ربط Production.')
    ws.append([xc(ws,subtitle,align=TEXT)])
    header(ws,HEADS); ws.auto_filter.ref=f'A3:S{len(results)+3}'
    # Preserve original rule descriptions vs actual implementation. All measured
    # rules use the complete filtered denominator; outside-condition always 0.
    for x,(rule,fields,why,passed,failures,ctr,focused,detail) in enumerate(results,4):
        measured=not why
        pscore=passed/population if measured else None
        gap=abs(pscore*100-rule.score) if measured else None
        failcount=len(failures) if measured else None
        columns=', '.join(headers[i] for i in fields) if measured else ', '.join(rule.cols) if rule.cols else 'غير متوفر في التقرير (عمود المصدر)'
        reasons='؛ '.join(f'{k}: {v:,}' for k,v in ctr.items()) if measured and ctr else ('لا توجد مخالفات' if measured else 'تعذر القياس')
        action=rule.action if focused else ''
        # For high-scoring rules, keep notes empty but retain clickable failures.
        note=rule.note if focused else ''
        issue=issue_types[rule.n]
        status='تم القياس' if measured else f'{PENDING}: {why}'
        vals=[rule.ref,rule.importance,rule.attr,columns,rule.dim,rule.name,rule.description,rule.score/100,pscore,gap,population if measured else None,passed,failcount,0 if measured else None,reasons,action,issue,status,note]
        # Short notes and row heights that allow every line to be readable.
        line_count=max([1]+[len(textwrap.wrap(str(v),width=max(9,int(w*.95)))) for v,w in zip(vals,WIDTHS) if isinstance(v,str)])
        ws.row_dimensions[x].height=max(32,min(100,14*line_count+10))
        cells=[]
        for j,v in enumerate(vals):
            fill={'عالية':HIGH,'متوسطة':MEDIUM,'منخفضة':LOW}.get(rule.importance) if j==1 else None
            fmt='0.00%' if j in (7,8) else '0.00' if j==9 else '#,##0' if 10<=j<=13 else None
            link=loc(detail['sheet']) if j==12 and detail else None
            font=PY_FONT if j==8 and measured else BODY
            cells.append(xc(ws,v,font,fill,TEXT if j in (2,3,5,6,14,15,17,18) else CENTER,fmt,link))
        ws.append(cells)
    ws.close()
    write_cleansing_summary(wb,cleansing_cases,population,headers)
    # Each applicable failure has the original physical source row and identifying
    # columns. Equal rule tests share a detail sheet instead of duplicating rows.
    context_names=['code','externalName','externalName (Label)','effectiveStartDate',SCOPE_STATUS,SCOPE_CLASS,'Vacant','employeeClass','employmentType','employmentType (Picklist Label)']
    context_names += [h for l in range(1,7) for h in (code(l),label(l),typ(l))]
    for group in groups.values():
        fields=group['fields']; failures=group['failures']; ds=wb.create_sheet(group['sheet'])
        # Identifiers first, measured fields next, original row + reason, then context.
        id_index=hm.get(norm('code'))
        lead=list(dict.fromkeys(([id_index] if id_index is not None else [])+list(fields)))
        tail=([i for i in range(len(headers)) if i not in lead] if all_columns else
              list(dict.fromkeys(hm[norm(h)] for h in context_names if norm(h) in hm and hm[norm(h)] not in lead)))
        display=[headers[i] for i in lead]+['سبب المخالفة','رقم الصف في المصدر']+[headers[i] for i in tail]
        red={j for j,i in enumerate(lead) if i in fields}
        widths=[24 if i in fields else 18 for i in lead]+[43,17]+[25]*len(tail)
        prepare(ds,widths,f'{get_column_letter(len(lead)+1)}5')
        end=get_column_letter(min(8,len(display))); ds.merged_cells.add(f'A1:{end}1'); ds.merged_cells.add(f'A2:{end}2')
        ds.row_dimensions[1].height=26; ds.row_dimensions[2].height=30; ds.row_dimensions[4].height=34
        ds.append([xc(ds,' | '.join(group['ids'])+' — السجلات المخالفة',TITLE)])
        ds.append([xc(ds,f'{len(failures):,} سجل | الأعمدة الحمراء هي الحقول المقاسة. الفراغان في المستويات غير الإلزامية يحتاجان تحققًا من الانطباق قبل التعبئة.')])
        ds.append([xc(ds,'العودة إلى النتائج',link=loc(SUMMARY))])
        header(ds,display,red)
        ds.auto_filter.ref=f'A4:{get_column_letter(len(display))}{len(failures)+4}'
        # Compact styles are reused by openpyxl; preserve original cell values and formats.
        for (source_row,values,fmts),problem in failures:
            ds.append([xc(ds,values[i],fill=MEASURE_FILL if i in fields else None,align=RAW,fmt=fmts[i]) for i in lead]+
                      [xc(ds,problem),xc(ds,source_row,align=CENTER,fmt='#,##0')]+
                      [xc(ds,values[i],align=RAW,fmt=fmts[i]) for i in tail])
        ds.close()
        print(f'Detail {ds.title}: {len(failures):,} records ({", ".join(group["ids"])})',flush=True)
    write_cleansing_details(wb,cleansing_cases,headers,hm,all_columns)
    output=Path(output); output.parent.mkdir(parents=True,exist_ok=True)
    if output.resolve()==Path(source).resolve(): raise ValueError('لا يمكن استبدال ملف البيانات الأصلي.')
    wb.save(output)
    print(f'Finished: {output} | measured={sum(not r[2] for r in results)}/47',flush=True)
    return output


def choose_input():
    if INPUT_FILE: return Path(INPUT_FILE)
    try:
        from tkinter import Tk,filedialog
        root=Tk(); root.withdraw(); root.attributes('-topmost',True)
        name=filedialog.askopenfilename(title='اختر تقرير الوظائف الأصلي',filetypes=[('Excel','*.xlsx *.xlsm')]); root.destroy()
        if name: return Path(name)
    except Exception: pass
    raise ValueError('حدد ملف Excel الأصلي عند تشغيل السكربت.')


def main():
    p=argparse.ArgumentParser(description='التدقيق بعد اجتماع أرسلان؛ فلتر النشاط والفئات المعتمدة')
    p.add_argument('input',nargs='?',type=Path); p.add_argument('--output',type=Path)
    p.add_argument('--sheet',help='اسم ورقة البيانات عند اختلافه عن Position Report')
    p.add_argument('--all-columns',action='store_true',help='إظهار جميع أعمدة التقرير الأصلية في أوراق المخالفات')
    args=p.parse_args(); source=args.input or choose_input()
    output=args.output or source.with_name('Position_DQ_Audit_Cleansing.xlsx')
    build(source,output,args.sheet,args.all_columns)

if __name__=='__main__': main()
