# -*- coding: utf-8 -*-
"""Position Data Quality Audit — Arabic management report.
Run locally against the original Excel workbook; never changes the input.
Install: py -m pip install openpyxl
Optional for hidden-sheet navigation (Windows Excel): py -m pip install pywin32
"""
from pathlib import Path
from collections import Counter, defaultdict
import datetime as dt
import math
import re
import unicodedata as ud
import sys
import textwrap
from time import perf_counter

# ======================= EDIT THESE SETTINGS =======================
INPUT_FILE = Path(r"C:\Users\YOUR_NAME\Desktop\Position.xlsx")
OUTPUT_FOLDER = INPUT_FILE.parent
POSITION_SHEET = "Position Report"
RULES_SHEET = "Master DQ Rules"
MAPPING_SHEET = "Expected Mapping"  # optional documentation; registry below drives tests
POSITION_HEADER_ROW = 1
RULES_HEADER_ROW = 1
REPORT_AS_OF = "Not supplied"   # e.g. 2026-12-15; do not use today's date unless correct
ENABLE_HIDDEN_NAVIGATION = True  # optional approved Excel macro; fallback is hidden .xlsx tabs
# Reconstructed audit policy, NOT confirmed Informatica implementation.
VALIDITY_BLANKS_FAIL = True
CONDITIONAL_NA_AS_PASS = False
ALLOW_LANGUAGE_SPACES = True  # False tests literal letters only
# No inferred picklists: add only officially approved values, exact case.
APPROVED_PICKLISTS = {
    # "DQ_HR_052": {"Approved value 1", "Approved value 2"},
}
# Explicit primary columns; alternative candidates are measured separately.
JOB_TITLE_COLUMN = "Job Title (Classification) (Label)"
POSITION_TITLE_COLUMN = "externalName (Label)"
PAY_GRADE_VALIDITY_COLUMN = "(Employee Grade) Pay Grade ID"  # DQ_HR_074: confirmed by HRIS
PAY_GRADE_COMPLETENESS_COLUMN = "pay grade label"  # DQ_HR_073 explicitly checks label
# ===================================================================

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

DARK = "243B50"
WHITE = "FFFFFF"
BLACK = "000000"
PRIORITY = {"high":"EFD0D0", "medium":"F5D9B9", "low":"F7EDBD"}
EXCLUDED = {"cust_cust_level6_type", "cust_cs_payscalegroup", "standardhours"}
EXCLUDED_IDS = {50,51,89,90,91,92,93}
PICKLIST_IDS = {52,64,76,83,95}
PENDING = "PENDING"
PASS, FAIL, NA, UNKNOWN = "PASS", "FAIL", "N/A", "UNKNOWN"
BLANK = "Null / empty value"
STATUS_COL = "effectiveStatus"
REGULAR_COL = "regularTemporary (Picklist Label)"
CAREER_COL = "Career Level (Picklist Label)"

# Reuse style objects; never construct a new Font/Alignment for each raw cell.
BODY_FONT = Font(name='Calibri',size=11,color=BLACK)
BODY_ALIGN = Alignment(vertical='top',wrap_text=True)
HEADER_FONT = Font(name='Calibri',size=11,bold=True,color=WHITE)
HEADER_FILL = PatternFill('solid',fgColor=DARK)
HEADER_ALIGN = Alignment(vertical='center',wrap_text=True)
PRIORITY_FILLS = {key:PatternFill('solid',fgColor=value) for key,value in PRIORITY.items()}
STARTED = perf_counter()

def progress(message):
    elapsed = int(perf_counter()-STARTED)
    print(f"[{elapsed//60:02d}:{elapsed%60:02d}] {message}", flush=True)


def norm(x):
    return re.sub(r"\s+", " ", str(x or "").strip()).casefold()


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip()) or (isinstance(v,float) and math.isnan(v))


def sval(v):
    if blank(v): return ""
    if isinstance(v, bool): return str(v)
    if isinstance(v,float) and math.isfinite(v) and v.is_integer(): return str(int(v))
    return str(v).strip()


def label_norm(v):
    return re.sub(r"\s+", " ", ud.normalize("NFC", sval(v))).casefold()


def priority(v):
    x=norm(v)
    if "عالية" in x or x=="high": return "high"
    if "متوسطة" in x or x=="medium": return "medium"
    if "منخفضة" in x or x=="low": return "low"
    return ""


def percent(v):
    if blank(v): return None
    if isinstance(v,str):
        s=v.strip().replace("٪","%").replace(",","")
        if s.endswith("%"):
            try: z=float(s[:-1])/100; return z if 0<=z<=1 else None
            except ValueError: return None
        try: v=float(s)
        except ValueError: return None
    if isinstance(v,(int,float)) and not isinstance(v,bool):
        z=float(v) if 0<=v<=1 else float(v)/100
        return z if 0<=z<=1 else None
    return None


def ratio(a,b): return a/b if b else None

def pct(a,b): return f"{a/b:.1%}" if b else "N/A"

def rid(n): return f"DQ_HR_{n:03d}"

def codecol(l): return f"Level {l} (Code)"

def labelcol(l): return f"Level {l} (Label)"

def typecol(l): return f"Level {l} Type (Picklist Label)"


def specs():
    d={}
    def add(n,a,k,cols,alts=(),note=""):
        d[n]={"attr":a,"kind":k,"cols":tuple(cols),"alts":tuple(alts),"note":note}
    for l,a,nums in [(1,"businessUnit",(54,55,56)),(2,"division",(80,82,81)),(3,"department",(57,59,58)),(4,"cust_section",(70,71,72)),(5,"cust_Level5",(60,62,61)),(6,"cust_level6",(78,79,77))]:
        num,cond,one=nums
        add(num,a,"numeric",[codecol(l)])
        add(cond,a,"conditional",[codecol(l),labelcol(l)])
        add(one,a,"one_to_one",[codecol(l),labelcol(l)],note="Bidirectional across report rows; repeated labels across units or dates may be legitimate. Review before cleaning.")
    add(117,"businessUnit","conditional",[codecol(1),labelcol(1)],note="Potential duplicate of DQ_HR_055; retain separately, avoid double counting remediation.")
    for l,a,p,e in [(1,"cust_l1type",64,63),(2,"cust_l2type",52,53),(3,"cust_l3type",95,94),(4,"cust_l4type",76,75),(5,"cust_Level5_type",83,84)]:
        add(p,a,"picklist",[typecol(l)],note=f"Description names Level {l} Label but attribute indicates Type; verify reference domain and field.")
        add(e,a,"english",[typecol(l)])
    add(68,"jobTitle","complete",[JOB_TITLE_COLUMN],["Job Title (Classification) (externalCode)"],"Provisional mapping; code alternative is diagnostic only.")
    add(69,"jobTitle","arabic",[JOB_TITLE_COLUMN],["Job Title (Classification) (externalCode)"],"Check intended language/locale of the exported label.")
    for n,k in [(87,"arabic"),(88,"complete")]:
        add(n,"positionTitle",k,[POSITION_TITLE_COLUMN],[x for x in ("externalName","externalName (Label)") if x!=POSITION_TITLE_COLUMN],"Provisional mapping; compare both candidates and confirm intended locale.")
    grades=("pay grade label","(Employee Grade) Pay Grade ID","Employee Grade","Employee Grade (Label)","Employee Grade (Name)","Job Grade","Job Grade (Name)")
    add(73,"payGrade","active_complete",[PAY_GRADE_COMPLETENESS_COLUMN,STATUS_COL],note="Rule explicitly says pay grade label; active A/Active only.")
    add(74,"payGrade","pay_grade_english",[PAY_GRADE_VALIDITY_COLUMN],note="ID mapping confirmed by HRIS; letters-only logic remains pending change.")
    add(65,"regularTemporary","domain",[REGULAR_COL])
    add(66,"regularTemporary","active_complete",[REGULAR_COL,STATUS_COL])
    add(67,"regularTemporary","english",[REGULAR_COL])
    add(85,"cust_career_level","letters",[CAREER_COL],note="Name is the primary interpretation; description mentions personal names, likely generic text.")
    add(86,"cust_career_level","complete",[CAREER_COL])
    return d


def issues_language(v, kind):
    """Primary + additional detected patterns, not mutually exclusive."""
    s=sval(v)
    flags=[]
    if any(c.isdigit() for c in s): flags.append("Contains numerical characters")
    def is_ar(c): return ud.category(c).startswith("L") and "ARABIC" in ud.name(c,"")
    def is_en(c): return c.isascii() and c.isalpha()
    en=any(is_en(c) for c in s); ar=any(is_ar(c) for c in s)
    if kind in ("arabic","english"):
        if en and ar: flags.append("Mixed Arabic and English")
        elif kind=="arabic" and en: flags.append("English instead of Arabic")
        elif kind=="english" and ar: flags.append("Arabic instead of English")
        if any(c.isalpha() and not (is_en(c) or is_ar(c)) for c in s): flags.append("Other language characters")
    def permitted(c):
        if c==" " and ALLOW_LANGUAGE_SPACES: return True
        if kind=="arabic": return is_ar(c) or (ud.category(c).startswith("M") and "ARABIC" in ud.name(c,""))
        if kind=="english": return is_en(c)
        return c.isalpha() or ud.category(c).startswith("M")
    if any(not permitted(c) and not c.isalnum() and not c.isalpha() for c in s): flags.append("Special characters / whitespace")
    valid=all(permitted(c) for c in s) and any(c.isalpha() for c in s)
    if not valid and not flags: flags.append("Invalid character format")
    return valid,flags


def verdict(status,reason="",extra=(),affected=()):
    return (status,reason,tuple(extra),tuple(affected))


def evaluate(kind,cols,records,allowed=None):
    """One verdict per original source row, keyed by physical Excel row number."""
    # records: (Excel row number, values dict keyed by actual header)
    code_labels=defaultdict(set); label_codes=defaultdict(set)
    if kind=="one_to_one":
        for i,row in records:
            c,l=(row[x] for x in cols)
            if not blank(c) and not blank(l):
                code_labels[sval(c)].add(label_norm(l)); label_codes[label_norm(l)].add(sval(c))
    out={}
    for i,row in records:
        v=row[cols[0]]; a=cols[0]
        if kind=="active_complete":
            status=norm(row[cols[1]])
            if status in {"i","inactive"}: out[i]=verdict(NA,"Inactive position"); continue
            if status not in {"a","active"}: out[i]=verdict(UNKNOWN,"Unknown / blank effectiveStatus",affected=[cols[1]]); continue
        if kind=="conditional":
            if blank(row[cols[1]]):
                out[i]=verdict(PASS if CONDITIONAL_NA_AS_PASS else NA,"Supporting Label missing; condition not triggered",affected=[cols[1]]); continue
            out[i]=verdict(FAIL,"Code missing while Label exists",affected=[a]) if blank(v) else verdict(PASS); continue
        if kind=="one_to_one":
            l=row[cols[1]]
            if blank(v) or blank(l):
                out[i]=verdict(NA,"Code or Label missing; pair not assessable",affected=[x for x in cols if blank(row[x])]); continue
            f=[]
            if len(code_labels[sval(v)])>1: f.append("One Code mapped to multiple Labels")
            if len(label_codes[label_norm(l)])>1: f.append("One Label mapped to multiple Codes")
            out[i]=verdict(FAIL,f[0],f[1:],cols) if f else verdict(PASS); continue
        if blank(v):
            must_fail=kind in ("complete","active_complete") or VALIDITY_BLANKS_FAIL
            out[i]=verdict(FAIL if must_fail else NA,BLANK,affected=[a]); continue
        if kind in ("complete","active_complete"):
            out[i]=verdict(PASS); continue
        if kind=="numeric":
            ok=bool(re.fullmatch(r"[0-9]+",sval(v))) and not isinstance(v,bool)
            f=[]
            if not ok:
                text=sval(v)
                if any(c.isalpha() for c in text): f.append("Code contains letters")
                if any(c.isdigit() and not c.isascii() for c in text): f.append("Non-ASCII digits")
                if any(not c.isalnum() for c in text): f.append("Code contains symbols / decimal / whitespace")
                if not f: f.append("Non-digit code")
        elif kind=="pay_grade_english":
            s=sval(v)
            ok=bool(re.fullmatch(r"[A-Za-z]+",s)) and not isinstance(v,bool)
            _,f=issues_language(v,"english")
            if not ok and not f: f=["Invalid character format"]
            if not ok and re.fullmatch(r"[0-9]+",s):
                f=["Pay grade digits only"]
            elif not ok and re.fullmatch(r"[A-Za-z0-9]+",s) and any(c.isdigit() for c in s):
                f=["Pay grade letters and digits"]
        elif kind in ("english","arabic","letters"):
            ok,f=issues_language(v,kind)
        elif kind=="domain":
            ok=sval(v) in {"Regular","Temporary"}; f=[] if ok else ["Outside Regular / Temporary domain"]
        elif kind=="picklist":
            if allowed is None: raise ValueError("Missing approved picklist")
            ok=sval(v) in allowed; f=[] if ok else ["Outside approved picklist"]
        else: raise ValueError(kind)
        out[i]=verdict(PASS) if ok else verdict(FAIL,f[0],f[1:], [a])
    return out


def counts(result):
    c=Counter(v[0] for v in result.values()); return c[PASS],c[FAIL],c[NA],c[UNKNOWN]


def recommendation(kind,reason):
    if reason==BLANK: return "Check whether value is required; populate from authoritative source if required. Do not invent values."
    if "Code missing" in reason: return "Populate approved organizational Code using the verified Label and hierarchy."
    if kind=="one_to_one": return "Review organizational master, parent hierarchy, locale and effective date; correct only verified conflicts."
    if kind in ("arabic","english","letters"): return "Confirm intended language/format and source field; replace with approved value if genuinely invalid. Do not strip valid characters blindly."
    if kind=="numeric": return "Verify code format and approved identifier; preserve leading zeros. Correct only confirmed errors."
    if kind in ("domain","picklist"): return "Verify reference domain; replace with approved value only if confirmed invalid."
    return "Investigate source and correct only verified errors."


def header_map(headers):
    d={}
    for h in headers:
        if not h: continue
        k=norm(h)
        if k in d: raise ValueError(f"Duplicate header after normalization: {h}")
        d[k]=h
    return d


def find_sheet(wb, name):
    for s in wb:
        if norm(s.title)==norm(name): return s
    if norm(name) in {"position report", "postion report"}:
        for s in wb:
            if norm(s.title) in {"position report", "postion report"}: return s
    raise ValueError(f"Sheet '{name}' not found. Available: {', '.join(wb.sheetnames)}")


def read_data(ws, header_row):
    iterator=ws.iter_rows(min_row=header_row)
    first=next(iterator,None)
    if first is None: raise ValueError(f"Empty sheet: {ws.title}")
    heads=[str(c.value) if c.value is not None else "" for c in first]
    while heads and not heads[-1]: heads.pop()
    if not heads or any(not h for h in heads): raise ValueError(f"Missing column header in {ws.title}; check header row setting")
    header_map(heads)
    raw=[]; records=[]; formats=[]
    for no,rr in enumerate(iterator,header_row+1):
        vals=tuple(c.value for c in rr[:len(heads)])
        if not any(not blank(x) for x in vals): continue
        if no % 5000 == 0: progress(f'  Reading {ws.title}: source row {no:,}')
        raw.append(vals); records.append((no,dict(zip(heads,vals)))); formats.append(tuple(getattr(c,"number_format","General") for c in rr[:len(heads)]))
    return heads,raw,records,formats


def find_field(hm,*names,required=True):
    for n in names:
        if norm(n) in hm: return hm[norm(n)]
    if required: raise ValueError(f"Required column not found: {' / '.join(names)}")
    return None


def read_rules(wb):
    hs,_,recs,_=read_data(find_sheet(wb,RULES_SHEET),RULES_HEADER_ROW); hm=header_map(hs)
    fields={"ref":find_field(hm,"Ref.","Ref","Rule Ref."),"attr":find_field(hm,"Attributes","Attribute"),"name":find_field(hm,"Name","Rule Name"),"desc":find_field(hm,"Description"),"imp":find_field(hm,"الأهمية","Importance"),"kind":find_field(hm,"Rule Type"),"last":find_field(hm,"Last Result","Informatica Last Result"),"date":find_field(hm,"Last Result Date"),"dataset":find_field(hm,"DataSet","Data Set",required=False)}
    result=[]; seen=set()
    for _,r in recs:
        if fields['dataset'] and norm(r[fields['dataset']])!="position": continue
        m=re.fullmatch(r"DQ_HR_(\d+)",sval(r[fields['ref']]),re.I)
        if not m: continue
        n=int(m.group(1))
        if n in seen: raise ValueError(f"Duplicate rule in source: {rid(n)}")
        seen.add(n); d={k:r[v] for k,v in fields.items() if v}; d.update(n=n,ref=rid(n)); result.append(d)
    if not result: raise ValueError("No Position rules found in Master DQ Rules.")
    return sorted(result,key=lambda r:({"high":0,"medium":1,"low":2}.get(priority(r['imp']),3),r['n']))


# ===================== Arabic management output =====================
SUMMARY = 'نتائج القواعد'
HEADER_ROW = 4
FAIL_COL = 13
NA_COL = 14
# Conditional completeness is presented on the full source population for
# comparison; non-triggered rows remain explicitly separate from real failures.
CONDITIONAL_REPORT_ALL_ROWS = True

AR_REASONS = {
    BLANK: 'صفوف فارغة',
    'Contains numerical characters': 'قيم تحتوي على أرقام',
    'Mixed Arabic and English': 'قيم تجمع بين العربية والإنجليزية',
    'English instead of Arabic': 'قيم بالإنجليزية بدلاً من العربية',
    'Arabic instead of English': 'قيم بالعربية بدلاً من الإنجليزية',
    'Other language characters': 'حروف من لغات أخرى',
    'Special characters / whitespace': 'قيم بها رموز أو مسافات غير مسموحة',
    'Invalid character format': 'صيغة غير مطابقة',
    'Code contains letters': 'أكواد تحتوي على حروف',
    'Non-ASCII digits': 'أكواد تحتوي على أرقام غير إنجليزية',
    'Code contains symbols / decimal / whitespace': 'أكواد بها رموز أو فواصل عشرية أو مسافات',
    'Non-digit code': 'أكواد غير رقمية',
    'Outside Regular / Temporary domain': 'قيم غير دائم أو مؤقت (Regular / Temporary)',
    'Outside approved picklist': 'قيم خارج القائمة المعتمدة',
    'One Code mapped to multiple Labels': 'صفوف فيها كود مرتبط بأكثر من مسمى',
    'One Label mapped to multiple Codes': 'صفوف فيها مسمى مرتبط بأكثر من كود',
    'Code missing while Label exists': 'الكود فارغ والمسمى معبأ',
    'Supporting Label missing; condition not triggered': 'المسمى فارغ؛ الشرط لا ينطبق',
    'Code or Label missing; pair not assessable': 'الكود أو المسمى فارغ؛ لا يمكن قياس الربط',
    'Inactive position': 'وظائف غير نشطة',
    'Unknown / blank effectiveStatus': 'حالة الوظيفة فارغة أو غير معروفة',
    'Pay grade digits only': 'درجات مكونة من أرقام فقط',
    'Pay grade letters and digits': 'درجات تجمع بين الحروف الإنجليزية والأرقام',
}
AR_DIM = {'validity':'الصلاحية','completeness':'الاكتمال','consistency':'الاتساق','accuracy':'الدقة','uniqueness':'عدم التكرار'}
AR_IMP = {'high':'عالية','medium':'متوسطة','low':'منخفضة'}
ORG_ATTRS = {'cust_l1type','cust_l2type','cust_l3type','cust_l4type','cust_level5_type',
             'cust_cust_level6_type','cust_level5','cust_level6'}
OTHER_ORG_ATTRS = {'businessunit','division','department','cust_section'}
ORG_NOTE = ('تتأثر النتائج بإدخال بيانات الهيكل التنظيمي يدوياً من فريق OD. '
            'يجري إعداد طلب تغيير (BRD)، ووفق إفادة محمد قد يستدعي اعتماده إعادة صياغة القواعد. '
            'لا يتم تعديلها قبل الاعتماد النهائي.')
PAY_NOTE = ('بحسب إفادة HRIS، القياس على Pay Grade ID وليس المسمى. '
            'القاعدة لا تقبل الأرقام رغم أن الدرجات المعتمدة تشمل 16 وM10. '
            'يجري التنسيق لتعديلها لتقبل الحروف الإنجليزية والأرقام (0–9).')
MISSING_DESCRIPTION = {
  50: ('اكتمال مجموعة سلم الأجور','يجب ألا تكون قيمة مجموعة سلم الأجور فارغة.'),
  51: ('صيغة مجموعة سلم الأجور','يجب أن تحتوي على حروف إنجليزية وأرقام فقط.'),
  89: ('صلاحية نوع المستوى السادس','يجب أن تكون القيمة من القائمة المعتمدة للمستوى السادس؛ يلزم تحديد القائمة والحقل.'),
  90: ('لغة نوع المستوى السادس','يجب أن تحتوي القيمة على حروف إنجليزية فقط.'),
  91: ('اكتمال ساعات العمل الأسبوعية','يجب ألا تكون ساعات العمل الأسبوعية فارغة.'),
  92: ('ساعات العمل الأسبوعية','القيمة الافتراضية لساعات العمل الأسبوعية هي 40 ساعة.'),
  93: ('صيغة ساعات العمل الأسبوعية','الوصف يمنع الرموز والأرقام رغم أن الحقل رقمي؛ يلزم تأكيد الشرط.'),
}


def ar_reason(reason):
    return AR_REASONS.get(reason, reason)


def rule_ar(r, sp):
    """Plain Arabic restatement of supplied Position rule descriptions."""
    n=r['n']; attr=sval(r['attr'])
    if n in MISSING_DESCRIPTION: return MISSING_DESCRIPTION[n]
    if not sp or norm(attr)!=norm(sp['attr']):
        # Unknown rules are never silently translated or evaluated as a different rule.
        return sval(r['name']), sval(r['desc'])
    k=sp['kind']; cols=sp['cols']; m=re.match(r'Level (\d)',cols[0]); level=m.group(1) if m else None
    if k=='numeric': return f'صيغة كود المستوى {level}', 'يجب أن يحتوي الكود على أرقام فقط.'
    if k=='conditional': return f'اكتمال كود المستوى {level} عند وجود المسمى', 'إذا كان المسمى معبأً، يجب ألا يكون الكود فارغاً.'
    if k=='one_to_one': return f'ربط كود ومسمى المستوى {level}', 'يجب أن يرتبط كل كود بمسمى واحد وكل مسمى بكود واحد.'
    if k=='picklist': return f'القيم المعتمدة للمستوى {level}', 'تقتصر القيم على القائمة المعتمدة للمستوى؛ يلزم تأكيد النوع أو المسمى المقصود.'
    if k=='english' and level: return f'لغة نوع المستوى {level}', 'يجب أن تحتوي القيمة على حروف إنجليزية فقط.'
    if n==68: return 'اكتمال المسمى الوظيفي','يجب ألا يكون المسمى الوظيفي فارغاً.'
    if n==69: return 'لغة المسمى الوظيفي','يجب أن يحتوي المسمى الوظيفي على حروف عربية فقط.'
    if n==87: return 'لغة مسمى الوظيفة','يجب أن يحتوي مسمى الوظيفة على حروف عربية فقط.'
    if n==88: return 'اكتمال مسمى الوظيفة','يجب ألا يكون مسمى الوظيفة فارغاً.'
    if n==73: return 'اكتمال مسمى الدرجة الوظيفية','يجب تعبئة مسمى الدرجة الوظيفية للوظائف النشطة.'
    if n==74: return 'صيغة كود الدرجة الوظيفية','الشرط الحالي: حروف إنجليزية فقط، دون أرقام.'
    if n==65: return 'نوع التوظيف المعتمد','يقبل الحقل Regular أو Temporary فقط.'
    if n==66: return 'اكتمال نوع التوظيف','يجب تعبئة نوع التوظيف للوظائف النشطة.'
    if n==67: return 'لغة نوع التوظيف','يجب أن تحتوي القيمة على حروف إنجليزية فقط.'
    if n==85: return 'صيغة المستوى المهني','يجب ألا يحتوي على أرقام أو رموز خاصة.'
    if n==86: return 'اكتمال المستوى المهني','يجب ألا يكون المستوى المهني فارغاً.'
    return sval(r['name']), sval(r['desc'])


def percent_text(a,b):
    return f'{100*a/b:.2f}%' if b else 'لا ينطبق'


def conditional_patterns(cols,records,res):
    """The four mutually exclusive completeness patterns for Code and Label."""
    result=Counter()
    for i,row in records:
        cb,lb=blank(row[cols[0]]),blank(row[cols[1]])
        result[(cb,lb)]+=1
    return result


def detailed_reasons(res,sp,cols,records):
    failures=[(i,v) for i,v in res.items() if v[0]==FAIL]
    primary=Counter(v[1] for i,v in failures)
    extra=Counter(k for i,v in failures for k in set(v[2]) if k!=v[1])
    parts=[]
    if primary:
        parts.extend(f'{ar_reason(k)}: {n:,}' for k,n in primary.most_common())
    else: parts.append('لا توجد مخالفات للشرط')
    if extra:
        parts.append('أسباب إضافية في بعض الصفوف نفسها: '+ '، '.join(f'{ar_reason(k)}: {n:,}' for k,n in extra.most_common()))
    if sp['kind']=='one_to_one' and failures:
        rowmap=dict(records)
        for reason,j,name in [('One Code mapped to multiple Labels',0,'الأكواد المختلفة المتعارضة'),('One Label mapped to multiple Codes',1,'المسميات المختلفة المتعارضة')]:
            vals={sval(rowmap[i][cols[j]]) if j==0 else label_norm(rowmap[i][cols[j]])
                  for i,v in failures if reason==v[1] or reason in v[2]}
            if vals: parts.append(f'{name}: {len(vals):,}')
    if sp['kind'] in ('conditional','one_to_one'):
        b=conditional_patterns(cols,records,res)
        # Count only actual pair patterns, do not infer that the two blanks coincide.
        if b[(True,True)]: parts.append(f'الصفوف الفارغة في العمودين: {b[(True,True)]:,}')
        if b[(False,True)]: parts.append(f'كود دون مسمى: {b[(False,True)]:,}')
        if sp['kind']=='one_to_one' and b[(True,False)]: parts.append(f'مسمى دون كود: {b[(True,False)]:,}')
    elif counts(res)[2]:
        cs=Counter(v[1] for v in res.values() if v[0]==NA)
        parts.append('خارج الشرط: '+ '، '.join(f'{ar_reason(k)}: {n:,}' for k,n in cs.most_common()))
    u=counts(res)[3]
    if u: parts.append(f'{u:,} صفاً لم يُقيّم بسبب حالة غير معروفة')
    return '؛ '.join(parts)+'.'


def diagnostic_notes(r,sp,cols,records,res,old,score):
    """Show independently calculated denominator/logic alternatives, never choose
    a hypothesis just because it fits the old published percentage."""
    n=r['n']; attr=norm(r['attr']); p,f,na,u=counts(res); total=len(records)
    k=sp['kind']; notes=[]; scenarios=[]
    def scenario(label,a,b):
        if b: scenarios.append((label,a/b))
    def candidates_note():
        # Only describe a numerical hypothesis if the current result actually
        # differs and the alternative was independently calculated from raw rows.
        if old is None or score is None or abs(score-old)*100<=1: return
        close=[(label,v,abs(v-old)*100) for label,v in scenarios if abs(v-old)*100<=0.5 and abs(v-score)>0.000001]
        if close:
            items='؛ '.join(f'{label}: {v:.2%} (فارق {gap:.2f} نقطة)' for label,v,gap in sorted(close,key=lambda t:t[2]))
            notes.append('تفسير محتمل لتقارب نتيجة Informatica: '+items+'. يحتاج تأكيد منطق القاعدة.')

    if k=='conditional':
        b=conditional_patterns(cols,records,res)
        if CONDITIONAL_REPORT_ALL_ROWS and not CONDITIONAL_NA_AS_PASS:
            notes.append(f'على الإجمالي: {p:,}/{total:,} = {percent_text(p,total)}؛ وعلى المنطبق فقط: {percent_text(p,p+f)}.')
            if na: notes.append(f'خارج الشرط: {na:,} (منها {b[(True,True)]:,} فارغة في العمودين)، وليست مخالفات.')
            if old is not None and na:
                gap=abs(p/total-old)*100
                if gap<=0.1: notes.append(f'فارق {gap:.2f} نقطة عن Informatica؛ يرجّح احتساب الفراغات ضمن الإجمالي.')
                else: notes.append('اختلاف القياس قد يرتبط بنطاق البيانات أو طريقة التعامل مع الفراغات.')
    elif k=='one_to_one':
        # Test one-way vs two-way independently on populated pairs.
        only_code=sum(v[0]==PASS or (v[0]==FAIL and 'One Code mapped to multiple Labels' not in (v[1],*v[2])) for v in res.values())
        only_label=sum(v[0]==PASS or (v[0]==FAIL and 'One Label mapped to multiple Codes' not in (v[1],*v[2])) for v in res.values())
        if p+f:
            notes.append(f'الربط بالاتجاهين: {percent_text(p,p+f)}؛ كود إلى مسمى فقط: {percent_text(only_code,p+f)}؛ مسمى إلى كود فقط: {percent_text(only_label,p+f)}.')
            if na:
                notes.append(f'على الإجمالي: {percent_text(p,total)}؛ اعتبار الحالات خارج الشرط مجتازة: {percent_text(p+na,total)}.')
                scenario('احتساب خارج الشرط كمجتازة',p+na,total)
                scenario('القسمة على كامل السجلات',p,total)
                scenario('كود إلى مسمى فقط على الإجمالي',only_code,total)
                scenario('مسمى إلى كود فقط على الإجمالي',only_label,total)
            scenario('اتجاه كود إلى مسمى فقط',only_code,p+f)
            scenario('اتجاه مسمى إلى كود فقط',only_label,p+f)
            notes.append('قد يتكرر المسمى بشكل طبيعي في وحدات أو تواريخ مختلفة.')
    elif k=='active_complete':
        notes.append(f'القياس للنشطة فقط: {percent_text(p,p+f)}؛ القسمة على الإجمالي: {percent_text(p,total)}؛ اعتبار غير النشطة مجتازة: {percent_text(p+na,total)}.')
        scenario('القسمة على إجمالي السجلات',p,total)
        scenario('اعتبار غير النشطة مجتازة',p+na,total)
    elif k in ('numeric','english','arabic','letters','domain','picklist','pay_grade_english'):
        b=sum(blank(row[cols[0]]) for _,row in records)
        np=sum(res[i][0]==PASS for i,row in records if not blank(row[cols[0]]))
        nf=sum(res[i][0]==FAIL for i,row in records if not blank(row[cols[0]]))
        if b:
            notes.append(f'القيم المعبأة فقط: {percent_text(np,np+nf)}؛ باحتساب الفراغات: {percent_text(np,total)} (عددها {b:,}).')
            scenario('قياس القيم المعبأة فقط',np,np+nf)
            scenario('احتساب الفراغات ضمن الإجمالي',np,total)
        if k=='pay_grade_english':
            new_ok=sum(not blank(row[cols[0]]) and not isinstance(row[cols[0]],bool) and bool(re.fullmatch(r'[A-Za-z0-9]+',sval(row[cols[0]]))) for _,row in records)
            notes.append(f'بعد تطبيق الشرط المقترح تجريبياً: {new_ok:,}/{total:,} = {percent_text(new_ok,total)}؛ {total-new_ok:,} صفاً غير مطابق (منها {b:,} فارغاً). غير معتمد بعد.')
    if n in (68,69,87,88):
        # Alternative field tests are disclosed here, not substituted for the primary.
        hm=header_map(records[0][1].keys())
        alts=[]
        for alt in sp['alts']:
            ac=resolve_cols([alt],hm)
            if not ac or ac==cols: continue
            ap,af,an,au=counts(evaluate(k,ac,records))
            alts.append(f'{ac[0]}: {percent_text(ap,ap+af)}')
            scenario(f'اختبار العمود {ac[0]}',ap,ap+af)
        notes.append('مطابقة الحقل واللغة تحتاج تأكيداً من HRIS.'+ (' قياس الأعمدة البديلة: '+ '؛ '.join(alts)+'.' if alts else ''))
    candidates_note()
    if n==73: notes.append('الوصف يشترط مسمى الدرجة للوظائف النشطة؛ تم قياسه على المسمى وليس ID المستخدم في 074.')
    if n==74: notes.append(PAY_NOTE)
    if n==117: notes.append('تبدو القاعدة مكررة للقاعدة 055؛ يلزم التأكد قبل تكرار أعمال المعالجة.')
    if attr in ORG_ATTRS: notes.append(ORG_NOTE)
    elif attr in OTHER_ORG_ATTRS: notes.append('مرتبط بالهيكل التنظيمي؛ يلزم تأكيد شمول الحقل بطلب تغيير الهيكل.')
    if score is not None and old is not None and abs(score-old)*100>1 and not any('تفسير محتمل' in x for x in notes):
        notes.append(f'الفارق {abs(score-old)*100:.2f} نقطة؛ يلزم تأكيد نطاق البيانات ومنطق القاعدة.')
    return '\n'.join(notes)


def resolve_cols(cols,hm):
    return tuple(hm[norm(x)] for x in cols) if all(norm(x) in hm for x in cols) else None


def assess_status(r,sp,hm):
    a=norm(r['attr']); n=r['n']
    if a in EXCLUDED or n in EXCLUDED_IDS: return None,'لم تُقَس: العمود غير متوفر'
    if not sp: return None,'لم تُقَس: منطق القاعدة غير محدد'
    if a!=norm(sp['attr']): return None,'لم تُقَس: مطابقة الحقل تحتاج تأكيداً'
    cols=resolve_cols(sp['cols'],hm)
    if cols is None: return None,'لم تُقَس: العمود غير متوفر'
    if sp['kind']=='picklist' and r['ref'] not in APPROVED_PICKLISTS:
        return cols,'لم تُقَس: القائمة المعتمدة غير متوفرة'
    return cols,'تم القياس'


# Compact Arabic summary and streaming raw records.
from openpyxl.styles import Border, Side
from openpyxl.worksheet.dimensions import ColumnDimension

WHITE_FILL=PatternFill('solid',fgColor='FFFFFF')
MEASURE_FILL=PatternFill('solid',fgColor='FF6666')
MEASURE_HEADER=PatternFill('solid',fgColor='B91C1C')
SMALL_FONT=Font(name='Arial',size=10,color='000000')
HEAD_FONT=Font(name='Arial',size=10,bold=True,color='FFFFFF')
TITLE_FONT=Font(name='Arial',size=14,bold=True,color='000000')
LINK_FONT=Font(name='Arial',size=10,color='000000',bold=True,underline='single')
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)
TEXT_ALIGN=Alignment(horizontal='right',vertical='center',wrap_text=True)
RAW_ALIGN=Alignment(vertical='center')
HEADER_BG=PatternFill('solid',fgColor='243B50')
SUMMARY_HEADERS=['رقم القاعدة','الأهمية','الحقل (Attribute)','الأعمدة المقاسة','نوع القاعدة','اسم القاعدة','وصف القاعدة','تاريخ آخر نتيجة','نتيجة Informatica','نتيجة Python','السجلات المقيمة','السجلات المجتازة','السجلات المخالفة','خارج الشرط','لم تُقيّم','أسباب المخالفات / الحالات','حالة القياس','الملاحظات']
SUMMARY_WIDTHS=[17,11,24,31,12,24,31,14,15,13,12,12,12,12,11,42,25,53]


def cell(ws,value,*,font=None,fill=None,align=None,fmt=None,link=None,style=None):
    c=WriteOnlyCell(ws,value=value)
    if isinstance(value,str): c.data_type='s'
    if style is not None: c._style=style
    if font: c.font=font
    if fill: c.fill=fill
    if align: c.alignment=align
    if fmt: c.number_format=fmt
    if link: c.hyperlink=Hyperlink(ref='A1',location=link,display=str(value))
    return c


def set_widths(ws,widths):
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w


def header_cells(ws,heads,red=()):
    return [cell(ws,h,font=HEAD_FONT,fill=MEASURE_HEADER if j in red else HEADER_BG,align=CENTER) for j,h in enumerate(heads)]


def rows_height(vals,widths):
    # Moderate row heights; allow wrapping but avoid the huge fixed heights of the old export.
    lines=1
    for val,w in zip(vals,widths):
        if val is None or not isinstance(val,str): continue
        estimated=sum(max(1,len(textwrap.wrap(line,width=max(9,int(w*1.16)),break_long_words=True))) for line in val.split('\n'))
        lines=max(lines,estimated)
    return max(23,min(105,lines*13+5))


def write_summary(wb,report,total):
    ws=wb.create_sheet(SUMMARY); ws.sheet_view.rightToLeft=True; ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=85; ws.freeze_panes='E5'; set_widths(ws,SUMMARY_WIDTHS)
    ws.sheet_format.defaultRowHeight=23; ws.row_dimensions[1].height=24; ws.row_dimensions[2].height=20; ws.row_dimensions[3].height=20; ws.row_dimensions[4].height=30
    for row,stop in [(1,'R1'),(2,'R2'),(3,'R3')]: ws.merged_cells.add(f'A{row}:{stop}')
    tested=sum(x['res'] is not None for x in report)
    ws.append([cell(ws,'جودة بيانات الوظائف | نتائج القواعد',font=TITLE_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,f'{len(report)} قاعدة | {tested} تم قياسها | {len(report)-tested} لم تُقَس | {total:,} سجل. نتائج Python مبنية على وصف القواعد، وليست نتائج Informatica المعتمدة.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,'نتائج القواعد الشرطية: الاجتياز ÷ إجمالي السجلات للمقارنة؛ الحالات خارج الشرط ليست مخالفات. لفتح التفاصيل المخفية استخدم النسخة الداعمة للماكرو أو إظهار الورقة يدوياً.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append(header_cells(ws,SUMMARY_HEADERS)); ws.auto_filter.ref=f'A4:R{4+len(report)}'
    for j,x in enumerate(report,5):
        vals=x['vals']; ws.row_dimensions[j].height=rows_height(vals,SUMMARY_WIDTHS)
        result=[]
        for i,v in enumerate(vals,1):
            fmt='0.00%' if i in (9,10) else ('dd/mm/yyyy' if i==8 and isinstance(v,(dt.date,dt.datetime)) else ('#,##0' if 11<=i<=15 and isinstance(v,int) else None))
            link=None
            if i==FAIL_COL and x['failed']:
                link=f"'{x['ref']}'!A1"
            elif i==NA_COL and x['detail_na']:
                link=f"'{x['ref']}'!A1"
            fill=PRIORITY_FILLS.get(x['priority']) if i==2 else None
            result.append(cell(ws,v,font=LINK_FONT if link else SMALL_FONT,fill=fill,align=TEXT_ALIGN if i in (3,4,6,7,16,17,18) else CENTER,fmt=fmt,link=link))
        ws.append(result)
    ws.close()


def raw_cell(ws,value,fmt,red,cache):
    # Preserve original value and numeric/date formatting; measured blanks must
    # still be emitted as styled red cells. Avoid interpreting strings as formulas.
    literal=isinstance(value,str) and (value.startswith('=') or value in ERROR_CODES)
    if not red and not literal and (not fmt or fmt=='General'): return value
    key=(red,fmt or 'General')
    if key not in cache:
        t=WriteOnlyCell(ws)
        if red: t.fill=MEASURE_FILL; t.font=SMALL_FONT; t.alignment=RAW_ALIGN
        if fmt and fmt!='General': t.number_format=fmt
        cache[key]=t._style
    return cell(ws,value,style=cache[key])


def add_detail(wb,x,headers,raw,formats):
    ws=wb.create_sheet(x['ref']); ws.sheet_state='hidden'; ws.sheet_view.rightToLeft=True; ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=90; ws.freeze_panes='B5'
    cols=x['cols']; res=x['res']; hm=header_map(headers)
    # Put the measured columns immediately beside the Position code. Preserve
    # every source column exactly once and every source value unchanged.
    code=hm.get(norm('code')); leading=list(dict.fromkeys(([code] if code else [])+list(cols)))
    idx=[headers.index(h) for h in leading]+[i for i,h in enumerate(headers) if h not in leading]
    ordered=[headers[i] for i in idx]
    nlead=len(leading); measured_idx={j for j,h in enumerate(ordered) if h in cols}
    details=[(i,v) for i,v in res.items() if v[0]==FAIL or (x['detail_na'] and v[0]==NA)]
    if len(details)>1048572 or len(headers)+3>16384: raise ValueError(f'{x["ref"]}: Excel worksheet limit exceeded')
    # Keep the reasons visible before the remaining raw columns.
    display=ordered[:nlead]+['حالة السجل','سبب المخالفة / الحالة','رقم الصف في المصدر']+ordered[nlead:]
    ws.sheet_format.defaultRowHeight=17; ws.row_dimensions[1].height=23; ws.row_dimensions[2].height=20; ws.row_dimensions[3].height=18; ws.row_dimensions[4].height=32
    widths=[20 if h in cols else 15 for h in ordered[:nlead]]+[15,45,14]+[16]*(len(ordered)-nlead)
    set_widths(ws,widths); ws.auto_filter.ref=f'A4:{get_column_letter(len(display))}{4+len(details)}'
    ws.merged_cells.add('A1:F1'); ws.merged_cells.add('A2:F2')
    ws.append([cell(ws,f'{x["ref"]} | تفاصيل السجلات',font=TITLE_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,f'{x["failed"]:,} مخالفة للشرط'+(f' | {x["detail_na"]:,} خارج الشرط (تؤثر على نتيجة الإجمالي)' if x['detail_na'] else '')+' | الأعمدة الحمراء هي التي تم قياسها.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,'العودة إلى النتائج',font=LINK_FONT,align=TEXT_ALIGN,link=f"'{SUMMARY}'!A1")])
    ws.append(header_cells(ws,display,measured_idx))
    cache={}
    for j,(i,v) in enumerate(details,1):
        values=raw[i]; fmts=formats[i]; row=[]
        for z,p in enumerate(idx):
            if z==nlead:
                reason='؛ '.join(ar_reason(k) for k in (v[1],*v[2]) if k)
                if v[0]==NA and x['detail_na'] and len(cols)==2:
                    # Directly verify whether both measured columns are blank.
                    cb=blank(values[headers.index(cols[0])]); lb=blank(values[headers.index(cols[1])])
                    if cb and lb: reason='العمودان فارغان؛ الشرط لا ينطبق'
                    elif lb: reason='المسمى فارغ والكود معبأ؛ الشرط لا ينطبق'
                row.extend([cell(ws,'مخالف' if v[0]==FAIL else 'خارج الشرط',font=SMALL_FONT),cell(ws,reason,font=SMALL_FONT),i])
            row.append(raw_cell(ws,values[p],fmts[p],z in measured_idx,cache))
        if nlead==len(idx):
            row.extend([cell(ws,'مخالف' if v[0]==FAIL else 'خارج الشرط',font=SMALL_FONT),cell(ws,'؛ '.join(ar_reason(k) for k in (v[1],*v[2]) if k),font=SMALL_FONT),i])
        ws.append(row)
        if j%5000==0 or j==len(details): progress(f'  {x["ref"]}: {j:,}/{len(details):,}')
    ws.close()
    return len(details)


def export_audit(input_path):
    progress('قراءة ملف المصدر...')
    src=load_workbook(input_path,read_only=True,data_only=True)
    try:
        headers,raw,records,fmts=read_data(find_sheet(src,POSITION_SHEET),POSITION_HEADER_ROW)
        rules=read_rules(src)
    finally: src.close()
    if not records: raise ValueError('لا توجد بيانات في تقرير الوظائف.')
    hm=header_map(headers); total=len(records); registry=specs(); report=[]
    raw_by_row={i:v for (i,_),v in zip(records,raw)}; formats_by_row={i:v for (i,_),v in zip(records,fmts)}
    missing=(set(registry)|EXCLUDED_IDS)-{r['n'] for r in rules}
    if missing: progress('تنبيه: قواعد غير موجودة في قائمة المصدر: '+', '.join(rid(n) for n in sorted(missing)))
    for i,r in enumerate(rules,1):
        progress(f'[{i}/{len(rules)}] {r["ref"]}')
        n=r['n']; attr=sval(r['attr']); sp=registry.get(n); old=percent(r['last']); pk=priority(r['imp'])
        cols,status=assess_status(r,sp,hm); name,desc=rule_ar(r,sp)
        score=p=f=na=u=eval_n=None; detail_na=0; res=None; notes=''; reason=''
        if status=='تم القياس':
            res=evaluate(sp['kind'],cols,records,APPROVED_PICKLISTS.get(r['ref']))
            p,f,na,u=counts(res); assert p+f+na+u==total
            eval_n=p+f
            if sp['kind']=='conditional' and CONDITIONAL_REPORT_ALL_ROWS and not CONDITIONAL_NA_AS_PASS:
                score=ratio(p,total); detail_na=na
            else: score=ratio(p,p+f)
            reason=detailed_reasons(res,sp,cols,records)
            notes=diagnostic_notes(r,sp,cols,records,res,old,score)
            if not eval_n: status='لا سجلات ينطبق عليها الشرط' if na else 'لم تُقَس: لا سجلات قابلة للتقييم'
        else:
            u=total
            if cols:
                b=sum(blank(row[cols[0]]) for _,row in records)
                reason=f'{b:,} صفاً فارغاً (ملاحظة فقط، لا تُحسب كمخالفة).'
            if norm(attr) in ORG_ATTRS: notes=ORG_NOTE
            if n==74: notes=PAY_NOTE
        displayed_cols=', '.join(cols or (sp['cols'] if sp and norm(attr)==norm(sp['attr']) else ())) or 'غير محدد'
        vals=[r['ref'],AR_IMP.get(pk,sval(r['imp'])),attr,displayed_cols,AR_DIM.get(norm(r['kind']),sval(r['kind'])),name,desc,r['date'],old,score,eval_n,p,f,na,u,reason,status,notes]
        report.append(dict(vals=vals,ref=r['ref'],priority=pk,cols=cols,res=res,status=status,failed=f or 0,detail_na=detail_na))
    out=Path(OUTPUT_FOLDER); out.mkdir(parents=True,exist_ok=True)
    dest=out/'Position_DQ_Audit_AR.xlsx'
    if dest.resolve()==Path(input_path).resolve() or dest.with_suffix('.xlsm').resolve()==Path(input_path).resolve(): raise ValueError('ملف النتائج يجب أن يكون مختلفاً عن ملف المصدر.')
    wb=Workbook(write_only=True); write_summary(wb,report,total)
    detail=[x for x in report if x['failed'] or x['detail_na']]
    progress(f'تصدير {len(detail)} ورقة تفاصيل مخفية...')
    for j,x in enumerate(detail,1):
        progress(f'[{j}/{len(detail)}] {x["ref"]}')
        assert add_detail(wb,x,headers,raw_by_row,formats_by_row)==x['failed']+x['detail_na']
    tmp=dest.with_name(dest.stem+'.partial.xlsx')
    try:
        progress('حفظ ملف النتائج...'); wb.save(tmp); tmp.replace(dest)
    except BaseException:
        if tmp.exists(): tmp.unlink()
        raise
    progress(f'تم حفظ النتائج: {dest} | {len(rules)} قاعدة | {len(detail)} ورقة تفاصيل مخفية')
    return dest

# Desktop Excel cannot follow a standard link into a hidden worksheet.
# Optional approved VBA copy uses self-links and unhides the selected detail tab.
# The plain xlsx remains hidden and can be navigated after manually unhiding.
VBA = r'''
Option Explicit
Private Sub OpenRule(ByVal Sh As Object, ByVal c As Range)
    Dim ref As String, ws As Worksheet
    On Error GoTo Failed
    If Sh.Index <> 1 Or c.Row < 5 Then Exit Sub
    If c.Column <> 13 And c.Column <> 14 Then Exit Sub
    If c.Hyperlinks.Count = 0 Then Exit Sub
    If Not IsNumeric(c.Value2) Then Exit Sub
    If c.Value2 <= 0 Then Exit Sub
    ref = CStr(Sh.Cells(c.Row, 1).Value2)
    If Not ref Like "DQ_HR_*" Then Exit Sub
    Set ws = Me.Worksheets(ref)
    ws.Visible = xlSheetVisible
    ws.Activate
    ws.Range("A4").Select
    Exit Sub
Failed:
    MsgBox "Could not open rule details: " & Err.Description, vbExclamation
End Sub
Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    If Sh.Index = 1 Then OpenRule Sh, Target.Range
End Sub
Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    If Target.CountLarge <> 1 Or Sh.Index <> 1 Then Exit Sub
    If Target.Row < 5 Then Exit Sub
    If Target.Column <> 13 And Target.Column <> 14 Then Exit Sub
    If Target.Hyperlinks.Count = 0 Then Exit Sub
    Cancel = True
    OpenRule Sh, Target
End Sub
Private Sub HideDetails()
    Dim ws As Worksheet
    For Each ws In Me.Worksheets
        If ws.Name Like "DQ_HR_*" Then ws.Visible = xlSheetHidden
    Next ws
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.Index = 1 Then HideDetails
End Sub
Private Sub Workbook_Open()
    Me.Worksheets(1).Activate
    HideDetails
End Sub
'''


def create_macro_variant(xlsx):
    if not ENABLE_HIDDEN_NAVIGATION: return None
    if sys.platform!='win32':
        progress('الملف العادي يحتوي على تفاصيل مخفية؛ فتحها يدوياً عبر إظهار الورقة.')
        return None
    try: import win32com.client
    except ImportError:
        progress('pywin32 غير متوفر؛ ملف xlsx جاهز، ويمكن إظهار التفاصيل يدوياً.')
        return None
    app=book=None; target=xlsx.with_suffix('.xlsm')
    try:
        progress('إنشاء نسخة Excel تدعم فتح التفاصيل المخفية عند الضغط...')
        app=win32com.client.DispatchEx('Excel.Application'); app.Visible=False; app.DisplayAlerts=False
        book=app.Workbooks.Open(str(xlsx.resolve()),UpdateLinks=0,ReadOnly=False)
        book.VBProject.VBComponents.Item(book.CodeName).CodeModule.AddFromString(VBA)
        ws=book.Worksheets(1); addresses=[]
        for i in range(1,ws.Hyperlinks.Count+1):
            h=ws.Hyperlinks.Item(i)
            if h.Range.Column in (FAIL_COL,NA_COL) and 'DQ_HR_' in h.SubAddress: addresses.append(h.Range.Address)
        for address in addresses:
            c=ws.Range(address); value=int(c.Value2); c.Hyperlinks.Delete()
            ws.Hyperlinks.Add(Anchor=c,Address='',SubAddress=f"'{ws.Name}'!{address}",TextToDisplay=str(value))
            c.Value2=value; c.Font.Color=0; c.Font.Underline=2; c.Font.Bold=True
        ws.Activate(); book.SaveAs(str(target.resolve()),FileFormat=52)
        progress(f'تم حفظ نسخة الماكرو: {target}'); return target
    except Exception as e:
        progress(f'تعذر إنشاء نسخة الماكرو ({e}). استخدم xlsx وأظهر الأوراق يدوياً؛ لم تُغيّر إعدادات الأمان.')
        return None
    finally:
        if book is not None:
            try: book.Close(SaveChanges=False)
            except Exception: pass
        if app is not None:
            try: app.Quit()
            except Exception: pass


def main():
    path=Path(INPUT_FILE).expanduser()
    if not path.is_file(): raise FileNotFoundError(f'عدّل INPUT_FILE في أعلى السكربت: {path}')
    dest=export_audit(path); macro=create_macro_variant(dest)
    progress(f'انتهى. افتح: {macro or dest}')

if __name__=='__main__': main()
