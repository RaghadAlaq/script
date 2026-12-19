# -*- coding: utf-8 -*-
"""Position Data Quality Audit — approved-position population.
Run: python Position_DQ_Audit_Testing.py [original.xlsx]
Install if needed: py -m pip install openpyxl
Reads the original workbook without modifying it. Native Excel hyperlinks;
all detail sheets are visible and no macros or Excel automation are needed.
"""
from pathlib import Path
from collections import Counter, defaultdict
import datetime as dt
import math
import re
import unicodedata as ud
import sys
import argparse
import textwrap
from time import perf_counter

# ======================= EDIT THESE SETTINGS =======================
INPUT_FILE = None  # Or Path(r"C:\Users\YOUR_NAME\Desktop\Position.xlsx")
OUTPUT_FOLDER = None  # Defaults to the source workbook folder.
# Confirmed current audit population. Change EXPECTED_SCOPE_COUNT only when
# the business confirms a different snapshot count. No deduplication or date
# filter: the approved population was verified against report rows.
EXPECTED_SCOPE_COUNT = 12977  # observed current report; warning only
BUSINESS_REPORTED_COUNT = 12976
SCOPE_STATUS_HEADER = "effectiveStatus"
SCOPE_CLASS_HEADER = "employeeClass (Picklist Label)"
SCOPE_STATUS_VALUES = {"a"}
SCOPE_CLASS_VALUES = {"employees", "civil services"}
POSITION_SHEET = "Position Report"
RULES_SHEET = "Master DQ Rules"
MAPPING_SHEET = "Expected Mapping"  # optional documentation; registry below drives tests
POSITION_HEADER_ROW = 1
RULES_HEADER_ROW = 1
REPORT_AS_OF = "Not supplied"   # e.g. 2026-12-15; do not use today's date unless correct
# Native links cannot reliably open hidden sheets. Details are deliberately visible.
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

DARK = "0B2F86"
WHITE = "FFFFFF"
BLACK = "000000"
PRIORITY = {"high":"EFD0D0", "medium":"F5D9B9", "low":"F7EDBD"}
# Confirmed by stakeholders: source attributes are not available in the Position Report.
# No report labels, codes or surrogate fields may substitute for these IDQ inputs.
EXCLUDED = {"jobtitle","positiontitle","paygrade","regulartemporary",
            "cust_career_level","cust_cust_level6_type","cust_cs_payscalegroup","standardhours"}
EXCLUDED_IDS = {50,51,65,66,67,68,69,73,74,85,86,87,88,89,90,91,92,93}
SOURCE_MISSING_STATUS = 'لم تُقَس: عمود المصدر في IDQ غير متوفر بالتقرير'
SOURCE_MISSING_NOTE = 'بحسب إفادة الفريق، يتم القياس على عمود في قاعدة البيانات غير متوفر في تقرير الوظائف الحالي؛ يلزم توفير مستخرج من المصدر الفعلي وتأكيد منطق IDQ. لم تُستخدم أعمدة بديلة.' 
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
    return re.sub(r"\s+", " ", str("" if x is None else x).strip()).casefold()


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
HEADER_ROW = 3
FAIL_COL = 14
NA_COL = 15
UNKNOWN_COL = 16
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
ORG_NOTE = ('إدخال بيانات الهيكل يدوياً من OD قد يؤثر على النتيجة. يجري إعداد BRD؛ وبحسب إفادة محمد قد تُعاد صياغة القواعد بعد الاعتماد النهائي فقط.')
PAY_NOTE = ('HRIS: القياس على Pay Grade ID. درجات مثل 16 وM10 صحيحة، ويجري تعديل القاعدة لقبول الحروف الإنجليزية والأرقام؛ التعديل غير معتمد بعد.')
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
        notes.append(f'تم القياس على الوظائف المعتمدة النشطة فقط: {p:,}/{p+f:,} = {percent_text(p,p+f)}.')
        # Entire input to this function has already been restricted to the approved population.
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
    if n==85: notes.append('أكواد Career Level الواردة من الأعمال: 4، 7، MCS، MG، EX. القياس الحالي على المسمى؛ يلزم تأكيد عمود الكود والمنطق قبل تعديل القاعدة.')
    if n==117: notes.append('تبدو القاعدة مكررة للقاعدة 055؛ يلزم التأكد قبل تكرار أعمال المعالجة.')
    if attr in ORG_ATTRS: notes.append(ORG_NOTE)
    elif attr in OTHER_ORG_ATTRS: notes.append('مرتبط بالهيكل التنظيمي؛ يلزم تأكيد شمول الحقل بطلب تغيير الهيكل.')
    if score is not None and old is not None and abs(score-old)*100>1 and not any('تفسير محتمل' in x for x in notes):
        notes.append(f'الفارق بعد تطبيق النطاق المعتمد: {abs(score-old)*100:.2f} نقطة؛ يلزم تأكيد تاريخ البيانات ومنطق القاعدة.')
    return '\n'.join(notes)


def resolve_cols(cols,hm):
    return tuple(hm[norm(x)] for x in cols) if all(norm(x) in hm for x in cols) else None


def assess_status(r,sp,hm):
    a=norm(r['attr']); n=r['n']
    if a in EXCLUDED or n in EXCLUDED_IDS: return None,SOURCE_MISSING_STATUS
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
LINK_FONT=Font(name='Arial',size=10,color='0563C1',bold=True,underline='single')
GREY_FILL=PatternFill('solid',fgColor='E1E1E1')
GREY_FONT=Font(name='Arial',size=10,color='555555')
GREEN_FILL=PatternFill('solid',fgColor='B3EB71')
GREEN_FONT=Font(name='Arial',size=10,bold=True,color='245313')
NOTE_FONT=Font(name='Arial',size=10,color='8C3030')
SUMMARY_BORDER=Border(bottom=Side(style='thin',color='C6CDD4'),left=Side(style='thin',color='E1E5EA'))
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)
TEXT_ALIGN=Alignment(horizontal='right',vertical='center',wrap_text=True)
RAW_ALIGN=Alignment(vertical='center')
HEADER_BG=PatternFill('solid',fgColor='0B2F86')
SUMMARY_HEADERS=['رقم القاعدة','الأهمية','الحقل (Attribute)','الأعمدة المقاسة','نوع القاعدة','اسم القاعدة','وصف القاعدة','تاريخ آخر نتيجة','نتيجة Informatica','نتيجة Python','الفرق (نقطة مئوية)','السجلات المقيمة','السجلات المجتازة','السجلات المخالفة (اضغط للانتقال)','خارج الشرط','لم تُقيّم','أسباب المخالفات / الحالات','حالة القياس','الملاحظات']
SUMMARY_WIDTHS=[17,10,23,29,12,23,32,14,15,13,13,12,12,14,12,11,44,23,57]


def cell(ws,value,*,font=None,fill=None,align=None,fmt=None,link=None,style=None,border=None):
    c=WriteOnlyCell(ws,value=value)
    if isinstance(value,str): c.data_type='s'
    if style is not None: c._style=style
    if font: c.font=font
    if fill: c.fill=fill
    if align: c.alignment=align
    if fmt: c.number_format=fmt
    if border: c.border=border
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
    return max(27,min(130,lines*12+6))


def write_summary(wb,report,scope):
    ws=wb.create_sheet(SUMMARY); ws.sheet_view.rightToLeft=True; ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=85; ws.freeze_panes='E4'; set_widths(ws,SUMMARY_WIDTHS)
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.sheet_format.defaultRowHeight=23; ws.row_dimensions[1].height=24;ws.row_dimensions[2].height=30;ws.row_dimensions[3].height=34
    for row in (1,2):ws.merged_cells.add(f'A{row}:S{row}')
    tested=sum(x['status']=='تم القياس' for x in report)
    ws.append([cell(ws,'جودة بيانات الوظائف | نتائج القواعد',font=TITLE_FONT,align=TEXT_ALIGN)])
    subtitle=(f'{len(report)} قاعدة | {tested} تم قياسها | {len(report)-tested} لم تُقَس | '
              f'{scope["included"]:,} سجل مطابق للنطاق من {scope["source"]:,} (Active + Employees / Civil Services) | '
              f'خارج نطاق التدقيق: {scope["excluded"]:,}؛ العدد المبلغ سابقاً: {BUSINESS_REPORTED_COUNT:,}. الفرق بالنقاط المئوية؛ القواعد الشرطية تُحسب على إجمالي النطاق عند الاقتضاء. نتائج Python مبنية على وصف القواعد.')
    ws.append([cell(ws,subtitle,font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append(header_cells(ws,SUMMARY_HEADERS)); ws.auto_filter.ref=f'A3:S{3+len(report)}'
    for j,x in enumerate(report,4):
        vals=x['vals']; ws.row_dimensions[j].height=rows_height(vals,SUMMARY_WIDTHS)
        assessed=x['status']=='تم القياس'
        result=[]
        for i,v in enumerate(vals,1):
            fmt=('0.00%' if i in (9,10) else
                 '0.00' if i==11 else
                 'dd/mm/yyyy' if i==8 and isinstance(v,(dt.date,dt.datetime)) else
                 '#,##0' if 12<=i<=16 and isinstance(v,int) else None)
            link=None
            if i==FAIL_COL and x['failed']:link=f"'{x['ref']}'!A1"
            elif i==NA_COL and x['detail_na']:link=f"'{x['ref']}_NA'!A1"
            elif i==UNKNOWN_COL and x['detail_unknown']:link=f"'{x['ref']}_UNKNOWN'!A1"
            elif i==11 and x.get('testing_row'):link=f"'{TEST_SHEET}'!A{x['testing_row']}"
            fill=GREY_FILL if not assessed else PRIORITY_FILLS.get(x['priority']) if i==2 else GREEN_FILL if i==18 else WHITE_FILL
            font=LINK_FONT if link else GREY_FONT if not assessed else GREEN_FONT if i==18 else NOTE_FONT if i==19 and x['gap'] is not None and x['gap']>=10 else SMALL_FONT
            result.append(cell(ws,v,font=font,fill=fill,align=TEXT_ALIGN if i in (3,4,6,7,17,18,19) else CENTER,fmt=fmt,link=link,border=SUMMARY_BORDER))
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


def add_detail(wb,x,headers,raw,formats,which):
    suffix={FAIL:'',NA:'_NA',UNKNOWN:'_UNKNOWN'}[which]
    ws=wb.create_sheet(x['ref']+suffix)
    ws.sheet_view.rightToLeft=True;ws.sheet_view.showGridLines=False;ws.sheet_view.zoomScale=90
    cols=x['cols'];res=x['res'];hm=header_map(headers)
    code=hm.get(norm('code'))
    leading=list(dict.fromkeys(([code] if code else [])+list(cols)))
    idx=[headers.index(h) for h in leading]+[i for i,h in enumerate(headers) if h not in leading]
    ordered=[headers[i] for i in idx];nlead=len(leading)
    details=[(i,v) for i,v in res.items() if v[0]==which]
    if len(details)>1048572 or len(headers)+3>16384:raise ValueError(f'{x["ref"]}: Excel worksheet limit exceeded')
    display=ordered[:nlead]+['حالة السجل','سبب المخالفة / الحالة','رقم الصف في المصدر']+ordered[nlead:]
    ws.freeze_panes=f'{get_column_letter(min(nlead+1,5))}5'
    measured_idx={j for j,h in enumerate(leading) if h in cols}
    widths=[23 if h in cols else 15 for h in ordered[:nlead]]+[15,45,14]+[16]*(len(ordered)-nlead)
    ws.sheet_format.defaultRowHeight=19;ws.row_dimensions[1].height=23;ws.row_dimensions[2].height=24;ws.row_dimensions[3].height=18;ws.row_dimensions[4].height=32
    set_widths(ws,widths);ws.auto_filter.ref=f'A4:{get_column_letter(len(display))}{4+len(details)}'
    end=get_column_letter(min(8,len(display)))
    ws.merged_cells.add(f'A1:{end}1');ws.merged_cells.add(f'A2:{end}2')
    title={FAIL:'السجلات المخالفة',NA:'السجلات خارج شرط القاعدة',UNKNOWN:'السجلات التي لم تُقيّم'}[which]
    state={FAIL:'مخالف',NA:'خارج الشرط',UNKNOWN:'لم يُقيّم'}[which]
    ws.append([cell(ws,f'{x["ref"]} | {title}',font=TITLE_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,f'{len(details):,} سجلًا ضمن نطاق الوظائف المعتمدة. الأعمدة الحمراء هي الأعمدة المقاسة؛ القيم الأصلية محفوظة.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,'العودة إلى النتائج',font=LINK_FONT,align=TEXT_ALIGN,link=f"'{SUMMARY}'!A1")])
    ws.append(header_cells(ws,display,measured_idx))
    cache={}
    for j,(i,v) in enumerate(details,1):
        values=raw[i];fmts=formats[i]
        reason='؛ '.join(ar_reason(k) for k in (v[1],*v[2]) if k)
        if which==NA and len(cols)==2 and x['kind'] in ('conditional','one_to_one'):
            cb=blank(values[headers.index(cols[0])]);lb=blank(values[headers.index(cols[1])])
            if cb and lb:reason='العمودان فارغان؛ الشرط لا ينطبق'
            elif lb:reason='المسمى فارغ والكود معبأ؛ الشرط لا ينطبق'
            elif cb:reason='الكود فارغ والمسمى معبأ؛ لا يمكن قياس الربط'
        prefix=[raw_cell(ws,values[p],fmts[p],z in measured_idx,cache) for z,p in enumerate(idx[:nlead])]
        extra=[cell(ws,state,font=SMALL_FONT,align=CENTER),cell(ws,reason,font=SMALL_FONT,align=TEXT_ALIGN),cell(ws,i,font=SMALL_FONT,align=CENTER,fmt='#,##0')]
        tail=[raw_cell(ws,values[p],fmts[p],False,cache) for p in idx[nlead:]]
        ws.append(prefix+extra+tail)
        if j%5000==0 or j==len(details):progress(f'  {ws.title}: {j:,}/{len(details):,}')
    ws.close()
    return len(details)


def filter_approved_population(headers,records,expected_count):
    hm=header_map(headers)
    status=find_field(hm,SCOPE_STATUS_HEADER); cls=find_field(hm,SCOPE_CLASS_HEADER)
    active=[(i,row) for i,row in records if norm(row[status]) in SCOPE_STATUS_VALUES]
    active_dist=Counter(norm(row[cls]) or '(blank)' for _,row in active)
    approved=[(i,row) for i,row in active if norm(row[cls]) in SCOPE_CLASS_VALUES]
    scope=dict(source=len(records),active=len(active),included=len(approved),excluded=len(records)-len(approved),
               employees=active_dist['employees'],civil_services=active_dist['civil services'])
    progress(f'إجمالي التقرير: {scope["source"]:,} | النشطة: {scope["active"]:,}')
    progress(f'النشطة Employees: {scope["employees"]:,} | النشطة Civil Services: {scope["civil_services"]:,}')
    progress(f'نطاق التدقيق المعتمد: {scope["included"]:,} | خارج النطاق: {scope["excluded"]:,}')
    if not approved:raise ValueError('لم يُعثر على أي سجل يطابق النطاق. تحقق من العمودين والفئات.')
    if scope['included']!=expected_count:
        breakdown='؛ '.join(f'{c}: {n:,}' for c,n in sorted(active_dist.items()))
        progress(f'تنبيه: عدد السجلات الفعلي {scope["included"]:,} يختلف عن المتوقع {expected_count:,}؛ سيستمر القياس على جميع الصفوف المطابقة للنطاق. توزيع الفئات النشطة: {breakdown}.')
    return approved,scope


# ===================== Alternative hypothesis testing =====================
# No fitting arbitrary date ranges or subsets to the published score.
# Candidates are predefined reproducible changes to measurement semantics.
TEST_SHEET = 'اختبار الفروقات'
TEST_THRESHOLD = 10.0

def parse_test_date(v):
    if isinstance(v,dt.datetime):return v.date()
    if isinstance(v,dt.date):return v
    s=sval(v)
    for fmt in ('%Y-%m-%d','%d/%m/%Y','%d-%m-%Y','%Y-%m-%d %H:%M:%S','%d/%m/%Y %H:%M:%S'):
        try:return dt.datetime.strptime(s,fmt).date()
        except ValueError:pass
    try:return dt.datetime.fromisoformat(s).date()
    except (ValueError,TypeError):return None

def build_test_scopes(records,hm,refdate):
    """Every scope has explicit instructions and contains original row indices."""
    n=len(records); indices=tuple(range(n)); scopes=[]; seen={}
    status=hm.get(norm(SCOPE_STATUS_HEADER)); cls=hm.get(norm(SCOPE_CLASS_HEADER))
    a=[norm(x[1][status]) in SCOPE_STATUS_VALUES for x in records]
    c=[norm(x[1][cls]) in SCOPE_CLASS_VALUES for x in records]
    def add(steps,ids,cost=0,risk=''):
        ids=tuple(ids)
        if not ids:return
        # Identical candidate populations are equivalent; preserve the simpler instructions.
        if ids in seen:
            old=seen[ids]
            if cost<old['cost']:
                old.update(steps=steps,cost=cost,risk=risk)
            return
        item=dict(steps=steps,ids=ids,cost=cost,risk=risk)
        seen[ids]=item;scopes.append(item)
    active=[i for i in indices if a[i]]
    approved=[i for i in indices if a[i] and c[i]]
    classes=[i for i in indices if c[i]]
    ascope=f'{status} = A'
    cscope=f'{cls} = Employees أو Civil Services'
    add(f'فلتر {ascope}؛ و{cscope}.',approved,0)
    add('أزل جميع الفلاتر؛ استخدم جميع صفوف التقرير.',indices,1)
    add(f'فلتر {ascope} فقط؛ دون فلتر الفئة.',active,1)
    add(f'فلتر {cscope} فقط؛ دون فلتر الحالة.',classes,2,'نطاق مختلف عن المعتمد')
    add(f'فلتر {status} = I فقط؛ دون فلتر الفئة.',[i for i in indices if norm(records[i][1][status])=='i'],3,'غير النشطة فقط؛ فرضية ضعيفة')
    for value,label in [('employees','Employees'),('civil services','Civil Services')]:
        ids=[i for i in indices if norm(records[i][1][cls])==value]
        add(f'فلتر {cls} = {label} فقط؛ دون فلتر الحالة.',ids,3,'فئة واحدة فقط؛ غير مؤكد')
        add(f'فلتر {ascope}؛ و{cls} = {label} فقط.',[i for i in ids if a[i]],2,'فئة واحدة فقط؛ غير مؤكد')
    # Vacancy / budget are named business filters, never arbitrary value subsets.
    for name in ('vacant','Budgeted Position'):
        h=hm.get(norm(name))
        if not h:continue
        for label,values in [('TRUE',{'true','yes','1','y'}),('FALSE',{'false','no','0','n'})]:
            ids=[i for i in indices if norm(records[i][1][h]) in values]
            actual=sorted({str(records[i][1][h]) for i in ids})
            if not actual:continue
            vtext=' أو '.join(actual)
            add(f'فلتر {h} = {vtext} فقط؛ أزل باقي الفلاتر.',ids,3,'فلتر إضافي غير مؤكد')
            add(f'فلتر {ascope}؛ و{cscope}؛ و{h} = {vtext}.',[i for i in ids if a[i] and c[i]],3,'فلتر إضافي غير مؤكد')
    date=hm.get(norm('effectiveStartDate'));key=hm.get(norm('code'))
    if date:
        dates=[parse_test_date(row[date]) for _,row in records]
        cutoff=parse_test_date(refdate)
        dated=[i for i in indices if dates[i] is not None]
        def dated_scopes(ids,base,penalty):
            add(base,ids,penalty,'تقريب من التقرير الحالي؛ ليس مستخرجاً تاريخياً')
            add(base+f' ثم فلتر {ascope}.',[i for i in ids if a[i]],penalty+1,'تقريب من التقرير الحالي؛ ليس مستخرجاً تاريخياً')
            add(base+f' ثم فلتر {ascope}؛ و{cscope}.',[i for i in ids if a[i] and c[i]],penalty+1,'تقريب من التقرير الحالي؛ ليس مستخرجاً تاريخياً')
        def latest(ids,base,penalty):
            if not key:return
            groups=defaultdict(list)
            for i in ids:
                v=sval(records[i][1][key])
                if v:groups[v].append(i)
            keep=[]
            for g in groups.values():
                last=max(dates[i] for i in g)
                keep.extend(i for i in g if dates[i]==last)
            keep.sort()
            steps=base+f' استبعد {key} الفارغ؛ لكل {key} احتفظ بكل صفوف أكبر تاريخ في {date} (احتفظ بالتعادل).'
            dated_scopes(keep,steps,penalty)
        latest(dated,f'أزل الفلاتر؛ استبعد {date} الفارغ أو غير الصالح.',3)
        if cutoff:
            ids=[i for i in dated if dates[i]<=cutoff]
            base=f'أزل الفلاتر؛ فلتر {date} حتى {cutoff:%d/%m/%Y} شاملاً (استبعد التاريخ الفارغ أو غير الصالح).'
            dated_scopes(ids,base,2)
            latest(ids,base,4)
    return scopes

def test_value(v,kind,variant,allowed):
    if blank(v):return False
    s=sval(v)
    en=lambda c:c.isascii() and c.isalpha()
    ar=lambda c:ud.category(c).startswith('L') and 'ARABIC' in ud.name(c,'')
    if variant=='base':
        if kind=='numeric':return not isinstance(v,bool) and bool(re.fullmatch(r'[0-9]+',s))
        if kind=='english':return issues_language(v,'english')[0]
        if kind=='picklist':return s in allowed
    if variant=='raw':
        return (not isinstance(v,str) or v==s) and test_value(v,kind,'base',allowed)
    if variant=='strict':return bool(re.fullmatch(r'[A-Za-z]+',s))
    if variant=='latin':return any(c.isalpha() for c in s) and all(c==' ' or (c.isalpha() and 'LATIN' in ud.name(c,'')) for c in s)
    if variant=='en_digits':return bool(re.fullmatch(r'[A-Za-z0-9 ]+',s))
    if variant=='en_symbols':return any(en(c) for c in s) and all(en(c) or c in " -/()&.,'" for c in s)
    if variant=='contains_en':return any(en(c) for c in s)
    if variant=='no_arabic':return not any(ar(c) for c in s)
    if variant=='arabic':return issues_language(v,'arabic')[0]
    if variant=='unicode_digits':return not isinstance(v,bool) and bool(s) and all(c.isdecimal() for c in s)
    if variant=='excel_numeric':return isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v)
    if variant=='parse_numeric':
        if isinstance(v,bool):return False
        try:return math.isfinite(float(s))
        except (ValueError,OverflowError):return False
    if variant=='contains_digit':return any(c.isdigit() for c in s)
    if variant=='nonblank':return True
    if variant=='case_insensitive':return label_norm(v) in {label_norm(x) for x in allowed}
    raise ValueError((kind,variant))

TEST_PREDICATES={
    'numeric':[('base','أرقام إنجليزية فقط (0–9) بعد إزالة الفراغات الطرفية',0),('raw','أرقام إنجليزية فقط دون إزالة الفراغات الطرفية',1),('unicode_digits','أرقام عشرية بأي لغة فقط',1),('excel_numeric','نوع الخلية رقمي فعلياً (ISNUMBER)',2),('parse_numeric','قابلة للتحويل إلى رقم',2),('contains_digit','تحتوي على رقم واحد على الأقل',3),('nonblank','معبأة فقط، بغض النظر عن الصيغة',3)],
    'english':[('base','حروف إنجليزية A–Z/a–z ومسافات داخلية فقط بعد إزالة الفراغات الطرفية',0),('strict','حروف إنجليزية فقط دون مسافات داخلية',1),('raw','حروف إنجليزية ومسافات داخلية دون إزالة الفراغات الطرفية؛ الفراغات الطرفية مخالفة',1),('latin','حروف لاتينية ومسافات فقط',1),('en_digits','حروف إنجليزية وأرقام ومسافات فقط',2),('en_symbols','حروف إنجليزية ومسافات ورموز الترقيم -/()&.,\' فقط',2),('contains_en','تحتوي على حرف إنجليزي واحد على الأقل',3),('no_arabic','لا تحتوي على حروف عربية',3),('arabic','حروف عربية فقط مع المسافات (عكس اللغة المعلنة)',5),('nonblank','معبأة فقط، بغض النظر عن الصيغة',3)],
    'picklist':[('base','القيمة ضمن القائمة المعتمدة المحددة في السكربت (مطابقة تامة بعد إزالة الفراغات الطرفية)',0),('case_insensitive','القيمة ضمن القائمة المعتمدة بعد توحيد حالة الأحرف والمسافات',1)]
}
TOKEN_NULLS={'null','none','nan','n/a','na','غير محدد','غير متوفر','-'}

def test_columns(n,sp,hm,cols):
    """Primary and explicitly related alternate report columns only."""
    out=[(cols,0,'')]
    m=re.match(r'Level (\d+)',cols[0],re.I)
    if not m:return out
    l=int(m.group(1));k=sp['kind']
    if len(cols)==1:
        if k in ('english','picklist'):
            cands=[(f'Level {l} Type (Picklist Code)',1), (f'Level {l} Type (Code)',1),
                   (f'Level {l} (Label)',4),(f'Level {l} (Code)',4),
                   (f'Parent Position Level {l} Type (Picklist Label)',4)]
        else:
            cands=[(f'Level {l} (Label)',4),(f'Parent Position Level {l} (Code)',4)]
        for h,cost in cands:
            x=hm.get(norm(h))
            if x and (x,) not in [a[0] for a in out]:
                out.append(((x,),cost,'تغيير إلى عمود بديل غير مؤكد'))
    else:
        pair=resolve_cols([f'Parent Position Level {l} (Code)',f'Parent Position Level {l} (Label)'],hm)
        if pair and pair!=cols:out.append((pair,5,'أعمدة الوظيفة الأم؛ بديل ضعيف'))
    return out

def best_hypothesis(r,sp,cols,records,hm,baseline,old,scopes):
    """Return exactly one closest numerical candidate. No production data changed."""
    best=None; tried=0
    def offer(s,columns,condition,p,f,na,mode,cost,risk='',null_text=False,invert=False):
        nonlocal best,tried
        if mode=='exclude':num,den=p,p+f; blank_step='استبعد الحالات غير القابلة للقياس من المقام.'
        elif mode=='fail':num,den=p,p+f+na;blank_step='أدخل الحالات غير القابلة للقياس في المقام دون البسط.'
        else:num,den=p+na,p+f+na;blank_step='اعتبر الحالات غير القابلة للقياس مجتازة وأدخلها في البسط والمقام.'
        if den<=0:return
        if invert:
            num=den-num
            blank_step+=' اعرض نسبة غير المجتازة بدلاً من الاجتياز (اختبار عكس المقياس فقط).'
        score=num/den;gap=abs(score-old)*100
        risks='؛ '.join(x for x in (s['risk'],risk,'اعتبار الحالات خارج الشرط مجتازة غير مؤكد' if mode=='pass' and na else '', 'عكس المقياس ليس نتيجة اجتياز' if invert else '', 'عينة صغيرة؛ لا تعمم' if den<100 or den<len(records)*.05 else '') if x)
        totalcost=s['cost']+cost+int(null_text)+int(invert)*5+int(mode=='pass')
        rank=(round(gap,10),totalcost,-den,condition)
        tried+=1
        if best is None or rank<best['rank']:
            target=', '.join(columns)
            steps=(f'1. {s["steps"]}\n'
                   f'2. استخدم {target}. {condition}\n'
                   f'3. {"اعتبر NULL / None / NaN / N/A / NA / - / غير محدد / غير متوفر فراغاً (بعد إزالة المسافات الطرفية وتوحيد حالة الأحرف). " if null_text else ""}{blank_step}\n'
                   f'4. {num:,} ÷ {den:,} × 100 = {score:.2%}.' )
            best=dict(score=score,gap=gap,num=num,den=den,steps=steps,risk=risks,rank=rank)
    kind=sp['kind']
    for columns,ccost,crisk in test_columns(r['n'],sp,hm,cols):
        if kind in TEST_PREDICATES:
            vals=[row[columns[0]] for _,row in records]
            allowed=APPROVED_PICKLISTS.get(r['ref'])
            for variant,desc,pcost in TEST_PREDICATES[kind]:
                cache={}; flags=[]
                for v in vals:
                    token=isinstance(v,str) and norm(v) in TOKEN_NULLS
                    key=(type(v).__name__,sval(v),v if variant=='raw' and isinstance(v,str) else None)
                    if key not in cache:cache[key]=0 if blank(v) else 1 if test_value(v,kind,variant,allowed) else 2
                    f=cache[key];flags.append(f+2 if token and f else f)
                for sc in scopes:
                    cs=Counter(flags[i] for i in sc['ids'])
                    for tok in (False,True) if cs[3]+cs[4] else (False,):
                        p,f,b=(cs[1],cs[2],cs[0]+cs[3]+cs[4]) if tok else (cs[1]+cs[3],cs[2]+cs[4],cs[0])
                        for mode in ('fail','exclude','pass'):
                            cond='عدّ الصفوف غير الفارغة المطابقة: '+desc+'. الفراغ = قيمة مفقودة أو نص خالٍ أو مسافات فقط.'
                            offer(sc,columns,cond,p,f,b,mode,ccost+pcost,crisk+('؛ شرط بديل غير مؤكد' if pcost>=2 else ''),tok)
                            # Inverted interpretation only for baseline predicate, primary source.
                            if variant=='base' and ccost==0 and not tok:
                                offer(sc,columns,cond,p,f,b,mode,ccost+pcost,crisk,False,True)
        elif kind=='conditional':
            vs=[(not blank(row[columns[0]]),not blank(row[columns[1]])) for _,row in records]
            for sc in scopes:
                counts2=Counter(vs[i] for i in sc['ids'])
                both=counts2[True,True];code_only=counts2[True,False];label_only=counts2[False,True];none=counts2[False,False]
                opts=[
                    (both,label_only,code_only+none,'إذا كان المسمى معبأً، عدّ الصف مجتازاً عند تعبئة الكود؛ المسمى الفارغ خارج الشرط.',0),
                    (both,code_only,label_only+none,'إذا كان الكود معبأً، عدّ الصف مجتازاً عند تعبئة المسمى؛ الكود الفارغ خارج الشرط.',2),
                    (both+none,code_only+label_only,0,'عدّ الصف مجتازاً إذا كان العمودان معبأين معاً أو فارغين معاً؛ عمود واحد فارغ مخالفة.',2),
                    (both,code_only+label_only+none,0,'عدّ الصف مجتازاً إذا كان العمودان معبأين فقط.',2)]
                for p,f,na,cond,cost in opts:
                    for mode in ('exclude','fail','pass'):
                        offer(sc,columns,cond,p,f,na,mode,ccost+cost,crisk+('؛ اتجاه/شرط بديل غير مؤكد' if cost else ''))
                    if cost==0 and ccost==0:
                        offer(sc,columns,cond,p,f,na,'fail',cost,crisk,False,True)
        elif kind=='one_to_one':
            level=int(re.match(r'Level (\d+)',cols[0],re.I).group(1))
            parent_prefix='Parent Position ' if norm(columns[0]).startswith('parent position ') else ''
            parent=hm.get(norm(f'{parent_prefix}Level {level-1} (Code)')) if level>1 else None
            for sc in scopes:
                for grouped in (False,True) if parent else (False,):
                    for exact in (False,True):
                        # Aggregate row occurrences for each pair; no row duplication or arbitrary removals.
                        pairs=Counter(); missing=0
                        for i in sc['ids']:
                            row=records[i][1];cv,lv=(row[c] for c in columns)
                            if blank(cv) or blank(lv):missing+=1;continue
                            g=sval(row[parent]) if grouped else ''
                            ck=sval(cv);lk=sval(lv) if exact else label_norm(lv)
                            pairs[g,ck,lk]+=1
                        c2l=defaultdict(set);l2c=defaultdict(set)
                        for g,c,l in pairs:c2l[g,c].add(l);l2c[g,l].add(c)
                        for direction,phrase,dcost in (
                            ('both','كل كود له مسمى واحد وكل مسمى له كود واحد',0),
                            ('c2l','كل كود له مسمى واحد فقط (لا تشترط العكس)',1),
                            ('l2c','كل مسمى له كود واحد فقط (لا تشترط العكس)',1)):
                            p=sum(cnt for (g,c,l),cnt in pairs.items() if (direction=='l2c' or len(c2l[g,c])==1) and (direction=='c2l' or len(l2c[g,l])==1))
                            f=sum(pairs.values())-p
                            cond=(f'كوّن أزواج الكود والمسمى المعبأة فقط؛ {"داخل كل مجموعة "+parent+" (بما فيها مجموعة الفراغ)" if grouped else "على كامل النطاق المختار"}، بعد إزالة المسافات الطرفية من الكود والمسمى'+
                                  ('، بمقارنة المسمى حرفياً' if exact else '، وتوحيد المسافات وحالة الأحرف للمسمى')+f'. عدّ كل صف يحقق: {phrase}. الكود أو المسمى الفارغ خارج الشرط.')
                            risk=crisk+('؛ الربط داخل المستوى الأب غير مؤكد' if grouped else '')
                            for mode in ('exclude','fail','pass'):
                                offer(sc,columns,cond,p,f,missing,mode,ccost+dcost+int(grouped)*2+int(exact),risk)
                            if direction=='both' and not grouped and not exact and ccost==0:
                                offer(sc,columns,cond,p,f,missing,'exclude',0,risk,False,True)
    if best:
        # The exact closest percentage does not validate IDQ semantics, especially
        # when a new column, filter, denominator or opposite metric is used.
        if best['gap']<=0.10:label='تقارب رقمي قوي؛ غير مثبت'
        elif best['gap']<=1:label='تقارب رقمي محتمل؛ غير مثبت'
        else:label='لم يُفسَّر الفارق بالكامل'
        if best['gap']>=abs(baseline-old)*100-1e-8:label='لا يوجد تفسير أقرب من القياس الأساسي'
        best['judgment']=label+('؛ '+best['risk'] if best['risk'] else '')
        best['tried']=tried
    return best

def write_testing(wb,tests):
    ws=wb.create_sheet(TEST_SHEET);ws.sheet_view.rightToLeft=True;ws.sheet_view.showGridLines=False
    ws.sheet_view.zoomScale=85;ws.freeze_panes='C4'
    headers=['رقم القاعدة','الحقل','نتيجة Informatica','نتيجة Python','أقرب نتيجة تجريبية','الفارق المتبقي (نقطة)','خطوات الاختبار على التقرير الأصلي','الاستنتاج']
    widths=[17,23,16,15,17,16,88,39];set_widths(ws,widths)
    for j in (1,2):ws.merged_cells.add(f'A{j}:H{j}')
    ws.row_dimensions[1].height=23;ws.row_dimensions[2].height=33;ws.row_dimensions[3].height=33
    ws.append([cell(ws,'اختبار الفروقات | أقرب فرضية لكل قاعدة',font=TITLE_FONT,align=TEXT_ALIGN)])
    ws.append([cell(ws,'القواعد المقاسة ذات فرق أكبر من 10 نقاط فقط. فرضيات تشخيصية من التقرير الحالي؛ التطابق الرقمي لا يثبت منطق IDQ أو سلامة البيانات. لم تتغير نتيجة التدقيق الأساسية.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.append(header_cells(ws,headers));ws.auto_filter.ref=f'A3:H{3+len(tests)}'
    for i,x in enumerate(tests,4):
        b=x['hypothesis']
        values=[x['ref'],x['vals'][2],x['vals'][8],x['vals'][9],b['score'] if b else None,b['gap'] if b else None,b['steps'] if b else 'لا تتوفر فرضية قابلة للقياس.',b['judgment'] if b else 'يلزم تأكيد المصدر والمنطق.']
        # More vertical space for the numbered steps; no hidden scenarios or other tables.
        lines=sum(max(1,len(textwrap.wrap(line,width=84))) for line in values[6].split('\n'))
        ws.row_dimensions[i].height=max(48,min(220,lines*14+10))
        ws.append([cell(ws,v,font=LINK_FONT if j==0 else NOTE_FONT if j==7 else SMALL_FONT,
                        fill=WHITE_FILL,align=TEXT_ALIGN if j in (1,6,7) else CENTER,
                        fmt='0.00%' if j in (2,3,4) else '0.00' if j==5 else None,
                        link=f"'{SUMMARY}'!A{x['summary_row']}" if j==0 else None,border=SUMMARY_BORDER) for j,v in enumerate(values)])
    if not tests:
        ws.append([cell(ws,'لا توجد قواعد مقاسة بفارق أكبر من 10 نقاط.',font=SMALL_FONT,align=TEXT_ALIGN)])
    ws.close()


def export_audit(input_path,target=None,expected_count=None):
    expected_count=EXPECTED_SCOPE_COUNT if expected_count is None else expected_count
    progress('قراءة ملف المصدر...')
    src=load_workbook(input_path,read_only=True,data_only=True)
    try:
        headers,raw,all_records,fmts=read_data(find_sheet(src,POSITION_SHEET),POSITION_HEADER_ROW)
        rules=read_rules(src)
    finally:src.close()
    if not all_records:raise ValueError('لا توجد بيانات في تقرير الوظائف.')
    records,scope=filter_approved_population(headers,all_records,expected_count)
    selected={i for i,_ in records}
    raw_by_row={i:v for (i,_),v in zip(all_records,raw) if i in selected}
    formats_by_row={i:v for (i,_),v in zip(all_records,fmts) if i in selected}
    del raw,fmts
    hm=header_map(headers);total=len(records);registry=specs();report=[]
    # Keep the original report for diagnostic scopes; the main audit stays filtered.
    scope_cache={}
    missing=(set(registry)|EXCLUDED_IDS)-{r['n'] for r in rules}
    if missing:progress('تنبيه: قواعد غير موجودة في قائمة المصدر: '+', '.join(rid(n) for n in sorted(missing)))
    for i,r in enumerate(rules,1):
        progress(f'[{i}/{len(rules)}] {r["ref"]}')
        n=r['n'];attr=sval(r['attr']);sp=registry.get(n);old=percent(r['last']);pk=priority(r['imp'])
        cols,status=assess_status(r,sp,hm);name,desc=rule_ar(r,sp)
        score=p=f=na=u=eval_n=None;res=None;notes='';reason=''
        if status=='تم القياس':
            res=evaluate(sp['kind'],cols,records,APPROVED_PICKLISTS.get(r['ref']))
            p,f,na,u=counts(res);assert p+f+na+u==total
            eval_n=p+f
            if eval_n:
                if sp['kind']=='conditional' and CONDITIONAL_REPORT_ALL_ROWS and not CONDITIONAL_NA_AS_PASS:
                    score=ratio(p,total)
                else:score=ratio(p,eval_n)
            reason=detailed_reasons(res,sp,cols,records)
            notes=diagnostic_notes(r,sp,cols,records,res,old,score)
            if eval_n==0:status='لا سجلات ينطبق عليها الشرط' if na else 'لم تُقَس: لا سجلات قابلة للتقييم'
        else:
            u=total
            if cols:
                b=sum(blank(row[cols[0]]) for _,row in records)
                reason=f'{b:,} صفاً فارغاً (ملاحظة فقط، لا تُحسب كمخالفة).'
            if status==SOURCE_MISSING_STATUS:
                notes=SOURCE_MISSING_NOTE
                reason='تعذر التحقق من القيمة الفعلية؛ لا توجد نتيجة Python معتمدة.'
            elif norm(attr) in ORG_ATTRS:notes=ORG_NOTE
        displayed_cols=('غير متوفر في التقرير (عمود المصدر)' if status==SOURCE_MISSING_STATUS else
                        (', '.join(cols or (sp['cols'] if sp and norm(attr)==norm(sp['attr']) else ())) or 'غير محدد'))
        gap=abs(score-old)*100 if score is not None and old is not None else None
        vals=[r['ref'],AR_IMP.get(pk,sval(r['imp'])),attr,displayed_cols,
              AR_DIM.get(norm(r['kind']),sval(r['kind'])),name,desc,r['date'],old,score,gap,eval_n,p,f,na,u,reason,status,notes]
        entry=dict(vals=vals,ref=r['ref'],priority=pk,cols=cols,res=res,status=status,
                   failed=f or 0,detail_na=(na or 0) if res is not None else 0,
                   detail_unknown=(u or 0) if res is not None else 0,kind=sp['kind'] if sp else None,gap=gap)
        if status=='تم القياس' and gap is not None and round(gap,10)>TEST_THRESHOLD:
            progress(f'  اختبار الفروقات {r["ref"]} | الفارق {gap:.2f} نقطة...')
            datekey=parse_test_date(r['date'])
            if datekey not in scope_cache:scope_cache[datekey]=build_test_scopes(all_records,hm,r['date'])
            entry['hypothesis']=best_hypothesis(r,sp,cols,all_records,hm,score,old,scope_cache[datekey])
            b=entry['hypothesis']
            if b:progress(f'  {b["tried"]:,} سيناريو | أقرب {b["score"]:.2%} | الفارق {b["gap"]:.2f} نقطة')
        report.append(entry)
    # Match the reviewed table: high priority first, unmeasured rules in grey
    # and then the largest measured discrepancies in each priority group.
    order={'high':0,'medium':1,'low':2}
    report.sort(key=lambda x:(order.get(x['priority'],3),0 if x['status']!='تم القياس' else 1,
                              -(x['gap'] if x['gap'] is not None else -1),x['ref']))
    for j,x in enumerate(report,4):x['summary_row']=j
    tests=sorted([x for x in report if 'hypothesis' in x],key=lambda x:-x['gap'])
    for j,x in enumerate(tests,4):x['testing_row']=j
    dest=Path(target) if target else Path(OUTPUT_FOLDER or Path(input_path).parent)/'Position_DQ_Audit_Testing.xlsx'
    dest.parent.mkdir(parents=True,exist_ok=True)
    if dest.resolve()==Path(input_path).resolve():raise ValueError('ملف النتائج يجب أن يكون مختلفاً عن ملف المصدر.')
    wb=Workbook(write_only=True);wb.calculation.calcMode='autoNoTable';wb.calculation.iterate=True;wb.calculation.iterateCount=100;wb.calculation.iterateDelta=0.001
    write_summary(wb,report,scope)
    write_testing(wb,tests)
    todo=[(x,k,num) for x in report for k,num in ((FAIL,x['failed']),(NA,x['detail_na']),(UNKNOWN,x['detail_unknown'])) if num]
    progress(f'تصدير {len(todo)} ورقة تفاصيل مستقلة (روابط مباشرة دون ماكرو)...')
    for j,(x,k,num) in enumerate(todo,1):
        progress(f'[{j}/{len(todo)}] {x["ref"]} - {k}')
        assert add_detail(wb,x,headers,raw_by_row,formats_by_row,k)==num
    tmp=dest.with_name(dest.stem+'.partial.xlsx')
    try:
        progress('حفظ ملف النتائج...');wb.save(tmp);tmp.replace(dest)
    except BaseException:
        if tmp.exists():tmp.unlink()
        raise
    progress(f'تم حفظ النتائج: {dest} | {len(rules)} قاعدة | {len(tests)} اختبار فروقات | نطاق {total:,} سجل | {len(todo)} ورقة تفاصيل')
    return dest

def choose_input():
    if INPUT_FILE:return Path(INPUT_FILE).expanduser()
    try:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk();root.withdraw();root.attributes('-topmost',True)
        v=filedialog.askopenfilename(title='اختر ملف تقرير الوظائف الأصلي',filetypes=[('Excel workbook','*.xlsx *.xlsm')])
        root.destroy()
        if v:return Path(v)
    except Exception:pass
    raise ValueError('اختر ملف المصدر أو مرّر مساره عند تشغيل السكربت.')


def main():
    parser=argparse.ArgumentParser(description='Position DQ Audit — approved active Employees / Civil Services')
    parser.add_argument('input',nargs='?',type=Path,help='Original Excel workbook')
    parser.add_argument('--output',type=Path,help='Output XLSX path')
    parser.add_argument('--expected-count',type=int,default=EXPECTED_SCOPE_COUNT,help='Expected population count for warning only')
    args=parser.parse_args()
    if args.expected_count<=0:parser.error('--expected-count must be positive')
    path=args.input or choose_input()
    if not path.is_file():raise FileNotFoundError(path)
    dest=export_audit(path,args.output,args.expected_count)
    progress(f'انتهى. افتح: {dest}')


if __name__=='__main__':main()
