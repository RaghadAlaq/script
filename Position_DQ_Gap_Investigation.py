# -*- coding: utf-8 -*-
"""
Position DQ gap investigation (7 selected validity rules).
Run on the ORIGINAL source workbook, not the previous result workbook.
Requires openpyxl only: py -m pip install openpyxl
No source changes; no macros; no arbitrary row selection to force a match.
"""
from pathlib import Path
from collections import Counter, defaultdict
import datetime as dt
import math
import re
import unicodedata as ud
from time import perf_counter
from functools import lru_cache
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# ====================== EDIT HERE ======================
INPUT_FILE = Path(r"C:\Users\YOUR_NAME\Desktop\Position.xlsx")
OUTPUT_FOLDER = None  # None = same folder as INPUT_FILE
POSITION_SHEET = "Position Report"  # also recognizes "Postion Report"
RULES_SHEET = "Master DQ Rules"
POSITION_HEADER_ROW = 1
RULES_HEADER_ROW = 1
# Additional genuine candidate columns can be entered here, not arbitrary fields.
EXTRA_COLUMNS = {
    # 94: ["Level 3 Type (Picklist Code)"],
}
MAX_VALUE_EXAMPLES = 12
# Do not set this to today's date unless you know the actual source snapshot date.
SOURCE_AS_OF = None  # optional "YYYY-MM-DD"
# =======================================================

# Order follows the seven large validity differences identified in the audit.
SPECS = {
    94: ("cust_l3type", "Level 3 Type (Picklist Label)", "english",
         ["Level 3 Type (Picklist Code)", "Level 3 Type (Code)", "Level 3 (Label)", "Level 3 (Code)"], 7.22, 86.10),
    78: ("cust_level6", "Level 6 (Code)", "numeric",
         ["Level 6 (Label)", "Parent Position Level 6 (Code)"], 78.43, 23.61),
    69: ("jobTitle", "Job Title (Classification) (Label)", "arabic",
         ["Job Title (Classification) (externalCode)", "externalName (Label)", "externalName", "Parent Position jobTitle", "Parent Position Job Title (Classification) (Label)"], 38.25, 7.91),
    80: ("division", "Level 2 (Code)", "numeric",
         ["Level 2 (Label)", "Parent Position Level 2 (Code)"], 65.15, 95.27),
    87: ("positionTitle", "externalName (Label)", "arabic",
         ["externalName", "Job Title (Classification) (Label)", "Job Title (Classification) (externalCode)"], 37.44, 8.12),
    85: ("cust_career_level", "Career Level (Picklist Label)", "letters",
         ["Career Level (Picklist Code)", "Career Level (Code)", "Career Level"], 41.12, 60.22),
    53: ("cust_l2type", "Level 2 Type (Picklist Label)", "english",
         ["Level 2 Type (Picklist Code)", "Level 2 Type (Code)", "Level 2 (Label)", "Level 2 (Code)"], 99.76, 84.48),
}
START = perf_counter()
def log(s):
    e=int(perf_counter()-START)
    print(f"[{e//60:02d}:{e%60:02d}] {s}",flush=True)
def norm(s): return re.sub(r'\s+',' ',str(s or '').strip()).casefold()
def blank(v): return v is None or (isinstance(v,str) and not v.strip()) or (isinstance(v,float) and math.isnan(v))
def sval(v):
    if blank(v): return ''
    if isinstance(v,float) and math.isfinite(v) and v.is_integer(): return str(int(v))
    return str(v).strip()
def rid(n): return f"DQ_HR_{n:03d}"
def rate(p,d): return 100*p/d if d else None
def round2(v): return Decimal(str(v)).quantize(Decimal("0.01"),rounding=ROUND_HALF_UP) if v is not None else None
def implied_pass_count(target,total):
    # Quantify what the published rate would require if it used the same denominator.
    # Exact match means equality only at the displayed two-decimal precision.
    if target is None or not total: return (),None
    center=target*total/100
    radius=max(2,math.ceil(total*.00005)+2)
    matches=[p for p in range(max(0,math.floor(center)-radius),min(total,math.ceil(center)+radius)+1)
             if round2(rate(p,total))==round2(target)]
    return matches,round(center)
def pcttext(v): return f"{v:.2f}%" if v is not None else "غير متاح"
def percent(v):
    if blank(v): return None
    try:
        s=sval(v).replace('٪','%').replace(',','')
        if s.endswith('%'): x=float(s[:-1])
        else:
            x=float(s)
            if 0<=x<=1: x*=100
        return x if math.isfinite(x) and 0<=x<=100 else None
    except (ValueError,TypeError): return None

def parse_date(v):
    if isinstance(v,dt.datetime): return v.date()
    if isinstance(v,dt.date): return v
    s=sval(v)
    for fmt in ("%Y-%m-%d","%Y-%m-%d %H:%M:%S","%d/%m/%Y","%d/%m/%Y %H:%M:%S","%d-%m-%Y"):
        try: return dt.datetime.strptime(s,fmt).date()
        except ValueError: pass
    try: return dt.datetime.fromisoformat(s).date()
    except (ValueError,TypeError): return None

def find_sheet(wb,wanted):
    for ws in wb:
        if norm(ws.title)==norm(wanted): return ws
    if norm(wanted) in ('position report','postion report'):
        for ws in wb:
            if norm(ws.title) in ('position report','postion report'): return ws
    raise ValueError(f"الورقة غير موجودة: {wanted}")

def read_rows(ws,header_row):
    rows=ws.iter_rows(min_row=header_row,values_only=True)
    first=next(rows,None)
    if first is None: raise ValueError(f"الورقة فارغة: {ws.title}")
    headers=[sval(x) for x in first]
    while headers and not headers[-1]: headers.pop()
    hm={}
    for j,h in enumerate(headers):
        if not h: continue
        if norm(h) in hm: raise ValueError(f"عنوان عمود مكرر: {h}")
        hm[norm(h)]=(j,h)
    data=[]
    for i,r in enumerate(rows,header_row+1):
        if any(not blank(v) for v in r[:len(headers)]):
            data.append((i,tuple(r[:len(headers)])))
    return hm,data
def field(hm,*names):
    for n in names:
        if norm(n) in hm: return hm[norm(n)]
    return None
def get(r,f):
    return r[f[0]] if f is not None and f[0]<len(r) else None

def read_master(wb):
    hm,rows=read_rows(find_sheet(wb,RULES_SHEET),RULES_HEADER_ROW)
    ref=field(hm,'Ref.','Ref','Rule Ref.','رقم القاعدة')
    attr=field(hm,'Attributes','Attribute','الحقل (Attribute)')
    last=field(hm,'Last Result','Informatica Last Result','نتيجة Informatica')
    date=field(hm,'Last Result Date','تاريخ آخر نتيجة')
    dataset=field(hm,'DataSet','Data Set')
    name=field(hm,'Name','Rule Name')
    desc=field(hm,'Description','وصف القاعدة')
    if not ref or not last: raise ValueError('لم يتم العثور على Ref و Last Result في قائمة القواعد.')
    result={}
    for i,r in rows:
        if dataset and norm(get(r,dataset))!='position': continue
        m=re.fullmatch(r'DQ_HR_(\d+)',sval(get(r,ref)),re.I)
        if not m: continue
        n=int(m.group(1))
        if n not in SPECS: continue
        if n in result: raise ValueError(f'القاعدة مكررة في قائمة المصدر: {rid(n)}')
        result[n]=dict(old=percent(get(r,last)),date=parse_date(get(r,date)),
                       attr=sval(get(r,attr)),name=sval(get(r,name)),desc=sval(get(r,desc)))
    return result

# Reproduce the previous Python rule precisely before trying alternatives.
def is_en(c): return c.isascii() and c.isalpha()
def is_ar(c): return ud.category(c).startswith('L') and 'ARABIC' in ud.name(c,'')
def ar_mark(c): return ud.category(c).startswith('M') and 'ARABIC' in ud.name(c,'')
def is_lat(c): return c.isalpha() and 'LATIN' in ud.name(c,'')
def base_valid(v,k):
    if blank(v): return False
    s=sval(v)
    if k=='numeric': return not isinstance(v,bool) and bool(re.fullmatch(r'[0-9]+',s))
    if k=='english': return all(c==' ' or is_en(c) for c in s) and any(c.isalpha() for c in s)
    if k=='arabic': return all(c==' ' or is_ar(c) or ar_mark(c) for c in s) and any(c.isalpha() for c in s)
    if k=='letters': return all(c==' ' or c.isalpha() or ud.category(c).startswith('M') for c in s) and any(c.isalpha() for c in s)
    raise ValueError(k)

PRED_NAMES={
 'base':'منطق Python السابق',
 'strict':'حروف فقط دون مسافات',
 'raw':'عدم حذف المسافات الطرفية',
 'unicode_latin':'حروف لاتينية ومسافات',
 'en_digits':'حروف إنجليزية وأرقام ومسافات',
 'en_contains':'وجود حرف إنجليزي واحد على الأقل',
 'en_punctuation':'إنجليزية مع رموز ترقيم شائعة',
 'no_arabic':'عدم وجود حروف عربية',
 'no_english':'عدم وجود حروف إنجليزية',
 'ar_relaxed':'عربية مع أرقام ورموز شائعة',
 'ar_contains':'وجود حرف عربي واحد على الأقل',
 'english_only':'حروف إنجليزية ومسافات',
 'arabic_only':'حروف عربية ومسافات',
 'letters_digits':'حروف وأرقام ومسافات',
 'unicode_digits':'أرقام بأي لغة',
 'excel_numeric':'نوع الخلية رقمي (Excel)',
 'numeric_parse':'قيمة قابلة للتحويل إلى رقم',
 'contains_digit':'وجود رقم واحد على الأقل',
 'nonblank':'اكتمال الحقل فقط (اختبار مختلف)',
 'no_digits_symbols':'حروف ومسافات فقط دون علامات تشكيل',
}
PRED_LIST={
 'english':['base','strict','raw','unicode_latin','en_digits','en_contains','en_punctuation','no_arabic','arabic_only','nonblank'],
 'arabic':['base','strict','raw','ar_relaxed','ar_contains','no_english','english_only','nonblank'],
 'numeric':['base','raw','unicode_digits','excel_numeric','numeric_parse','contains_digit','nonblank'],
 'letters':['base','strict','raw','no_digits_symbols','english_only','arabic_only','letters_digits','nonblank'],
}
# These variants are different rule semantics, so they are explicitly flagged.
EXPLORATORY_PRED={'no_arabic','no_english','en_punctuation','nonblank','en_contains','ar_contains','english_only','arabic_only','excel_numeric','numeric_parse','contains_digit','letters_digits','en_digits','ar_relaxed'}

def valid(v,k,p):
    if blank(v): return False
    if p=='base': return base_valid(v,k)
    s=sval(v)
    if p=='nonblank': return True
    if p=='raw':
        if not isinstance(v,str): return base_valid(v,k)
        if s!=v: return False
        return base_valid(v,k)
    if p=='strict':
        if k=='english': return all(is_en(c) for c in s)
        if k=='arabic': return all(is_ar(c) or ar_mark(c) for c in s) and any(is_ar(c) for c in s)
        return all(c.isalpha() or ud.category(c).startswith('M') for c in s) and any(c.isalpha() for c in s)
    if p=='unicode_latin': return all(c==' ' or is_lat(c) for c in s) and any(is_lat(c) for c in s)
    if p=='en_digits': return bool(re.fullmatch(r'[A-Za-z0-9 ]+',s))
    if p=='en_contains': return any(is_en(c) for c in s)
    if p=='en_punctuation': return any(is_en(c) for c in s) and all(is_en(c) or c.isspace() or c in "-/()&.,'" for c in s)
    if p=='no_arabic': return not any(is_ar(c) or ar_mark(c) for c in s)
    if p=='no_english': return not any(is_en(c) for c in s)
    if p=='ar_relaxed': return any(is_ar(c) for c in s) and all(is_ar(c) or ar_mark(c) or c.isdigit() or c in ' -/()،.,&' for c in s)
    if p=='ar_contains': return any(is_ar(c) for c in s)
    if p=='english_only': return base_valid(v,'english')
    if p=='arabic_only': return base_valid(v,'arabic')
    if p=='letters_digits': return all(c.isalpha() or c.isdigit() or c==' ' or ud.category(c).startswith('M') for c in s)
    if p=='no_digits_symbols': return all(c.isalpha() or c==' ' for c in s) and any(c.isalpha() for c in s)
    if p=='unicode_digits': return not isinstance(v,bool) and s.isdigit()
    if p=='excel_numeric': return isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v)
    if p=='contains_digit': return any(c.isdigit() for c in s)
    if p=='numeric_parse':
        if isinstance(v,bool): return False
        try: return math.isfinite(float(s))
        except (ValueError,OverflowError): return False
    raise ValueError(p)

NULL_TOKENS={'null','none','nan','n/a','na','-','غير محدد','غير متوفر'}
def null_token(v): return isinstance(v,str) and norm(v) in NULL_TOKENS

def pattern(v):
    if blank(v): return 'صفوف فارغة'
    if null_token(v): return 'نص يشبه الفراغ (NULL / N/A ونحوها)'
    s=sval(v)
    if re.fullmatch(r'[0-9]+',s): return 'أرقام إنجليزية فقط'
    if s.isdigit(): return 'أرقام غير إنجليزية'
    if base_valid(v,'english'): return 'حروف إنجليزية فقط (مع المسافات)'
    if base_valid(v,'arabic'): return 'حروف عربية فقط (مع المسافات)'
    en,ar=any(is_en(c) for c in s),any(is_ar(c) for c in s)
    if en and ar: return 'عربية وإنجليزية معاً'
    if en and any(c.isdigit() for c in s): return 'إنجليزية وأرقام'
    if ar and any(c.isdigit() for c in s): return 'عربية وأرقام'
    if any(c.isdigit() for c in s): return 'أرقام مع محتوى آخر'
    if en: return 'إنجليزية مع رموز أو حروف أخرى'
    if ar: return 'عربية مع رموز أو حروف أخرى'
    if any(c.isalpha() for c in s): return 'لغة أخرى'
    return 'رموز فقط أو صيغة أخرى'

# Scope tests use complete, predefined populations; never individual random rows.
def make_scopes(hm,rows,refdate,rule):
    n=len(rows); allidx=tuple(range(n)); scopes={'all':('جميع سجلات التقرير',allidx,'')}
    status=field(hm,'effectiveStatus')
    key=field(hm,'code'); date=field(hm,'effectiveStartDate')
    active=set(); inactive=set()
    if status:
        for i,(_,r) in enumerate(rows):
            v=norm(get(r,status))
            if v in ('a','active'): active.add(i)
            elif v in ('i','inactive'): inactive.add(i)
        scopes['active']=('الوظائف النشطة',tuple(sorted(active)),f'{n-len(active)-len(inactive):,} حالة غير معروفة في المصدر')
        scopes['inactive']=('الوظائف غير النشطة',tuple(sorted(inactive)),'اختبار تشخيصي؛ لا يُفترض أن القاعدة تستهدفها')
    # Test other explicitly named position scopes, never random groups chosen
    # to reproduce a number. These scopes are lower-confidence hypotheses.
    for tag,name,yes,no in [
        ('position_status','Status',{'a','active'},{'i','inactive'}),
        ('vacancy','vacant',{'true','yes','1','y'},{'false','no','0','n'}),
        ('budget','Budgeted Position',{'true','yes','1','y'},{'false','no','0','n'})
    ]:
        ff=field(hm,name)
        if not ff: continue
        for suffix,allowed,label in [('yes',yes,{'position_status':'حقل Status: نشطة','vacancy':'وظائف شاغرة','budget':'وظائف مدرجة بالميزانية'}[tag]),('no',no,{'position_status':'حقل Status: غير نشطة','vacancy':'وظائف غير شاغرة','budget':'وظائف غير مدرجة بالميزانية'}[tag])]:
            ids=tuple(i for i,(_,r) in enumerate(rows) if norm(get(r,ff)) in allowed)
            if ids: scopes[tag+'_'+suffix]=(label,ids,'نطاق إضافي غير مؤكد؛ لم تُحدده القاعدة المعلنة')
    if date:
        dates=[parse_date(get(r,date)) for _,r in rows]
        def add_date_scope(tag,d,desc):
            ids=tuple(i for i,v in enumerate(dates) if v is not None and v<=d)
            scopes[tag]=(f'تواريخ السجلات حتى {d.isoformat()}',ids,desc+'؛ التواريخ المفقودة مستبعدة')
            if status: scopes[tag+'_active']=(f'النشطة حتى {d.isoformat()}',tuple(i for i in ids if i in active),desc+'؛ الحالة الظاهرة في المصدر')
            return ids
        asof=parse_date(SOURCE_AS_OF) if SOURCE_AS_OF else None
        if SOURCE_AS_OF and asof is None: raise ValueError('SOURCE_AS_OF must be YYYY-MM-DD')
        if refdate:
            historic=add_date_scope('historical',refdate,'تقريب تاريخ Informatica من الملف الحالي؛ ليس إثباتاً لتوفر نسخة تاريخية')
        else: historic=()
        if asof: current=add_date_scope('source_asof',asof,'تاريخ المصدر المحدد من المستخدم')
        else: current=tuple(i for i,d in enumerate(dates) if d is not None)
        if key:
            def latest(ids,tag,label,desc):
                groups=defaultdict(list)
                for i in ids:
                    v=sval(get(rows[i][1],key))
                    if v: groups[v].append(i)
                out=[]; ties=0
                for ii in groups.values():
                    maxd=max(dates[i] for i in ii)
                    selected=[i for i in ii if dates[i]==maxd]
                    ties+=max(0,len(selected)-1); out.extend(selected)
                out=tuple(sorted(out))
                scopes[tag]=(label,out,desc+f'؛ {ties:,} صفاً إضافياً بسبب تساوي تاريخ آخر سجل؛ استُبعد {len(ids)-len(out):,} صفاً')
                if status: scopes[tag+'_active']=(label+' — النشطة',tuple(i for i in out if i in active),desc+'؛ التصفية بعد اختيار آخر سجل')
            latest(current,'latest','آخر سجل لكل كود وظيفة','اعتماد تاريخ بدء السجل؛ لا يعني أن الملف يحتوي كامل التاريخ')
            if refdate: latest(historic,'historical_latest',f'آخر سجل لكل وظيفة حتى {refdate.isoformat()}','تقريب من التقرير الحالي؛ قد تكون نسخ السجلات السابقة مفقودة')
    if rule in (94,53,78,80):
        level={94:3,53:2,78:6,80:2}[rule]
        c=field(hm,f'Level {level} (Code)'); l=field(hm,f'Level {level} (Label)')
        if c: scopes['code_present']=(f'المستوى {level}: الكود معبأ',tuple(i for i,(_,r) in enumerate(rows) if not blank(get(r,c))),'اختبار نطاق مطلوب محتمل؛ ليس شرطاً مؤكداً للقاعدة')
        if l: scopes['label_present']=(f'المستوى {level}: المسمى معبأ',tuple(i for i,(_,r) in enumerate(rows) if not blank(get(r,l))),'اختبار نطاق مطلوب محتمل؛ ليس شرطاً مؤكداً للقاعدة')
    # Skip empty populations. Keep named alternative scopes even if identical;
    # the count tells the reader if the scope has no impact.
    return {k:v for k,v in scopes.items() if v[1]}

BLANK_MODES={'fail':'الفراغات مخالفة','exclude':'استبعاد الفراغات','pass':'الفراغات مجتازة'}
def score_counts(p,f,b,mode):
    if mode=='fail': return p,f+b,p+f+b
    if mode=='exclude': return p,f,p+f
    if mode=='pass': return p+b,f,p+f+b
    raise ValueError(mode)

def column_risk(n,col,primary):
    if col==primary: return ''
    if 'parent position' in norm(col): return 'حقل الوظيفة الأم؛ مرشح ضعيف مختلف المعنى'
    if n in (69,87) and ('externalname' in norm(col)) != ('externalname' in norm(primary)):
        return 'حقل مسمى من نوع آخر؛ يحتاج إثبات المطابقة'
    if ' (code)' in norm(col) and ('type' in norm(primary)): return 'كود المستوى وليس نوعه؛ مرشح ضعيف'
    if n in (78,80) and 'label' in norm(col): return 'مسمى وليس كوداً؛ مرشح ضعيف'
    if n in (94,53) and 'type' not in norm(col): return 'مسمى المستوى وليس نوعه؛ مرشح ضعيف'
    return ''

def count_for_scope(ids,flags):
    # 0 blank; 1 pass; 2 fail; 3 token pass; 4 token fail.
    c=Counter(flags[i] for i in ids)
    p=c[1]+c[3]; f=c[2]+c[4]; b=c[0]
    return p,f,b,c[3],c[4]

def scenarios_for(n,meta,hm,rows):
    attr,primary,k,alts,prior_old,prior_py=SPECS[n]
    orig=field(hm,primary)
    if not orig: return [],[],f'العمود الأساسي غير متوفر: {primary}'
    primary=orig[1]
    cols=[]
    for h in [primary]+alts+EXTRA_COLUMNS.get(n,[]):
        f=field(hm,h)
        if f and f not in cols: cols.append(f)
    scopes=make_scopes(hm,rows,meta.get('date'),n); old=meta.get('old')
    results=[]; profiles=[]
    for f in cols:
        col=f[1]; vlist=[get(r,f) for _,r in rows]
        col_scopes=dict(scopes)
        distinct={}
        for i,v in enumerate(vlist):
            # Whole distinct value domain, not selectively chosen records.
            distinct.setdefault((type(v).__name__,sval(v)) if not blank(v) else ('blank',''),i)
        if len(distinct)<len(rows):
            col_scopes['distinct']=('القيم الفريدة في هذا العمود',tuple(distinct.values()),'المقام قيم فريدة لا سجلات؛ اختبار استكشافي لا يُعتمد كقياس للصفوف')
        for pat,count in Counter(pattern(v) for v in vlist).most_common():
            profiles.append((rid(n),col,'نمط',pat,count,rate(count,len(rows)),None))
        # Report observed literal values, not inferred approved domains.
        freq=Counter(sval(v) for v in vlist if not blank(v))
        for v,count in freq.most_common(MAX_VALUE_EXAMPLES):
            profiles.append((rid(n),col,'قيمة شائعة',v,count,rate(count,len(rows)),None))
        # Small but important baseline failure patterns, with traceable Excel row references.
        if col==primary:
            examples=defaultdict(list); exact_count=Counter()
            for (i,_),v in zip(rows,vlist):
                if not base_valid(v,k):
                    pat=pattern(v); exact_count[pat]+=1
                    if len(examples[pat])<max(1,MAX_VALUE_EXAMPLES): examples[pat].append(i)
            rare=defaultdict(list)
            for (i,_),v in zip(rows,vlist):
                if not blank(v) and not base_valid(v,k) and freq[sval(v)]==1 and len(rare)<MAX_VALUE_EXAMPLES:
                    rare[sval(v)].append(i)
            for val,indices in rare.items():
                profiles.append((rid(n),col,'قيمة مخالفة نادرة',val,1,rate(1,len(rows)),str(indices[0])))
            for pat,count in exact_count.most_common():
                profiles.append((rid(n),col,'مخالفة بحسب القياس الأساسي',pat,count,rate(count,len(rows)),', '.join(map(str,examples[pat]))))
        for pred in PRED_LIST[k]:
            # Cache text pattern evaluation per typed value. Formula caches are read as values.
            cache={}
            flags=[]
            for v in vlist:
                key=(type(v).__name__,sval(v),v if isinstance(v,str) and pred=='raw' else '')
                if key not in cache:
                    if blank(v): state=0
                    elif null_token(v): state=3 if valid(v,k,pred) else 4
                    else: state=1 if valid(v,k,pred) else 2
                    cache[key]=state
                flags.append(cache[key])
            for scope,(label,ids,scope_note) in col_scopes.items():
                p,f,b,tp,tf=count_for_scope(ids,flags)
                for token_mode in ([False,True] if tp+tf else [False]):
                    pp,ff,bb=(p-tp,f-tf,b+tp+tf) if token_mode else (p,f,b)
                    for mode in BLANK_MODES:
                        num,failed,den=score_counts(pp,ff,bb,mode)
                        if not den: continue
                        out=rate(num,den); gap=abs(out-old) if old is not None else None
                        changes=int(col!=primary)+int(pred!='base')+int(scope!='all')+int(mode!='fail')+int(token_mode)
                        risk=[]
                        if column_risk(n,col,primary): risk.append(column_risk(n,col,primary))
                        if pred in EXPLORATORY_PRED: risk.append('شرط بديل غير مثبت')
                        if scope.startswith(('position_status_','vacancy_','budget_')): risk.append('نطاق إضافي غير مؤكد')
                        if scope=='distinct': risk.append('المقام قيم فريدة؛ ليس قياس السجلات')
                        if scope=='inactive': risk.append('نطاق غير النشطة فقط غير مؤكد')
                        if mode=='pass': risk.append('اعتبار الفراغ مجتازاً دون إثبات')
                        if token_mode: risk.append('اعتبار نصوص تشبه الفراغ فارغة')
                        if len(ids)<100 or len(ids)<len(rows)*.05: risk.append('عينة صغيرة مقارنة بالتقرير')
                        results.append(dict(rule=rid(n),col=col,scope=label,scope_id=scope,pred=PRED_NAMES[pred],pred_id=pred,mode=BLANK_MODES[mode],
                            mode_id=mode,token=token_mode,old=old,out=out,gap=gap,changes=changes,scope_n=len(ids),nonblank_pass=pp,
                            nonblank_fail=ff,blank=bb,num=num,den=den,fail=failed,outside=len(rows)-len(ids),
                            risk='؛ '.join(risk),scope_note=scope_note,reverse=False))
    # Inverted interpretation (failure rate rather than pass) tested once on
    # the original scope and rule. Never called an actual quality score.
    base=next(x for x in results if x['changes']==0)
    inv=dict(base); inv.update(out=100-base['out'],gap=abs((100-base['out'])-old) if old is not None else None,
        changes=1,mode='عرض نسبة المخالفات عوض الاجتياز',mode_id='inverted',num=base['fail'],fail=base['num'],
        risk='احتمال عكس المقياس فقط؛ ليس نتيجة اجتياز ولا منطقاً مقترحاً',reverse=True)
    results.append(inv)
    return results,profiles,''

def difference_class(s):
    if s['old'] is None: return 'لا توجد نتيجة مرجعية'
    if round2(s['out'])==round2(s['old']): return 'تطابق بعد التقريب'
    if s['gap']<=0.1: return 'تقارب قوي'
    if s['gap']<=0.5: return 'تقارب محتمل'
    if s['gap']<=1: return 'فرق أقل من نقطة'
    return 'غير متطابق'

def rank_key(s):
    return (s['gap'] if s['gap'] is not None else float('inf'),bool(s['risk']),s['changes'],-s['scope_n'],s['col'],s['scope'])
def plausible_key(s):
    # Strong evidence first among near matches: prefer smaller, less speculative changes.
    return (s['gap']>0.5 if s['gap'] is not None else True,bool(s['risk']),s['changes'],s['gap'] if s['gap'] is not None else math.inf,-s['scope_n'])
def describe(s):
    if not s: return 'لا يوجد سيناريو قابل للمقارنة'
    elements=[s['col'],s['scope'],s['pred'],s['mode']]
    if s['token']: elements.append('NULL النصي يُعامل كفراغ')
    if s['risk']: elements.append('تنبيه: '+s['risk'])
    if s['scope_id'].startswith('historical'): elements.append('تقريب من الملف الحالي وليس نسخة تاريخية')
    return f"{pcttext(s['out'])} = {s['num']:,}/{s['den']:,}؛ الفارق {s['gap']:.2f} نقطة؛ "+' | '.join(elements) if s['gap'] is not None else ' | '.join(elements)

# ===== Compact Arabic workbook (no macros, no writeback) =====
DARK=PatternFill('solid',fgColor='243B50')
GOOD=PatternFill('solid',fgColor='DDEEE2')
WARN=PatternFill('solid',fgColor='FFECCB')
BAD=PatternFill('solid',fgColor='F4D2D2')
FONT=Font(name='Arial',size=10,color='000000')
HEAD=Font(name='Arial',size=10,color='FFFFFF',bold=True)
LINK=Font(name='Arial',size=10,color='000000',underline='single',bold=True)
ALIGN=Alignment(horizontal='right',vertical='center',wrap_text=True)
CENTER=Alignment(horizontal='center',vertical='center',wrap_text=True)

def write_table(ws,headers,rows,widths,pctcols=(),gapcols=(),height=26):
    ws.sheet_view.rightToLeft=True; ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=90
    ws.freeze_panes='C2'; ws.sheet_format.defaultRowHeight=height
    for col,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(col)].width=w
    ws.append(headers)
    ws.row_dimensions[1].height=30
    for c in ws[1]: c.font=HEAD;c.fill=DARK;c.alignment=CENTER
    for rr,row in enumerate(rows,2):
        for jj,value in enumerate(row,1):
            c=ws.cell(rr,jj,value)
            # Treat raw values beginning '=' as literals, not formulas.
            if isinstance(c.value,str): c.data_type='s'
            c.font=FONT; c.alignment=CENTER if isinstance(c.value,(int,float,dt.date)) else ALIGN
            if c.column in pctcols and isinstance(c.value,(int,float)):
                c.value=c.value/100; c.number_format='0.00%'
            elif c.column in gapcols and isinstance(c.value,(int,float)): c.number_format='0.00'
            elif isinstance(c.value,int): c.number_format='#,##0'
            elif isinstance(c.value,dt.date): c.number_format='dd/mm/yyyy'
        ws.row_dimensions[rr].height=height
    ws.auto_filter.ref=f'A1:{get_column_letter(len(headers))}{ws.max_row}'

def export():
    source=Path(INPUT_FILE).expanduser()
    if not source.is_file(): raise FileNotFoundError(f'عدّل INPUT_FILE في بداية السكربت: {source}')
    log('قراءة تقرير الوظائف وقائمة القواعد...')
    wb=load_workbook(source,read_only=True,data_only=True)
    try:
        hm,rows=read_rows(find_sheet(wb,POSITION_SHEET),POSITION_HEADER_ROW)
        master=read_master(wb)
    finally: wb.close()
    if not rows: raise ValueError('تقرير الوظائف فارغ.')
    log(f'تمت قراءة {len(rows):,} صفاً. تحليل 7 قواعد فقط.')
    all_results=[]; all_profiles=[]; summaries=[]
    for n,(attr,primary,k,alts,prior_old,prior_py) in SPECS.items():
        log(f'تحليل {rid(n)} — {attr}')
        meta=master.get(n,{})
        # Missing official score is deliberately not replaced by a guessed one.
        old=meta.get('old'); date=meta.get('date')
        if meta.get('attr') and norm(meta['attr'])!=norm(attr):
            rs=[]; ps=[]; error='الحقل في قائمة القواعد تغيّر؛ يلزم تأكيد المطابقة قبل التشخيص.'
        else: rs,ps,error=scenarios_for(n,meta,hm,rows)
        if not rs:
            summaries.append([rid(n),attr,primary,date,old,None,None,None,None,None,None,None,
                'لم تُقَس',None,None,error])
            continue
        all_results.extend(rs);all_profiles.extend(ps)
        base=next(x for x in rs if x['changes']==0)
        eligible=[x for x in rs if x['changes']>0 and x['old'] is not None]
        one=[x for x in eligible if x['changes']==1]
        multi=[x for x in eligible if x['changes']>1]
        # All results retained; separate closest numerical match from a reasonable
        # hypothesis. A tiny population or different field/logic never becomes proven.
        best=min(eligible,key=rank_key) if eligible else None
        single=min(one,key=rank_key) if one else None
        plausible=min([x for x in eligible if not x['risk']],key=plausible_key,default=None)
        # Only highlight combined matches if they are not numerically worse.
        combined=min(multi,key=rank_key) if multi else None
        exact=sum(round2(x['out'])==round2(old) for x in eligible) if old is not None else 0
        strong=[x for x in one if not x['risk'] and x['gap']<=0.1]
        weak=[x for x in eligible if x['gap']<=0.5 and not x['risk']]
        if old is None: interp='النتيجة الرسمية غير متوفرة في قائمة القواعد.'
        elif base['gap']<=0.1: interp='القياس الأساسي قريب أصلاً؛ لا حاجة لتغيير المنطق.'
        elif strong: interp='تقارب قوي بتغيير عامل واحد؛ فرضية تستحق التحقق (ليست إثباتاً).'
        elif weak: interp='يوجد تقارب محتمل؛ يُراجع نطاق القياس ومنطق القاعدة مع الفريق.'
        elif best and best['gap']<=0.5: interp='التقارب يحتاج افتراضات غير مؤكدة؛ لا نعتمد السيناريو لمجرد التطابق.'
        else: interp='لم يُفسّر الفارق ضمن السيناريوهات المختبرة. نحتاج نسخة البيانات التاريخية أو منطق Informatica.'
        notes=[f"القيم المعبأة المجتازة: {base['nonblank_pass']:,}؛ المعبأة المخالفة: {base['nonblank_fail']:,}؛ الفراغات: {base['blank']:,}."]
        if old is not None:
            possible,approx=implied_pass_count(old,len(rows))
            if possible:
                label=f"{possible[0]:,}" if len(possible)==1 else f"{possible[0]:,}–{possible[-1]:,}"
                notes.append(f'لو كان المقام نفسه ({len(rows):,}) فإن نتيجة Informatica تعادل {label} اجتيازاً (بعد التقريب) مقابل {base["num"]:,} فعلياً في قياسنا.')
            else:
                notes.append(f'على المقام الحالي لا يوجد عدد اجتياز صحيح يطابق النسبة المعروضة؛ الأقرب نحو {approx:,}. قد يختلف المقام أو التقريب.')
        if base['nonblank_fail']==0: notes.append('لا توجد مخالفة للصيغة في القيم المعبأة.')
        if abs(base['out']-prior_py)>0.1: notes.append(f'القياس الحالي يختلف عن النسخة السابقة ({prior_py:.2f}%)؛ تحقق من المصدر.')
        if old is not None and abs(old-prior_old)>0.1: notes.append(f'آخر نتيجة رسمية تغيرت عن المرجع السابق ({prior_old:.2f}%).')
        if exact>1: notes.append(f'{exact} سيناريوهات تطابق بعد التقريب؛ قد تتداخل أو تتكرر النتائج، والتطابق لا يثبت السبب.')
        if n in (69,87): notes.append('يجب تأكيد الحقل واللغة المطلوبة قبل ترجمة أو تعديل المسميات.')
        elif n in (94,78,80,53): notes.append('التحقق من نطاق الهيكل التنظيمي وإلزامية الحقل والـBRD.')
        elif n==85: notes.append('التحقق من نطاق الوظائف التي تتطلب Career Level.')
        if best and best['risk']: notes.append('تنبيه لأقرب تطابق: '+best['risk'])
        # Show the closest single change separately from the best combination.
        best_display=describe(best)
        if combined and best is not combined and combined['gap']<=0.5: best_display+='\nأقرب متعدد العوامل: '+describe(combined)
        summaries.append([rid(n),attr,primary,date,old,base['out'],base['gap'],base['num'],base['fail'],base['blank'],
                          single['out'] if single else None,best['out'] if best else None,interp,
                          describe(single),best_display,'\n'.join(notes)+(('\nمرشح أقل افتراضاً: '+describe(plausible)) if plausible and plausible is not best else '')])
        log(f"  {pcttext(base['out'])} | Informatica {pcttext(old)} | {len(rs):,} سيناريو | أقرب {pcttext(best['out']) if best else '-'}")
    # Numeric precision is preserved in workbook; exact classification uses displayed 2 decimals.
    out=Workbook(); summ=out.active; summ.title='ملخص الفروقات'; sc=out.create_sheet('السيناريوهات'); prof=out.create_sheet('أنماط القيم')
    sh=['رقم القاعدة','الحقل','العمود الأساسي','تاريخ Informatica','نتيجة Informatica','نتيجة Python الأساسية','الفارق (نقطة)','المجتازة','المخالفة','الفراغات','أقرب تغيير واحد','أقرب نتيجة بديلة','الاستنتاج','سيناريو تغيير واحد','أقرب السيناريوهات','الملاحظات والإجراء']
    write_table(summ,sh,summaries,[16,23,34,15,14,14,13,12,12,12,15,15,43,51,54,57],pctcols=(5,6,11,12),gapcols=(7,),height=88)
    # Group by original rule order, then nearest result. Users can filter any hypothesis.
    order={rid(n):i for i,n in enumerate(SPECS)}
    all_results.sort(key=lambda s:(order[s['rule']],rank_key(s)))
    sch=['رقم القاعدة','العمود المجرب','نطاق البيانات','شرط التحقق','معالجة الفراغات','NULL النصي كفراغ','عدد العوامل المختلفة','سجلات النطاق','مجتازة معبأة','مخالفة معبأة','فراغات','البسط','المقام','نتيجة Informatica','نتيجة السيناريو','الفارق (نقطة)','حالة التقارب','تنبيه / حدود التفسير','سجلات خارج النطاق','ملاحظة النطاق']
    sr=[]; starts={}
    for i,s in enumerate(all_results,2):
        starts.setdefault(s['rule'],i)
        sr.append([s['rule'],s['col'],s['scope'],s['pred'],s['mode'],'نعم' if s['token'] else 'لا',
            s['changes'],s['scope_n'],s['nonblank_pass'],s['nonblank_fail'],s['blank'],s['num'],s['den'],
            s['old'],s['out'],s['gap'],difference_class(s),s['risk'],s['outside'],s['scope_note']])
    write_table(sc,sch,sr,[16,33,32,34,32,12,12,12,12,12,12,12,12,14,14,13,22,46,14,48],pctcols=(14,15),gapcols=(16,),height=36)
    for i,s in enumerate(all_results,2):
        status=difference_class(s)
        if status=='تطابق بعد التقريب': sc.cell(i,17).fill=GOOD
        elif status in ('تقارب قوي','تقارب محتمل'): sc.cell(i,17).fill=WARN
        if s['changes']==0: sc.cell(i,7).fill=GOOD
    write_table(prof,['رقم القاعدة','العمود','نوع المعلومة','النمط أو القيمة','عدد السجلات','% من جميع السجلات','أمثلة: أرقام صفوف المصدر'],
        all_profiles,[16,34,34,53,13,16,41],pctcols=(6,),height=25)
    for j,row in enumerate(summaries,2):
        if row[0] in starts:
            c=summ.cell(j,1);c.hyperlink=Hyperlink(ref=c.coordinate,location=f"'السيناريوهات'!A{starts[row[0]]}",display=c.value);c.font=LINK
        if isinstance(row[6],(int,float)) and row[6]>10: summ.cell(j,7).fill=BAD
        # Make the closest result visible but not certify it.
        c=summ.cell(j,13)
        if 'تقارب قوي' in str(c.value): c.fill=GOOD
        elif 'لم يُفسّر' in str(c.value): c.fill=BAD
        else: c.fill=WARN
    folder=Path(OUTPUT_FOLDER) if OUTPUT_FOLDER else source.parent
    folder.mkdir(parents=True,exist_ok=True)
    dest=folder/'Position_DQ_Gap_Investigation.xlsx'
    if source.resolve()==dest.resolve(): raise ValueError('ملف المصدر والنتائج يجب أن يختلفا.')
    tmp=dest.with_name(dest.stem+'.partial.xlsx')
    try:
        out.save(tmp); tmp.replace(dest)
    except BaseException:
        if tmp.exists(): tmp.unlink()
        raise
    log(f'تم الحفظ: {dest} | {len(all_results):,} سيناريو | 7 قواعد')
    return dest

if __name__=='__main__':
    export()
