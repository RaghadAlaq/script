# -*- coding: utf-8 -*-
"""Position Data Quality Audit & Remediation Guide.
Run locally against the original Excel workbook; never changes the input.
Install: py -m pip install openpyxl
Optional for hidden-sheet navigation (Windows Excel): py -m pip install pywin32
"""
from pathlib import Path
from collections import Counter, defaultdict
from itertools import combinations
import datetime as dt
import math
import re
import unicodedata as ud
import sys
from time import perf_counter
from copy import copy

# ======================= EDIT THESE SETTINGS =======================
INPUT_FILE = Path(r"C:\Users\YOUR_NAME\Desktop\Position.xlsx")
OUTPUT_FOLDER = INPUT_FILE.parent
POSITION_SHEET = "Position Report"
RULES_SHEET = "Master DQ Rules"
MAPPING_SHEET = "Expected Mapping"  # optional documentation; registry below drives tests
POSITION_HEADER_ROW = 1
RULES_HEADER_ROW = 1
REPORT_AS_OF = "Not supplied"   # e.g. 2026-12-15; do not use today's date unless correct
ENABLE_HIDDEN_NAVIGATION = False  # set True only if approved desktop Excel macro navigation needed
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
PAY_GRADE_VALIDITY_COLUMN = "pay grade label"
PAY_GRADE_COMPLETENESS_COLUMN = "pay grade label"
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
    add(74,"payGrade","english",[PAY_GRADE_VALIDITY_COLUMN],[x for x in grades if x!=PAY_GRADE_VALIDITY_COLUMN],"Provisional mapping. Numeric/alphanumeric grades may be legitimate; confirm format before cleaning.")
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


def safe_cell(ws,row,col,value):
    c=ws.cell(row,col)
    c.value=value
    # Do not turn raw text that begins with '=' into an executable formula.
    if isinstance(value,str): c.data_type='s'
    return c


def style_header(ws,row,heads):
    for j,h in enumerate(heads,1):
        c=safe_cell(ws,row,j,h); c.fill=HEADER_FILL; c.font=HEADER_FONT; c.alignment=HEADER_ALIGN
    ws.row_dimensions[row].height=34


def write_row(ws,row,vals,priority_col=None,pct_cols=(),height=38):
    for j,v in enumerate(vals,1):
        c=safe_cell(ws,row,j,v); c.font=BODY_FONT; c.alignment=BODY_ALIGN
        if j in pct_cols and isinstance(v,(int,float)): c.number_format='0.00%'
        if j==priority_col and priority(v): c.fill=PRIORITY_FILLS[priority(v)]
    if height: ws.row_dimensions[row].height=height


def title(ws,title_text,sub):
    ws.sheet_view.showGridLines=False
    ws['A1']=title_text; ws['A1'].font=Font(name='Calibri',size=17,bold=True,color=BLACK)
    ws['A2']=sub; ws['A2'].font=Font(name='Calibri',size=11,color=BLACK)
    ws.row_dimensions[1].height=25
    ws.freeze_panes='B6'


def widths(ws,w):
    for j,v in enumerate(w,1): ws.column_dimensions[get_column_letter(j)].width=v


def link(ws,row,col,target,display):
    c=safe_cell(ws,row,col,display)
    c.hyperlink=Hyperlink(ref=c.coordinate,location=target,display=str(display))
    c.font=Font(name='Calibri',size=11,color=BLACK,underline='single',bold=True)


def finish_table(ws,h,last,n):
    if last>=h: ws.auto_filter.ref=f'A{h}:{get_column_letter(n)}{last}'


def streaming_cell(ws,value,fmt=None,style=None,hyperlink=None):
    """Only allocate styled cells when necessary. Plain values use the fast append path."""
    literal=isinstance(value,str) and (value.startswith("=") or value in ERROR_CODES)
    if style is None and hyperlink is None and not literal and (not fmt or fmt=="General"):
        return value
    c=WriteOnlyCell(ws,value=value)
    if isinstance(value,str): c.data_type='s'
    if style is not None: c._style=style
    if fmt and fmt!="General": c.number_format=fmt
    if hyperlink is not None: c.hyperlink=hyperlink
    return c


def copy_summary_to_stream(source,output):
    """Copy the small, formatted summary sheets, preserving their original links."""
    for src in source.worksheets:
        dst=output.create_sheet(src.title)
        dst.sheet_view.showGridLines=src.sheet_view.showGridLines
        dst.freeze_panes=src.freeze_panes
        for key,d in src.column_dimensions.items():
            dst.column_dimensions[key].width=d.width
            dst.column_dimensions[key].hidden=d.hidden
        for key,d in src.row_dimensions.items():
            dst.row_dimensions[key].height=d.height
            dst.row_dimensions[key].hidden=d.hidden
        for merged in src.merged_cells.ranges:
            dst.merged_cells.add(str(merged))
        dst.auto_filter.ref=src.auto_filter.ref
        for row in src.iter_rows():
            rendered=[]
            for c in row:
                if c.value is None and not c.has_style:
                    rendered.append(None); continue
                cell=WriteOnlyCell(dst,value=c.value)
                if c.data_type=='s': cell.data_type='s'
                if c.has_style:
                    cell.font=copy(c.font); cell.fill=copy(c.fill)
                    cell.border=copy(c.border); cell.alignment=copy(c.alignment)
                    cell.number_format=c.number_format; cell.protection=copy(c.protection)
                if c.hyperlink: cell.hyperlink=copy(c.hyperlink)
                rendered.append(cell)
            dst.append(rendered)
        dst.close()


def add_detail(wb,r,sp,results,source_headers,raw_by_row,formats_by_row):
    """Stream complete failed rows to disk, instead of retaining millions of styled cells."""
    s=wb.create_sheet(r['ref'])
    s.sheet_view.showGridLines=False; s.freeze_panes='B6'
    failed=[(i,v) for i,v in results.items() if v[0]==FAIL]
    headers=source_headers+['DQ Failure Reason','DQ Additional Issues','DQ Affected Column(s)','DQ Recommended Action','DQ Source Excel Row']
    if len(failed)>1048571:
        raise ValueError(f"{r['ref']} has too many failures for one Excel sheet.")
    if len(headers)>16384:
        raise ValueError("Source has too many columns for Excel.")
    widths(s,[19]*len(source_headers)+[32,36,36,65,18])
    s.sheet_format.defaultRowHeight=30
    s.row_dimensions[1].height=25
    s.row_dimensions[5].height=34
    s.auto_filter.ref=f"A5:{get_column_letter(len(headers))}{5+len(failed)}"
    t=WriteOnlyCell(s,value=r['ref']+' | FAILED SOURCE RECORDS')
    t.font=Font(name='Calibri',size=17,bold=True,color=BLACK)
    s.append([t])
    s.append([f"{len(failed):,} rows | Source: {POSITION_SHEET} | Reconstructed audit; review proposed actions before editing."])
    back=WriteOnlyCell(s,value="Back to Rule Results")
    back.hyperlink=Hyperlink(ref='A3',location="'Rule Results'!A1",display="Back to Rule Results")
    diag=WriteOnlyCell(s,value="Go to diagnostics")
    diag.hyperlink=Hyperlink(ref='D3',location=f"'{s.title}'!{get_column_letter(len(source_headers)+1)}5",display="Go to diagnostics")
    navfont=Font(name='Calibri',size=11,color=BLACK,underline='single',bold=True)
    back.font=navfont; diag.font=navfont
    s.append([back,None,None,diag])
    s.append([])
    head=[]
    for h in headers:
        c=WriteOnlyCell(s,value=h); c.data_type='s'; c.font=HEADER_FONT; c.fill=HEADER_FILL; c.alignment=HEADER_ALIGN
        head.append(c)
    s.append(head)
    # Precompute one shared style per source number format on demand.
    # Raw body cells use Excel's default black font and white background;
    # only actual numeric/date formats and literal text safeguards are applied.
    format_styles={}
    diag_template=WriteOnlyCell(s); diag_template.alignment=BODY_ALIGN
    diag_style=diag_template._style
    actions={}
    for j,(i,v) in enumerate(failed,1):
        source=raw_by_row[i]; fmts=formats_by_row[i]
        row=[]
        for value,fmt in zip(source,fmts):
            if value is None:
                # A true blank remains empty, not a literal "(blank)".
                row.append(None); continue
            if fmt and fmt!="General":
                if fmt not in format_styles:
                    template=WriteOnlyCell(s); template.number_format=fmt
                    format_styles[fmt]=template._style
                row.append(streaming_cell(s,value,style=format_styles[fmt]))
            else:
                row.append(streaming_cell(s,value))
        reason=v[1]
        if reason not in actions: actions[reason]=recommendation(sp['kind'],reason)
        row.extend(streaming_cell(s,val,style=diag_style) for val in
                   (reason,'; '.join(v[2]),'; '.join(v[3]),actions[reason],i))
        s.append(row)
        if j%1000==0 or j==len(failed):
            progress(f"  {r['ref']}: {j:,}/{len(failed):,} raw failed rows ({j/len(failed):.0%})")
    s.close()
    return len(failed)


def resolve_cols(cols,hm):
    return tuple(hm[norm(x)] for x in cols) if all(norm(x) in hm for x in cols) else None


def meeting_summary(r,sp,res,total,profile):
    p,f,na,u=counts(res); c=Counter(v[1] for v in res.values() if v[0]==FAIL)
    parts=[f"{r['ref']}: {p+f:,} of {total:,} records evaluated; {pct(p,p+f)} passed ({p:,}) and {pct(f,p+f)} failed ({f:,})."]
    if f:
        parts.append('Failure mix: '+ '; '.join(f'{reason} {num:,} ({pct(num,f)} of failures)' for reason,num in c.most_common())+'.')
    if na:
        ns=Counter(v[1] for v in res.values() if v[0]==NA)
        parts.append(f'{na:,} ({pct(na,total)} of all rows) not applicable: '+ '; '.join(f'{k}: {v:,}' for k,v in ns.most_common())+'.')
    if u: parts.append(f'{u:,} ({pct(u,total)}) not assessed because status is unknown; verify effectiveStatus.')
    if sp['kind'] in {'numeric','arabic','english','letters','domain','picklist'}:
        ep,ef,eb=profile
        parts.append(f'Populated-only validity: {pct(ep,ep+ef)} ({ep:,}/{ep+ef:,}); validity counting all {eb:,} blanks as failures: {pct(ep,ep+ef+eb)}.')
        if eb and f and c[BLANK]: parts.append(f'Blank values account for {pct(c[BLANK],f)} of failures; completeness contributes to low validity.')
    if sp['kind']=='one_to_one': parts.append('Two columns tested together; repeated names across different units or effective dates may be legitimate.')
    if sp['kind']=='conditional': parts.append('Label triggers requirement for Code; rows with absent Label are not evidence that Code is incorrect.')
    if r['n'] in {69,87,74,85}: parts.append('Confirm intended language/format and actual source mapping before cleaning.')
    return ' '.join(parts)


def export_audit(input_path):
    progress("Opening source workbook (read-only)...")
    src=load_workbook(input_path,read_only=True,data_only=True)
    try:
        headers,raw,records,fmts=read_data(find_sheet(src,POSITION_SHEET),POSITION_HEADER_ROW)
        progress(f"Loaded {len(records):,} source rows and {len(headers)} columns. Reading rule list...")
        rules=read_rules(src)
        mapping_present=any(norm(x)==norm(MAPPING_SHEET) for x in src.sheetnames)
    finally: src.close()
    if not records: raise ValueError('No data rows in Position Report.')
    hm=header_map(headers); registry=specs(); total=len(records)
    raw_by_row={i:v for (i,_),v in zip(records,raw)}; formats_by_row={i:v for (i,_),v in zip(records,fmts)}
    wb=Workbook(); rs=wb.active; rs.title='Rule Results'; fa=wb.create_sheet('Failure Analysis'); aa=wb.create_sheet('Attribute Analysis'); scope=wb.create_sheet('Audit Scope')
    title(rs,'POSITION | DATA QUALITY AUDIT',f'{total:,} source rows | As of: {REPORT_AS_OF} | Reconstructed rules, not certified Informatica results. Underlined failed counts open raw rows.')
    rh=['Rule Ref.','Importance','Attribute','Rule Name','Description','Rule Type','Informatica Last Result','Last Result Date','Measured Column(s)','Audit Result','Evaluated Records','Passed Records','Failed Records','Not Applicable','Not Assessed','Main Failure Reason','Cleaning Recommendation','Audit Status','Difference (pp)']
    style_header(rs,5,rh); widths(rs,[17,19,25,49,59,17,17,18,43,16,17,16,16,17,17,49,64,32,18]); rs.freeze_panes='D6'
    title(fa,'FAILURE ANALYSIS | WHY RULES FAIL','Primary reason per rule-row; percentages distinguish failure population, evaluated population and all source rows.')
    fh=['Rule Ref.','Importance','Attribute','Outcome','Reason / Pattern','Records','% of Rule Failures','% of Evaluated','% of All Source Rows','Raw Failed Rows','Interpretation']
    style_header(fa,5,fh); widths(fa,[17,18,26,18,43,16,19,19,19,20,100]); fa.freeze_panes='D6'
    title(aa,'ATTRIBUTE ANALYSIS | RELATED RULES','Same physical source rows; comparison restricted to records evaluated by both rules. Correlation is not causation.')
    ah=['Attribute','Rule A','Rule B','Dimension A','Dimension B','Measured A','Measured B','Common Evaluated','Failed Both','Failed A Only','Failed B Only','Passed Both','% Shared Failures (of either)','Interpretation']
    style_header(aa,5,ah); widths(aa,[27,17,17,19,19,43,43,16,16,16,16,16,21,100]); aa.freeze_panes='D6'
    title(scope,'AUDIT SCOPE | ASSUMPTIONS & LIMITATIONS',f'Source: {input_path.name} | Position sheet: {POSITION_SHEET} | {total:,} rows')
    sh=['Rule Ref.','Importance','Attribute','Rule Name','Rule Type','Historical Result','Reason / Status','Required Follow-up']
    style_header(scope,5,sh); widths(scope,[18,19,29,58,19,18,50,78]);
    ri=fi=ai=si=6; summaries=[]; evaluated={}; pending=[]; excluded=[]; alt_rows=[]; pick_profiles=[]
    for rule_index,r in enumerate(rules,1):
        progress(f"[Assessment {rule_index}/{len(rules)}] {r['ref']} ({r['attr']})")
        n=r['n']; a=sval(r['attr']); sp=registry.get(n); old=percent(r['last']); cols=None
        if norm(a) in EXCLUDED or n in EXCLUDED_IDS:
            excluded.append(r); write_row(scope,si,[r['ref'],r['imp'],a,r['name'],r['kind'],old,'Excluded: unavailable Attribute','Obtain missing source field in future; not counted as failed.'],2,(6,),50); si+=1; continue
        issue=''; follow=''
        if not sp: issue='Pending: no reconstructed logic'; follow='Confirm rule definition before assessment.'
        elif norm(a)!=norm(sp['attr']): issue='Pending: Attribute changed from registry'; follow='Confirm mapping or update specs() explicitly.'
        elif (cols:=resolve_cols(sp['cols'],hm)) is None: issue='Pending: required column missing'; follow='Confirm source header or mapping; do not count as failed.'
        elif sp['kind']=='picklist' and r['ref'] not in APPROVED_PICKLISTS:
            issue='Pending: approved reference list unavailable'; follow='Provide official allowed values and verify Type vs Label reference.'
            cv=Counter(sval(row[cols[0]]) if not blank(row[cols[0]]) else '<BLANK>' for _,row in records)
            for val,num in cv.most_common(): pick_profiles.append((r['ref'],a,cols[0],val,num,ratio(num,total),'Observed only; not proof of validity'))
        if issue:
            pending.append(r); write_row(rs,ri,[r['ref'],r['imp'],a,r['name'],r['desc'],r['kind'],old,r['date'],'; '.join(cols or (sp['cols'] if sp else ())),None,None,None,None,None,total,issue,follow,issue,None],2,(7,10),76); ri+=1
            write_row(scope,si,[r['ref'],r['imp'],a,r['name'],r['kind'],old,issue,follow],2,(6,),56); si+=1
            summaries.append([r['ref'],r['imp'],a,None,None,None,None,total,None,None,issue+'. '+follow]); continue
        allowed=APPROVED_PICKLISTS.get(r['ref']); res=evaluate(sp['kind'],cols,records,allowed)
        p,f,na,u=counts(res); assert p+f+na+u==total
        score=ratio(p,p+f); fail_reasons=Counter(v[1] for v in res.values() if v[0]==FAIL)
        main='; '.join(f'{k}: {v:,} ({pct(v,f)} of failures)' for k,v in fail_reasons.most_common()) if f else 'No failures detected among evaluated records.'
        advice=recommendation(sp['kind'],fail_reasons.most_common(1)[0][0]) if f else 'No correction indicated by this test.'
        evaluated[n]=(r,sp,cols,res)
        status='Reconstructed / provisional' + ('; '+sp['note'] if sp['note'] else '')
        write_row(rs,ri,[r['ref'],r['imp'],a,r['name'],r['desc'],r['kind'],old,r['date'],'; '.join(cols),score,p+f,p,f,na,u,main,advice,status,round((score-old)*100,2) if score is not None and old is not None else None],2,(7,10),88)
        if f:
            link(rs,ri,13,f"'{r['ref']}'!A1",f)
        progress(f"  Passed {p:,} | Failed {f:,} | N/A {na:,} | Not assessed {u:,}")
        ri+=1
        for state in (FAIL,NA,UNKNOWN):
            cs=Counter(v[1] for v in res.values() if v[0]==state)
            for reason,num in cs.most_common():
                write_row(fa,fi,[r['ref'],r['imp'],a,state,reason,num,ratio(num,f) if state==FAIL else None,ratio(num,p+f) if state==FAIL else None,ratio(num,total),'Open failed rows' if state==FAIL else None,recommendation(sp['kind'],reason) if state==FAIL else 'Outside rule evaluation; investigate unknown status if needed.'],2,(7,8,9),48)
                if state==FAIL: link(fa,fi,10,f"'{r['ref']}'!A1",'Open failed rows')
                fi+=1
        if not f and not na and not u:
            write_row(fa,fi,[r['ref'],r['imp'],a,PASS,'No failures',p,None,None,ratio(p,total),None,'All evaluated rows pass reconstructed test.'],2,(7,8,9),35); fi+=1
        validity=sp['kind'] in {'numeric','arabic','english','letters','domain','picklist'}
        blank_n=sum(blank(row[cols[0]]) for _,row in records)
        nonblank_ids={i for i,row in records if not blank(row[cols[0]])}
        ep=sum(res[i][0]==PASS for i in nonblank_ids); ef=sum(res[i][0]==FAIL for i in nonblank_ids)
        profile=(ep,ef,blank_n)
        summary=meeting_summary(r,sp,res,total,profile)
        summaries.append([r['ref'],r['imp'],a,score,p,f,na,u,ratio(ep,ep+ef) if validity else None,ratio(ep,ep+ef+blank_n) if validity else None,summary])
        for alt in sp['alts']:
            ac=resolve_cols([alt],hm)
            if not ac or ac==cols: continue
            ar=evaluate(sp['kind'],ac,records,allowed); ap,af,an,au=counts(ar); ascore=ratio(ap,ap+af)
            alt_rows.append([r['ref'],a,cols[0],ac[0],score,ascore,ap,af,an,au,old,'Alternative diagnostic only; score similarity is not proof of mapping.'])
    progress("Preparing failure breakdown, meeting summaries and related-rule analysis...")
    # Failure Analysis second table is on the same worksheet below the detailed table.
    finish_table(fa,5,fi-1,len(fh)); start=fi+3
    fa.cell(start,1,'MEETING SUMMARY | WHAT EXPLAINS EACH RESULT').font=Font(name='Calibri',size=15,bold=True,color=BLACK)
    ms=['Rule Ref.','Importance','Attribute','Audit Score','Passed','Failed','Not Applicable','Not Assessed','Populated-only Validity','Validity Including Blanks','Meeting-ready Explanation']
    style_header(fa,start+2,ms)
    for row,su in enumerate(summaries,start+3):
        n=int(su[0].split('_')[-1])
        if n in evaluated:
            r,sp,cols,res=evaluated[n]
            # Add the strongest related-rule contrast or shared-failure finding.
            related=[]
            for m,(r2,sp2,c2,res2) in evaluated.items():
                if m==n or norm(r2['attr'])!=norm(r['attr']): continue
                if {n,m}=={55,117}: continue
                common={i for i in res if res[i][0] in (PASS,FAIL) and res2[i][0] in (PASS,FAIL)}
                if not common: continue
                both=sum(res[i][0]==res2[i][0]==FAIL for i in common)
                only_this=sum(res[i][0]==FAIL and res2[i][0]==PASS for i in common)
                only_other=sum(res[i][0]==PASS and res2[i][0]==FAIL for i in common)
                if both or only_this or only_other:
                    msg=f"Related {r2['ref']}: {both:,} fail both, {only_this:,} fail this rule only and {only_other:,} fail the other only ({len(common):,} common evaluated)."
                    if cols[0]!=c2[0]: msg+=' Different primary columns; verify mapping.'
                    related.append((both+only_this+only_other,msg))
            if related: su[-1]+=' '+max(related,key=lambda x:x[0])[1]
            p,f,na,u=counts(res)
            if any(norm(x['attr'])==norm(r['attr']) for x in pending): su[-1]+=' Related rule(s) pending; do not infer their outcome.'
        write_row(fa,row,su,2,(4,9,10),145)
    fa.column_dimensions['K'].width=105
    # Pairwise cross-rule analysis on common evaluable records, never add rule counts as unique positions.
    groups=defaultdict(list)
    for n,(r,sp,cols,res) in evaluated.items(): groups[norm(r['attr'])].append(n)
    for _,ns in groups.items():
        for n,m in combinations(sorted(ns),2):
            ra,sa,ca,xa=evaluated[n]; rb,sb,cb,xb=evaluated[m]
            common={i for i in xa.keys() & xb.keys() if xa[i][0] in (PASS,FAIL) and xb[i][0] in (PASS,FAIL)}
            both=sum(xa[i][0]==xb[i][0]==FAIL for i in common); onlya=sum(xa[i][0]==FAIL and xb[i][0]==PASS for i in common); onlyb=sum(xa[i][0]==PASS and xb[i][0]==FAIL for i in common); pp=len(common)-both-onlya-onlyb
            shared_blank=sum(xa[i][0]==xb[i][0]==FAIL and xa[i][1] in (BLANK,'Code missing while Label exists') and xb[i][1] in (BLANK,'Code missing while Label exists') for i in common)
            text=f'{both:,} shared failures; {onlya:,} fail A only; {onlyb:,} fail B only; {pp:,} pass both. '
            if shared_blank: text+=f'{shared_blank:,} shared failures have missing-value reasons. '
            if ca[0]!=cb[0]: text+='Primary measured columns differ; do not infer same-field defect. '
            if {n,m}=={55,117}: text+='Potential duplicate rule; do not double-count corrective work. '
            if not common: text+='No common evaluated rows; comparison not possible. '
            text+='Investigate shared causes; overlap alone does not establish causation.'
            write_row(aa,ai,[ra['attr'],ra['ref'],rb['ref'],ra['kind'],rb['kind'],'; '.join(ca),'; '.join(cb),len(common),both,onlya,onlyb,pp,ratio(both,both+onlya+onlyb),text],pct_cols=(13,),height=80); ai+=1
    finish_table(aa,5,ai-1,len(ah))
    # Per-attribute meeting findings, including pending rules and differences in applicability.
    k=ai+3; aa.cell(k,1,'ATTRIBUTE SUMMARY | UNIQUE SOURCE ROWS').font=Font(name='Calibri',size=15,bold=True,color=BLACK)
    hh=['Attribute','Evaluated Rules','Pending Rules','Unique Failed Source Rows','Rule-Row Failures','Rows Failing Multiple Rules','Shared Blank-driven Rows','Interpretation']
    style_header(aa,k+2,hh); k+=3
    attrs=defaultdict(list)
    for r in rules:
        if r not in excluded: attrs[norm(r['attr'])].append(r)
    for key,rr in attrs.items():
        ct=Counter(); bc=Counter(); ids=[]; pend=[]
        for r in rr:
            if r['n'] not in evaluated: pend.append(r['ref']); continue
            ids.append(r['ref'])
            for i,v in evaluated[r['n']][3].items():
                if v[0]==FAIL:
                    ct[i]+=1
                    if v[1] in (BLANK,'Code missing while Label exists'): bc[i]+=1
        msg=f'{len(ct):,} distinct source rows account for {sum(ct.values()):,} rule-row failures. {sum(v>1 for v in bc.values()):,} rows have missing-value failures in multiple rules. Counts are source rows, not necessarily unique positions.'
        if pend: msg+=' Pending rules prevent a complete attribute assessment.'
        write_row(aa,k,[rr[0]['attr'],', '.join(ids),', '.join(pend),len(ct),sum(ct.values()),sum(v>1 for v in ct.values()),sum(v>1 for v in bc.values()),msg],height=72); k+=1
    # Optional alternate mapping assessment and observed picklist values live in scope, not official results.
    si+=3; scope.cell(si,1,'ALTERNATIVE COLUMN TESTS | DIAGNOSTIC ONLY').font=Font(name='Calibri',size=15,bold=True,color=BLACK); si+=2
    style_header(scope,si,['Rule Ref.','Attribute','Primary Column','Alternative Column','Primary Score','Alternative Score','Alt Passed','Alt Failed','Alt N/A','Alt Unknown','Historical Score','Interpretation']); si+=1
    for vals in alt_rows: write_row(scope,si,vals,pct_cols=(5,6,11),height=64); si+=1
    si+=3; scope.cell(si,1,'OBSERVED PICKLIST VALUES | NOT VALIDATED').font=Font(name='Calibri',size=15,bold=True,color=BLACK); si+=2
    style_header(scope,si,['Rule Ref.','Attribute','Column','Observed Value','Frequency','% of Source Rows','Interpretation']); si+=1
    for vals in pick_profiles: write_row(scope,si,vals,pct_cols=(6,),height=36); si+=1
    si+=3; scope.cell(si,1,'AUDIT POLICIES').font=Font(name='Calibri',size=15,bold=True,color=BLACK); si+=2; style_header(scope,si,['Topic','Policy / Limitation']); si+=1
    code_header=hm.get(norm('code')); date_header=hm.get(norm('effectiveStartDate'))
    duplicate_keys=Counter((sval(row[code_header]),sval(row[date_header]) if date_header else '') for _,row in records if code_header and not blank(row[code_header]))
    expected=set(registry)|EXCLUDED_IDS; supplied={r['n'] for r in rules}
    policies=[('Source scope',f'All non-empty source rows, including filtered/hidden rows. No effective-date deduplication. Report as-of: {REPORT_AS_OF}.'),('Original raw data','Values and numeric/date formats copied; raw cells use default white/black styling. Formulas use cached values. Source workbook is not changed. Refresh formula caches before running. Source row number is physical Excel row.'),('Source identity',f'{sum(v for v in duplicate_keys.values() if v>1):,} rows share a Position code/effectiveStartDate key (if available); no automatic removal.'),('Expected Mapping',f'Sheet present: {mapping_present}. Explicit rule-level registry and configurable primary columns reflect supplied mapping; not dynamically inferred from sheet.'),('Rule coverage',f'{len(rules)} Position rules read; {len(excluded)} excluded; {len(pending)} pending; {len(evaluated)} reconstructed. Expected but not in source: {", ".join(rid(n) for n in sorted(expected-supplied)) or "None"}.'),('Missing attributes','cust_Cust_Level6_type, cust_CS_PayScaleGroup, standardHours; seven associated expected rules excluded.'),('Validity blanks',f'VALIDITY_BLANKS_FAIL={VALIDITY_BLANKS_FAIL}; report also shows populated-only and blanks-as-fail scores. Null means blank/whitespace, not literal strings NULL or N/A.'),('Rule applicability',f'CONDITIONAL_NA_AS_PASS={CONDITIONAL_NA_AS_PASS}; active A/Active, inactive I/Inactive, unknown statuses not assessed. Pair rule requires both values.'),('Numerical codes','ASCII digits only; integral numeric Excel values accepted; textual leading zeros preserved.'),('Language',f'ASCII English letters; Arabic script letters and Arabic marks; ALLOW_LANGUAGE_SPACES={ALLOW_LANGUAGE_SPACES}. Case-sensitive domain values; no punctuation unless business rule confirmed.'),('One-to-one mapping','Global bidirectional on populated Code/Label pairs; label normalization NFC, whitespace and casefold. Historical renames, repeated labels in other units and locale differences are potential legitimate exceptions.'),('Historical results','Informatica dates may differ from current source, filter, denominator, locale and logic. Differences in percentage points are descriptive, not proof of incorrect mapping.'),('Reference data','No approved values inferred from frequency. Picklist rules pending unless APPROVED_PICKLISTS supplied.'),('Rule duplication','DQ_HR_055 and DQ_HR_117 potentially duplicate. Both kept; distinct source row counts avoid double counting within an attribute.'),('Navigation','Standard hyperlinks in .xlsx fallback. .xlsm macro navigation hides raw rule tabs when returning. Do not disable organizational security controls.'),('Remediation','A reconstructed failure is an investigation candidate, not proof of a production defect. Confirm mappings and business exceptions before correcting.')]
    for a,b in policies:
        write_row(scope,si,[a,b],height=70); scope.merge_cells(start_row=si,start_column=2,end_row=si,end_column=8); si+=1
    widths(scope,[19,26,32,55,19,20,49,78,18,18,18,70]);
    finish_table(rs,5,ri-1,len(rh))
    rs['A3']=f'{len(rules)} rules | {len(evaluated)} reconstructed | {len(pending)} pending | {len(excluded)} excluded | {total:,} source rows'
    rs['A3'].font=Font(name='Calibri',bold=True,color=BLACK)
    out=Path(OUTPUT_FOLDER); out.mkdir(parents=True,exist_ok=True)
    dest=out/'Position_DQ_Audit.xlsx'
    if dest.resolve()==Path(input_path).resolve() or dest.with_suffix('.xlsm').resolve()==Path(input_path).resolve(): raise ValueError('Output would overwrite source; use a different output folder.')
    progress("Preparing formatted summary sheets for streaming export...")
    output=Workbook(write_only=True)
    copy_summary_to_stream(wb,output)
    details=[(r,sp,res) for r,sp,cols,res in evaluated.values() if counts(res)[1]]
    all_failed=sum(counts(res)[1] for _,_,res in details)
    progress(f"Writing full raw rows: {len(details)} rule sheets, {all_failed:,} rule-row failures, {len(headers)} original columns")
    for idx,(r,sp,res) in enumerate(details,1):
        f=counts(res)[1]
        progress(f"[Details {idx}/{len(details)}] {r['ref']}: {f:,} failed rows")
        assert add_detail(output,r,sp,res,headers,raw_by_row,formats_by_row)==f
    progress("Compressing and saving Excel file. This can take several minutes with large exports...")
    tmp=dest.with_name(dest.stem+".partial.xlsx")
    try:
        output.save(tmp)
        tmp.replace(dest)
    except BaseException:
        if tmp.exists(): tmp.unlink()
        raise
    progress("Excel file saved successfully.")
    print(f'Created {dest} | Rules tested {len(evaluated)} | pending {len(pending)} | excluded {len(excluded)}')
    return dest

# Excel cannot navigate to an ordinary hidden sheet with a native hyperlink.
# Macro-enabled variant uses self-links and workbook events; plain .xlsx stays
# fully navigable with visible detail tabs. No change to security settings.
VBA = r'''
Option Explicit

Private Sub OpenRule(ByVal Sh As Object, ByVal c As Range)
    Dim dest As String, ws As Worksheet
    On Error GoTo NavigationError
    If c.Row < 6 Then Exit Sub
    If Sh.Name = "Rule Results" And c.Column = 13 Then
        If Not IsNumeric(c.Value2) Then Exit Sub
        If c.Value2 <= 0 Then Exit Sub
    ElseIf Sh.Name = "Failure Analysis" And c.Column = 10 Then
        If CStr(c.Value2) <> "Open failed rows" Then Exit Sub
    Else
        Exit Sub
    End If
    dest = CStr(Sh.Cells(c.Row, 1).Value2)
    If Not dest Like "DQ_HR_*" Then Exit Sub
    Set ws = Me.Worksheets(dest)
    ws.Visible = xlSheetVisible
    ws.Activate
    ws.Range("A1").Select
    Exit Sub
NavigationError:
    MsgBox "Unable to open rule details: " & Err.Description, vbExclamation
End Sub

Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    If Sh.Name = "Rule Results" Or Sh.Name = "Failure Analysis" Then
        OpenRule Sh, Target.Range
    End If
End Sub

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    If Target.CountLarge <> 1 Then Exit Sub
    If Target.Row < 6 Then Exit Sub
    If (Sh.Name = "Rule Results" And Target.Column = 13) Or _
       (Sh.Name = "Failure Analysis" And Target.Column = 10) Then
        If Target.Hyperlinks.Count > 0 Then
            Cancel = True
            OpenRule Sh, Target
        End If
    End If
End Sub

Private Sub HideDetails()
    Dim ws As Worksheet
    For Each ws In Me.Worksheets
        If ws.Name Like "DQ_HR_*" Then ws.Visible = xlSheetHidden
    Next ws
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.Name Like "DQ_HR_*" Then Exit Sub
    HideDetails
End Sub

Private Sub Workbook_Open()
    Me.Worksheets("Rule Results").Activate
    HideDetails
End Sub
'''


def create_macro_variant(xlsx):
    if not ENABLE_HIDDEN_NAVIGATION: return None
    progress("Trying optional hidden-sheet navigation in Excel (macro-enabled copy)...")
    if sys.platform!='win32':
        print('Hidden-tab navigation requires Windows desktop Excel. The .xlsx remains usable with visible detail tabs.')
        return None
    try:
        import win32com.client
    except ImportError:
        print('Optional pywin32 missing. Use the visible-tab .xlsx or install pywin32 if approved.')
        return None
    app=book=None
    target=xlsx.with_suffix('.xlsm')
    if target.resolve()==INPUT_FILE.resolve(): raise ValueError('Macro output would overwrite source.')
    try:
        progress("Launching desktop Excel for macro-enabled copy...")
        app=win32com.client.DispatchEx('Excel.Application')
        app.Visible=False; app.DisplayAlerts=False
        book=app.Workbooks.Open(str(xlsx.resolve()),UpdateLinks=0,ReadOnly=False)
        # If your IT policy blocks access to the VBA project, this raises an
        # exception and the normal .xlsx is retained. Do not bypass that policy.
        component=book.VBProject.VBComponents.Item(book.CodeName).CodeModule
        component.AddFromString(VBA)
        for sheet_name,col in [('Rule Results',13),('Failure Analysis',10)]:
            ws=book.Worksheets(sheet_name)
            # Snapshot hyperlinks because deleting one changes the collection.
            addresses=[]
            for j in range(1,ws.Hyperlinks.Count+1):
                h=ws.Hyperlinks.Item(j)
                if h.Range.Column==col and h.SubAddress.startswith("'DQ_HR_"):
                    addresses.append(h.Range.Address)
            for address in addresses:
                c=ws.Range(address); value=c.Value2
                c.Hyperlinks.Delete()
                ws.Hyperlinks.Add(Anchor=c,Address='',SubAddress=f"'{sheet_name}'!{address}",TextToDisplay=str(int(value)) if isinstance(value,(int,float)) else str(value))
                if sheet_name=='Rule Results': c.Value2=int(value)
                c.Font.Color=0; c.Font.Underline=2; c.Font.Bold=True
        book.Worksheets('Rule Results').Activate()
        for j in range(1,book.Worksheets.Count+1):
            ws=book.Worksheets(j)
            if ws.Name.startswith('DQ_HR_'): ws.Visible=0
        progress("Saving macro-enabled copy...")
        book.SaveAs(str(target.resolve()),FileFormat=52)
        print(f'Created hidden-tab version: {target}. Open in desktop Excel with organization-approved macros.')
        return target
    except Exception as e:
        print(f'Hidden-tab .xlsm could not be created: {e}\nUse the .xlsx with visible detail tabs and native hyperlinks. No security settings were changed.')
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
    progress('Position DQ Audit - FAST streaming version started')
    if not path.is_file(): raise FileNotFoundError(f'Change INPUT_FILE at the top of this script: {path}')
    dest=export_audit(path)
    macro=create_macro_variant(dest)
    progress(f'Finished. Open: {macro or dest}')

if __name__=='__main__':
    main()
