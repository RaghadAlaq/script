# -*- coding: utf-8 -*-
"""دليل تنظيف بيانات الوظائف: 16 قاعدة مرشحة للتنظيف / كلا المشكلتين.
Run: python Position_Cleansing_Guide_Final.py [source.xlsx] [--output path.xlsx]
Requires: pip install openpyxl
Read-only audit: does not change source data, autofill missing values or merge codes.
"""
from pathlib import Path
from collections import defaultdict
import argparse
import math
import re
import unicodedata
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# Optional: specify the input path here; otherwise a file picker is opened.
INPUT_FILE = None
EXPECTED_SCOPE = 12977  # informative only
HEADER_ROW = 1
SUMMARY = 'دليل التنظيف'
DARK = '0B2F86'
RED = 'FFC7CE'
RED_HEADER = 'B91C1C'
INK = '152839'
FILL_TOTAL = 'E2EAF5'
LINK = '1D4E9E'
CATS = ('blank', 'format', 'label_multi', 'code_multi')
CAT_TITLE = {
    'blank': 'صفوف فارغة',
    'format': 'مخالفة الصيغة أو اللغة',
    'label_multi': 'مسمى مرتبط بأكثر من كود',
    'code_multi': 'كود مرتبط بأكثر من مسمى',
}
CAT_SHORT = {'blank':'فراغات', 'format':'صيغة', 'label_multi':'مسميات', 'code_multi':'أكواد'}
RULES_CODE = {1:54, 2:80, 3:57, 4:70, 5:60, 6:78}
RULES_MAP = {2:81, 3:58, 4:72, 5:61, 6:77}
RULES_TYPE = {1:63, 2:53, 3:94, 4:75, 5:84}
STYLE_CACHE = {}
def fmt_id(n): return f'DQ_HR_{n:03d}'
def code(l): return f'Level {l} (Code)'
def label(l): return f'Level {l} (Label)'
def typ(l): return f'Level {l} Type (Picklist Label)'
def blank(v):
    return v is None or (isinstance(v, str) and not v.strip()) or (isinstance(v, float) and math.isnan(v))
def string(v):
    if blank(v): return ''
    if isinstance(v, float) and math.isfinite(v) and v.is_integer(): return str(int(v))
    return str(v).strip()
def norm(v): return re.sub(r'\s+', ' ', unicodedata.normalize('NFC', string(v))).casefold()
def code_ok(v): return not isinstance(v,bool) and bool(re.fullmatch(r'[0-9]+', string(v)))
def type_ok(v): return bool(re.fullmatch(r'[A-Za-z ]+', string(v)))
def internal(sheet, cell='A1'): return "'" + sheet.replace("'", "''") + "'!" + cell
def choose_input():
    if INPUT_FILE: return Path(INPUT_FILE)
    try:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk(); root.withdraw(); root.attributes('-topmost',True)
        path=filedialog.askopenfilename(title='اختر تقرير الوظائف الأصلي',filetypes=[('Excel','*.xlsx *.xlsm')])
        root.destroy()
        if path: return Path(path)
    except Exception: pass
    raise ValueError('يرجى تمرير مسار ملف Excel الأصلي عند التشغيل.')

def read_source(path, sheet_name=None):
    wb=load_workbook(path, read_only=True, data_only=True)
    try:
        choices=[s for s in wb.sheetnames if norm(s) in ('position report','postion report')]
        if sheet_name:
            if sheet_name not in wb.sheetnames: raise ValueError(f'Sheet not found: {sheet_name}')
            ws=wb[sheet_name]
        elif len(choices)==1: ws=wb[choices[0]]
        else: raise ValueError(f'حدد ورقة المصدر باستخدام --sheet. الأوراق: {wb.sheetnames}')
        data=ws.iter_rows(min_row=HEADER_ROW)
        head=next(data,None)
        if not head: raise ValueError('Empty report.')
        headers=[string(c.value) for c in head]
        while headers and not headers[-1]: headers.pop()
        if not headers or any(not x for x in headers): raise ValueError('Source has missing headers; check HEADER_ROW.')
        index={}
        for i,h in enumerate(headers):
            if norm(h) in index: raise ValueError(f'Duplicate header: {h}')
            index[norm(h)]=i
        required=['effectiveStatus','employeeClass (Picklist Label)'] + [code(l) for l in range(1,7)] + [label(l) for l in range(2,7)] + [typ(l) for l in range(1,6)]
        missing=[h for h in required if norm(h) not in index]
        if missing: raise ValueError('Required columns missing: '+', '.join(missing))
        def idx(h): return index[norm(h)]
        formats={}; rows=[]; total=0
        status_i=idx('effectiveStatus'); class_i=idx('employeeClass (Picklist Label)')
        for source_row, raw in enumerate(data, HEADER_ROW+1):
            cells=list(raw[:len(headers)])
            values=tuple(c.value for c in cells) + (None,)*max(0,len(headers)-len(cells))
            if all(blank(v) for v in values): continue
            total+=1
            if norm(values[status_i])!='a' or norm(values[class_i]) not in ('employees','civil services'): continue
            fmts=tuple(getattr(c,'number_format','General') or 'General' for c in cells)+('General',)*max(0,len(headers)-len(cells))
            rows.append((source_row,values,fmts))
        if not rows: raise ValueError('No records match Active (A) / Employees / Civil Services.')
        print(f'Source: {total:,} | Approved scope: {len(rows):,} | Excluded: {total-len(rows):,}',flush=True)
        if len(rows)!=EXPECTED_SCOPE:
            print(f'Warning: last audited scope was {EXPECTED_SCOPE:,}; keeping ALL {len(rows):,} matching records.',flush=True)
        return ws.title, headers, index, rows, total
    finally: wb.close()

def gather(headers, idx, rows):
    groups=[]
    for l in range(1,7):
        ci=idx[norm(code(l))]
        li=idx.get(norm(label(l)))
        mapping=l in RULES_MAP
        cols=(ci,li) if mapping else (ci,)
        rules=[RULES_CODE[l]] + ([RULES_MAP[l]] if mapping else [])
        g={'key':f'L{l} Code','fields':cols,'names':', '.join(headers[i] for i in cols),'level':l,'kind':'code','rules':rules,'events':{c:[] for c in CATS}}
        c_to_l=defaultdict(set); l_to_c=defaultdict(set)
        if mapping:
            for _,v,_ in rows:
                if not blank(v[ci]) and not blank(v[li]):
                    c_to_l[string(v[ci])].add(norm(v[li])); l_to_c[norm(v[li])].add(string(v[ci]))
        for rec in rows:
            _,v,_=rec
            c=v[ci]; lv=v[li] if li is not None else None
            if blank(c):
                reason='الكود والمسمى فارغان؛ تحقق من انطباق المستوى' if blank(lv) else 'الكود فارغ والمسمى معبأ؛ تحقق من المصدر'
                g['events']['blank'].append((rec,reason,''))
            elif not code_ok(c):
                g['events']['format'].append((rec,'الكود لا يتكون من الأرقام الإنجليزية 0–9 فقط',''))
            if mapping and not blank(c) and not blank(lv):
                codes=l_to_c[norm(lv)]
                labels=c_to_l[string(c)]
                if len(codes)>1:
                    g['events']['label_multi'].append((rec,'المسمى نفسه مرتبط بأكثر من كود؛ راجع الوحدة الأم ودليل الهيكل', ' | '.join(sorted(codes))))
                if len(labels)>1:
                    g['events']['code_multi'].append((rec,'الكود نفسه مرتبط بأكثر من مسمى؛ راجع التاريخ ودليل الهيكل', ' | '.join(sorted(labels))))
        g['mapping']=mapping
        groups.append(g)
        if l in RULES_TYPE:
            ti=idx[norm(typ(l))]
            t={'key':f'L{l} Type','fields':(ti,), 'names':headers[ti], 'level':l,'kind':'type','rules':[RULES_TYPE[l]],'mapping':False,'events':{c:[] for c in CATS}}
            for rec in rows:
                v=rec[1][ti]
                if blank(v): t['events']['blank'].append((rec,'نوع المستوى فارغ؛ تحقق من انطباق المستوى وإلزامية الحقل',''))
                elif not type_ok(v): t['events']['format'].append((rec,'نوع المستوى لا يتكون من الحروف الإنجليزية والمسافات الداخلية فقط',''))
            groups.append(t)
    return groups

def xcell(ws, value, role='normal', fmt=None, link=None):
    c=WriteOnlyCell(ws,value=value)
    if isinstance(value,str): c.data_type='s'  # source strings must never become Excel formulas
    key=(role,fmt or 'General',bool(link))
    if key not in STYLE_CACHE:
        font=Font(name='Arial',size=10,color=INK)
        alignment=Alignment(vertical='center',wrap_text=True,horizontal='right')
        fill=None
        if role in ('header','red_header'):
            font=Font(name='Arial',size=10,bold=True,color='FFFFFF')
            fill=PatternFill('solid',fgColor=RED_HEADER if role=='red_header' else DARK)
            alignment=Alignment(vertical='center',wrap_text=True,horizontal='center')
        elif role=='red': fill=PatternFill('solid',fgColor=RED)
        elif role=='total': fill=PatternFill('solid',fgColor=FILL_TOTAL); font=Font(name='Arial',size=10,bold=True,color=INK)
        elif role=='title': font=Font(name='Arial',size=15,bold=True,color=DARK)
        elif role=='number': alignment=Alignment(vertical='center',horizontal='center')
        elif role=='note': font=Font(name='Arial',size=10,color='475569')
        if link: font=Font(name='Arial',size=10,bold=True,color=LINK,underline='single')
        c.font=font; c.alignment=alignment
        if fill: c.fill=fill
        if fmt: c.number_format=fmt
        STYLE_CACHE[key]=c._style
    else: c._style=STYLE_CACHE[key]
    if link: c.hyperlink=Hyperlink(ref='A1',location=link,display=str(value))
    return c

def init(ws,widths,freeze='A5'):
    ws.sheet_view.rightToLeft=True
    ws.sheet_view.showGridLines=False
    ws.freeze_panes=freeze
    ws.sheet_format.defaultRowHeight=20
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w

def title_rows(ws,title,note,back=None):
    ws.row_dimensions[1].height=28
    ws.row_dimensions[2].height=34
    ws.row_dimensions[3].height=25
    ws.append([xcell(ws,title,'title')])
    ws.append([xcell(ws,note,'note')])
    ws.append([xcell(ws,'العودة إلى دليل التنظيف','normal',link=internal(SUMMARY))] if back else [xcell(ws,'اضغط على أي عدد غير صفري لفتح السجلات؛ لا تُعدّل البيانات تلقائياً.','note')])

def merge_top(ws,n):
    for r in (1,2,3): ws.merged_cells.add(f'A{r}:{get_column_letter(n)}{r}')

def summary_sheet(wb, groups, count, total, all_names):
    ws=wb.create_sheet(SUMMARY)
    widths=[52,17,18,26,26,13,38,68]
    init(ws,widths,'B5'); merge_top(ws,len(widths))
    title_rows(ws,'دليل تنظيف بيانات الوظائف',f'النطاق: Active (A) | Employees و Civil Services | {count:,} سجل من {total:,} | 16 قاعدة مرشحة؛ الأعداد لا تمثل وظائف فريدة.')
    headers=['الأعمدة المقاسة','صفوف فارغة','مخالفة الصيغة أو اللغة','مسمى مرتبط بأكثر من كود (صفوف)','كود مرتبط بأكثر من مسمى (صفوف)','عدد القواعد','القواعد المتأثرة','الإجراء المطلوب']
    ws.row_dimensions[4].height=44
    ws.append([xcell(ws,v,'header') for v in headers])
    for i,g in enumerate(groups,5):
        ws.row_dimensions[i].height=52
        out=[xcell(ws,g['names'])]
        for cat in CATS:
            if cat in ('label_multi','code_multi') and not g['mapping']:
                out.append(xcell(ws,'—','number')); continue
            n=len(g['events'][cat]); out.append(xcell(ws,n,'number','#,##0',internal(all_names[(g['key'],cat)]) if n else None))
        note='راجع الفراغات فقط إذا كان المستوى/الحقل إلزامياً؛ صحح الصيغة المخالفة إن وجدت.'
        if g['mapping']: note+=' راجع تكرار المسميات والأكواد مع OD وفق الوحدة الأم والتاريخ قبل أي تعديل.'
        out.extend([xcell(ws,len(g['rules']),'number'),xcell(ws,'، '.join(fmt_id(n) for n in g['rules'])),xcell(ws,note)])
        ws.append(out)
    ws.auto_filter.ref=f'A4:H{4+len(groups)}'
    tot=[xcell(ws,'الإجمالي (تكرارات حسب الحقول)','total')]
    for cat in CATS:
        n=sum(len(g['events'][cat]) for g in groups)
        tot.append(xcell(ws,n,'total','#,##0',internal(all_names[('total',cat)]) if n else None))
    tot += [xcell(ws,sum(len(g['rules']) for g in groups),'total'),xcell(ws,'','total'),xcell(ws,'الوظيفة الواحدة قد تظهر في أكثر من حقل أو حالة؛ لا يُجمع العدد كوظائف فريدة.','total')]
    ws.row_dimensions[5+len(groups)].height=40
    ws.append(tot)

def raw_value(ws,v,fmt,red=False):
    # Only allocate styles where needed, preserving source display formatting.
    if red: return xcell(ws,v,'red',fmt)
    if isinstance(v,str) and (v.startswith('=') or v in ('#N/A','#VALUE!','#REF!','#DIV/0!','#NAME?','#NUM!','#NULL!')):
        return xcell(ws,v,'normal',fmt)
    if fmt!='General': return xcell(ws,v,'normal',fmt)
    return v

def priority_cols(headers,index,g):
    measured=list(g['fields'])
    context=[]
    for name in ('code','externalName (Label)','externalName','effectiveStatus','employeeClass (Picklist Label)','effectiveStartDate','effectiveEndDate',label(g['level']), code(g['level'])):
        j=index.get(norm(name))
        if j is not None and j not in measured and j not in context: context.append(j)
    for l in range(1,g['level']):
        for name in (code(l),label(l)):
            j=index.get(norm(name))
            if j is not None and j not in measured and j not in context: context.append(j)
    return measured+context+[i for i in range(len(headers)) if i not in measured and i not in context]

def detail_sheet(wb,g,cat,name,headers,index,events,source_sheet):
    ws=wb.create_sheet(name)
    # Include all original report columns. Keep measured columns at front,
    # followed by key identifiers and parent hierarchy, to ease review.
    order=priority_cols(headers,index,g)
    measured=set(g['fields'])
    # For a blank/format check, only actual single measured field is red;
    # for mapping checks, both Code and Label are red.
    if cat in ('blank','format'): measured={g['fields'][0]}
    labels=['صف المصدر في Excel','سبب المراجعة','القيم المرتبطة']+[headers[i] for i in order]
    widths=[17,52,40]+[30 if j in measured else 22 for j in order]
    init(ws,widths,'D5'); merge_top(ws,min(12,len(labels)))
    note=f'{len(events):,} سجل | {source_sheet} | لا تُعدّل الفراغات أو تكرار المسميات إلا بعد اعتماد صحة الحالة.'
    title_rows(ws,f"{g['key']} — {CAT_TITLE[cat]}",note,back=True)
    ws.row_dimensions[4].height=42
    ws.append([xcell(ws,v,'red_header' if i>=3 and order[i-3] in measured else 'header') for i,v in enumerate(labels)])
    for (source_row,values,fmts),reason,related in events:
        ws.append([source_row,reason,related]+[raw_value(ws,values[i],fmts[i],i in measured) for i in order])
    ws.auto_filter.ref=f'A4:{get_column_letter(len(labels))}{4+len(events)}'

def total_sheet(wb,groups,cat,name,detail_names,index):
    ws=wb.create_sheet(name)
    init(ws,[24,52,17,22,28,30,32,56,40],'D5'); merge_top(ws,9)
    n=sum(len(g['events'][cat]) for g in groups)
    title_rows(ws,f'إجمالي {CAT_TITLE[cat]}',f'{n:,} تكرار على مستوى الحقول؛ قد يتكرر رقم الوظيفة نفسه. اضغط على المجموعة لرؤية تفاصيلها.',back=True)
    names=['المجموعة (تفاصيل)','الأعمدة','صف المصدر','Position Code','القيمة المقاسة','المسمى المقاس','القواعد المتأثرة','سبب المراجعة','القيم المرتبطة']
    ws.row_dimensions[4].height=40
    ws.append([xcell(ws,v,'red_header' if i in (4,5) else 'header') for i,v in enumerate(names)])
    pos_i=index.get(norm('code'))
    # Excel limit for hyperlinks per sheet: source data here is well below 65,530.
    # On unusually large reports, only one link per group is needed.
    for g in groups:
        data=g['events'][cat]
        if not data: continue
        for i,((sr,values,fmts),reason,related) in enumerate(data):
            first=g['fields'][0]
            second=g['fields'][1] if cat in ('label_multi','code_multi') and len(g['fields'])>1 else None
            group_link=internal(detail_names[(g['key'],cat)],f'A{5+i}') if n<=65000 and i<1000000 else (internal(detail_names[(g['key'],cat)]) if not i else None)
            rule_ids=([g['rules'][-1]] if cat in ('label_multi','code_multi') else [g['rules'][0]])
            ws.append([xcell(ws,g['key'],link=group_link), g['names'],sr,
                       raw_value(ws,values[pos_i],fmts[pos_i]) if pos_i is not None else '',
                       raw_value(ws,values[first],fmts[first],True),
                       raw_value(ws,values[second],fmts[second],True) if second is not None else xcell(ws,None,'red'),
                       ', '.join(fmt_id(r) for r in rule_ids),reason,related])
    ws.auto_filter.ref=f'A4:I{4+n}'

def main(source, target=None, sheet=None):
    source=Path(source)
    target=Path(target) if target else source.with_name('Position_Cleansing_Guide_Final.xlsx')
    if source.resolve()==target.resolve(): raise ValueError('Output must be separate from the original source.')
    source_sheet,headers,index,rows,total=read_source(source,sheet)
    groups=gather(headers,index,rows)
    all_names={}
    for g in groups:
        for cat in CATS:
            if g['events'][cat]: all_names[(g['key'],cat)]=f"{g['key']} {CAT_SHORT[cat]}"
    for cat in CATS:
        if any(g['events'][cat] for g in groups): all_names[('total',cat)]=f'إجمالي {CAT_SHORT[cat]}'
    wb=Workbook(write_only=True)
    summary_sheet(wb,groups,len(rows),total,all_names)
    for g in groups:
        print(f"{g['key']}: "+', '.join(f'{c}={len(g["events"][c]):,}' for c in CATS),flush=True)
        for cat in CATS:
            if g['events'][cat]: detail_sheet(wb,g,cat,all_names[(g['key'],cat)],headers,index,g['events'][cat],source_sheet)
    for cat in CATS:
        if ('total',cat) in all_names: total_sheet(wb,groups,cat,all_names[('total',cat)],all_names,index)
    target.parent.mkdir(parents=True,exist_ok=True)
    wb.save(target)
    print(f'Completed: {target.resolve()}',flush=True)
    return target

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source',nargs='?',type=Path)
    parser.add_argument('--output',type=Path)
    parser.add_argument('--sheet',help='Override default Position Report / Postion Report sheet')
    a=parser.parse_args()
    main(a.source or choose_input(),a.output,a.sheet)
