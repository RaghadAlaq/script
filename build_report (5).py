# -*- coding: utf-8 -*-
# =====================================================================
#  عرض تحليل السموم لعام 2026 — مولّد ملف HTML
# =====================================================================
#  ضعي المسارات هنا ثم شغّلي الملف:  python build_report.py
#  (اتركي أي مسار فارغاً "" إذا لم يكن متوفراً)
# ---------------------------------------------------------------------

EMAIL_IMAGE   = r""   # صورة البريد (تعميم توثيق التواصل)

CONTACT_IMAGES = [     # صور محاضر الاتصال (5 صور)
    r"",
    r"",
    r"",
    r"",
    r"",
]

POSTER_IMAGE  = r""   # صورة نشرة شاشات التوقف

EMPLOYEES_EXCEL = r""  # ملف Excel لقائمة الموظفين
EMPLOYEES_SHEET = ""   # اسم الورقة (فارغ = الورقة الأولى)

NOTES_EXCEL   = r""   # ملف Excel لملاحظات إدارة الأداء (اختياري)
NOTES_SHEET   = ""

OUTPUT_FILE   = r"عرض تحليل السموم 2026.html"

# =====================================================================

import base64, datetime, html, mimetypes, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))


def _path(p):
    p = (p or "").strip().strip('"')
    if not p:
        return ""
    if not os.path.isabs(p):
        p = os.path.join(HERE, p)
    if not os.path.isfile(p):
        print("تنبيه: الملف غير موجود:", p)
        return ""
    return p


def img_tag(p, group, alt):
    p = _path(p)
    if not p:
        return ""
    mime = mimetypes.guess_type(p)[0] or "image/png"
    with open(p, "rb") as f:
        data = base64.b64encode(f.read()).decode("ascii")
    return f'<img class="pic" data-g="{group}" alt="{html.escape(alt)}" src="data:{mime};base64,{data}">'


def _cell(v):
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%d/%m/%Y") if (v.hour, v.minute) == (0, 0) else v.strftime("%d/%m/%Y %H:%M")
    if isinstance(v, datetime.date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def excel_table(p, sheet, tid):
    p = _path(p)
    if not p:
        return ""
    try:
        import openpyxl
    except ImportError:
        sys.exit("يلزم تثبيت openpyxl:  pip install openpyxl")
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = [[_cell(v) for v in r] for r in ws.iter_rows(values_only=True)]
    wb.close()
    rows = [r for r in rows if any(r)]
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    keep = [i for i in range(width) if any(r[i] for r in rows)]
    rows = [[r[i] for i in keep] for r in rows]
    head, body = rows[0], rows[1:]
    th = "".join(f"<th>{html.escape(h)}</th>" for h in head)
    tr = "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in r) + "</tr>" for r in body)
    return (f'<div class="tools"><input class="search" placeholder="بحث" data-for="{tid}"><span class="count"></span></div>'
            f'<div class="tw"><table id="{tid}"><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table></div>')


def drop(page, key):
    return re.sub(r"<!--OPT:%s-->.*?<!--/OPT:%s-->" % (key, key), "", page, flags=re.S)


def build():
    page = TEMPLATE
    parts = {
        "email": img_tag(EMAIL_IMAGE, "email", "تعميم بشأن توثيق التواصل مع الموظفين أو ذويهم"),
        "poster": img_tag(POSTER_IMAGE, "poster", "تصميم نشرة توعوية على شاشات التوقف"),
        "contacts": "".join(
            f'<div class="ph">{t}</div>'
            for t in (img_tag(p, "contacts", f"محضر الاتصال {i + 1}") for i, p in enumerate(CONTACT_IMAGES)) if t),
        "employees": excel_table(EMPLOYEES_EXCEL, EMPLOYEES_SHEET, "tEmp"),
        "notes": excel_table(NOTES_EXCEL, NOTES_SHEET, "tNotes"),
    }
    for key, content in parts.items():
        if content:
            page = page.replace("{{%s}}" % key.upper(), content)
        else:
            page = drop(page, key)
    page = re.sub(r"<!--/?OPT:\w+-->", "", page)
    out = OUTPUT_FILE if os.path.isabs(OUTPUT_FILE) else os.path.join(HERE, OUTPUT_FILE)
    with open(out, "w", encoding="utf-8") as f:
        f.write(page)
    print("تم إنشاء الملف:", out)


TEMPLATE = r"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>عرض تحليل السموم لعام 2026</title>
<style>
:root{
  --navy:#152446;--tif:#4BB8C4;--grn:#89A563;--red:#B23A3A;
  --ink:#152446;--muted:#5B6475;--line:#DDE3EC;--soft:#F2F5F9;
  --grad:linear-gradient(90deg,#89A563,#4BB8C4 55%,#2F6DB5);
}
*{box-sizing:border-box;min-width:0}
html,body{margin:0;height:100%}
body{font-family:Somar,"Segoe UI",Tahoma,Arial,sans-serif;color:var(--ink);background:#F3F6F9;font-size:14px;line-height:1.5;overflow:hidden}

.lights{position:fixed;inset:0;z-index:0;pointer-events:none;overflow:hidden}
.lights i{position:absolute;border-radius:50%;filter:blur(70px);opacity:.55;animation:drift 26s ease-in-out infinite alternate}
.lights i:nth-child(1){width:520px;height:520px;background:#CDEDF0;top:-160px;right:8%}
.lights i:nth-child(2){width:620px;height:620px;background:#DDE9CF;bottom:-260px;left:-120px;animation-duration:32s}
.lights i:nth-child(3){width:420px;height:420px;background:#D9DFEC;top:35%;left:38%;animation-duration:38s}
@keyframes drift{to{transform:translate(40px,30px) scale(1.08)}}
@media (prefers-reduced-motion:reduce){.lights i{animation:none}*{transition:none!important;animation:none!important}}

.app{position:relative;z-index:1;display:grid;grid-template-columns:260px 1fr;height:100%}

.nav{background:rgba(255,255,255,.72);backdrop-filter:blur(10px);border-inline-start:1px solid var(--line);display:flex;flex-direction:column;padding:26px 18px 18px}
.nav .brand{font-weight:700;font-size:16px;line-height:1.35}
.nav .brand small{display:block;font-weight:400;color:var(--muted);font-size:12px;margin-top:4px}
.nav .gl{height:3px;width:90px;background:var(--grad);border-radius:3px;margin:12px 0 18px}
.app>*{min-height:0}
.nav{height:100%;overflow:hidden}
.nav ol{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:2px;overflow-y:auto;flex:1;min-height:0;scrollbar-width:thin}
.nav button{all:unset;cursor:pointer;display:flex;gap:10px;align-items:baseline;width:100%;padding:9px 10px;border-radius:8px;font-size:13px;color:var(--muted)}
.nav button b{font-weight:600;font-size:11px;color:#9AA3AF;width:18px;flex:none}
.nav button:hover{background:var(--soft);color:var(--ink)}
.nav button[aria-current=true]{background:var(--navy);color:#fff}
.nav button[aria-current=true] b{color:var(--tif)}
.nav button:focus-visible{outline:2px solid var(--tif)}
.nav .foot{margin-top:auto;font-size:11px;color:#9AA3AF;padding-top:14px}

main{overflow:auto;padding:30px 40px 70px;scroll-behavior:smooth}
.slide{display:none;max-width:1320px;margin:0 auto;animation:in .35s ease both}
.slide.on{display:block}
@keyframes in{from{opacity:0;transform:translateY(8px)}}
.head{display:flex;justify-content:space-between;align-items:flex-start;gap:20px;margin-bottom:22px}
.head .date{color:var(--red);font-size:12px;margin-bottom:4px}
.head h1{margin:0;font-size:24px;line-height:1.3;font-weight:700;text-wrap:balance}
.head .gl{height:3px;width:120px;background:var(--grad);border-radius:3px;margin-top:10px}
.head .sub{color:var(--muted);font-size:14px;margin-top:8px}
.pager{position:fixed;bottom:18px;left:24px;z-index:2;display:flex;gap:8px;align-items:center;background:rgba(255,255,255,.85);border:1px solid var(--line);border-radius:999px;padding:5px 8px;font-size:12px;color:var(--muted)}
.pager button{all:unset;cursor:pointer;width:30px;height:30px;border-radius:50%;display:grid;place-items:center;color:var(--navy);font-size:16px}
.pager button:hover{background:var(--soft)}

.card{background:rgba(255,255,255,.88);border:1px solid var(--line);border-radius:12px}
.btn{all:unset;cursor:pointer;background:var(--navy);color:#fff;border-radius:999px;padding:10px 24px;font-weight:600;font-size:13px;display:inline-flex;gap:8px;align-items:center}
.btn:hover{background:#22365f}
.btn:focus-visible{outline:2px solid var(--tif);outline-offset:2px}
.btn.ghost{background:transparent;color:var(--navy);border:1px solid var(--navy)}
.link{all:unset;cursor:pointer;color:#1F5F99;font-size:13px;border-bottom:1px solid currentColor}
.r{color:var(--red)} .g{color:#5E8040} .m{color:var(--muted)}


.tools{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:10px}
.search{border:1px solid var(--line);background:#fff;border-radius:8px;padding:8px 12px;font:inherit;font-size:13px;width:240px}
.search:focus{outline:2px solid var(--tif);border-color:transparent}
.count{font-size:12px;color:var(--muted)}
.tw{overflow:auto;border-radius:10px;border:1px solid var(--line);background:#fff}
table{border-collapse:collapse;width:100%;font-size:12.5px}
th{background:var(--navy);color:#fff;font-weight:600;padding:10px 8px;text-align:center;vertical-align:middle;border-inline-start:1px solid #2A3A5E;line-height:1.35}
td{padding:9px 8px;text-align:center;border-top:1px solid #EEF1F5;border-inline-start:1px solid #EEF1F5;vertical-align:middle}
td{unicode-bidi:plaintext}
td.t{text-align:right;min-width:220px}
#tNon td:nth-child(2),#tRef td:nth-child(2){min-width:130px}
td.id{font-weight:700;font-variant-numeric:tabular-nums}
tbody tr:nth-child(even) td{background:#FAFBFC}
tbody tr:hover td{background:#EEF7F8}
tr.hl td{background:#FBF3DA!important}
th.grp{font-size:14px;padding:8px}
th.g1{background:#DDF0F2;color:var(--navy)} th.g2{background:#E4EDD8;color:var(--navy)}
.nowrap{white-space:nowrap}


.status{display:grid;grid-template-columns:repeat(8,minmax(0,1fr));gap:10px;margin-bottom:24px}
.st{padding:12px 12px 14px;text-align:center}
.st .lab{display:flex;gap:6px;align-items:center;justify-content:center;font-size:12px;color:var(--muted)}
.st .lab i{width:8px;height:8px;border-radius:50%;flex:none}
.st .top{font-size:12px;color:var(--muted);margin-top:6px}
.st .big{font-size:28px;font-weight:700;line-height:1.1}
.pill{display:inline-block;padding:3px 12px;border-radius:999px;background:#E7EFDC;color:#4E6B33;font-weight:600;font-size:12px}


.dash{display:grid;grid-template-columns:1fr 1fr;gap:18px}
.panel{padding:0;overflow:hidden}
.panel h2{margin:0;background:var(--navy);color:#fff;font-size:16px;padding:11px 18px;font-weight:700}
.panel .body{padding:14px}
.kpis{display:grid;gap:8px}
.kpi{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 6px;text-align:center}
.kpi .n{font-size:26px;font-weight:700;line-height:1.1;font-variant-numeric:tabular-nums}
.kpi .n sup{font-size:12px;color:var(--red);margin-inline-start:3px}
.kpi .l{font-size:11px;color:var(--muted);margin-top:4px;line-height:1.3}
.kpi.go{cursor:pointer;transition:border-color .2s,transform .2s}
.kpi.go:hover{border-color:var(--tif);transform:translateY(-2px)}
.kpi.go .l::after{content:" ↖";color:var(--tif)}
.prog{display:flex;align-items:center;gap:18px;margin:12px 0;background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 16px}
.prog h3{margin:0 0 6px;font-size:14px}
.legend{display:flex;gap:16px;font-size:12px;color:var(--muted);flex-wrap:wrap}
.legend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-inline-end:6px;vertical-align:-1px}
.donut{width:96px;height:96px;flex:none;position:relative}
.donut svg{width:100%;height:100%;transform:rotate(-90deg)}
.donut circle{fill:none;stroke-width:9}
.donut .arc{stroke:var(--tif);stroke-linecap:round;transition:stroke-dashoffset 1.1s cubic-bezier(.2,.7,.2,1)}
.donut span{position:absolute;inset:0;display:grid;place-items:center;font-weight:700;font-size:18px}
.sec{background:var(--soft);border-radius:8px;padding:7px 12px;font-weight:700;font-size:13px;margin:6px 0 8px}
.note{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 14px;font-size:12.5px}
.note b.h{display:block;font-size:13px;margin-bottom:2px}
.note .nl{color:var(--red);font-weight:700;margin-bottom:4px}
.note ol{margin:0;padding-inline-start:18px}
.note p{margin:0 0 4px}
.foot2{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-top:16px}


.ports{display:grid;grid-template-columns:1fr 300px;gap:18px;align-items:start}
.chart{padding:16px 18px}
.chart .top{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:12px;flex-wrap:wrap}
.chart h3{margin:0;font-size:15px}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:999px;overflow:hidden;font-size:12px}
.seg button{all:unset;cursor:pointer;padding:6px 14px;color:var(--muted)}
.seg button[aria-pressed=true]{background:var(--navy);color:#fff}
.rows{display:grid;gap:4px}
.prow{display:grid;grid-template-columns:230px 1fr 90px 52px;gap:12px;align-items:center;font-size:12.5px;padding:3px 6px;border-radius:6px}
.prow:hover{background:#EEF7F8}
.prow .nm{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.track{height:14px;position:relative}
.outer{position:absolute;inset-block:0;right:0;background:#CFEBEE;border-radius:3px;transition:width .9s cubic-bezier(.2,.7,.2,1)}
.inner{position:absolute;inset-block:0;right:0;background:var(--navy);border-radius:3px}
.prow .nums{color:var(--muted);font-variant-numeric:tabular-nums;text-align:left;white-space:nowrap}
.prow .pc{font-weight:700;text-align:left;font-variant-numeric:tabular-nums}
.rowshead{display:grid;grid-template-columns:230px 1fr 90px 52px;gap:12px;font-size:11px;color:var(--muted);padding:0 6px 6px;border-bottom:1px solid var(--line);margin-bottom:6px}
.side{display:flex;flex-direction:column;gap:14px}
.big35{padding:18px;text-align:center}
.big35 .donut{width:140px;height:140px;margin:10px auto}
.big35 .donut span{font-size:26px}


.tl{padding:34px 28px}
.qs,.mons{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:12px}
.q{text-align:center;font-weight:700;font-size:15px}
.q::after{content:"";display:block;height:3px;background:var(--grad);border-radius:3px;margin-top:8px}
.q3{grid-column:span 2}.q4{grid-column:span 3}
.mons{margin-top:16px}
.mh{background:var(--navy);color:#fff;text-align:center;font-weight:700;padding:10px;border-radius:10px;font-size:15px}
.wks{display:grid;grid-template-columns:repeat(4,1fr);gap:5px;margin-top:8px}
.wk{text-align:center}
.cell{background:#E9EEF3;border-radius:7px;padding:7px 0;font-size:12px;color:var(--muted);direction:ltr}
.cell.on{background:var(--tif);color:var(--navy);font-weight:700}
.chip{margin-top:8px;border:1.5px solid var(--tif);background:#E8F6F7;border-radius:999px;font-size:11.5px;font-weight:700;padding:4px 2px;white-space:nowrap}


.proc{padding:18px}
.pd{position:relative;container-type:inline-size;aspect-ratio:1200/600}
.pd svg{position:absolute;inset:0;width:100%;height:100%}
.bx{position:absolute;display:grid;place-items:center;text-align:center;background:#fff;border:1.5px solid var(--navy);border-radius:6px;font-size:1.05cqw;font-weight:600;line-height:1.35;padding:0 .6cqw}
.role{position:absolute;text-align:center;font-size:.9cqw;color:var(--muted);white-space:nowrap;transform:translateX(50%)}
.tm{position:absolute;font-size:.9cqw;color:var(--navy);white-space:nowrap;transform:translateX(50%);border-bottom:1px dotted var(--muted)}
.dl{position:absolute;font-size:.95cqw;color:var(--ink);text-align:center;white-space:nowrap}
.dtx{position:absolute;display:grid;place-items:center;text-align:center;font-size:1.05cqw;font-weight:700;line-height:1.3;transform:translate(50%,-50%)}


.drop{border:1.5px dashed #B9C3D1;border-radius:12px;padding:22px;text-align:center;color:var(--muted);background:rgba(255,255,255,.7)}
.drop textarea{width:100%;min-height:90px;margin-top:12px;border:1px solid var(--line);border-radius:8px;padding:10px;font:inherit;direction:rtl}
.gal{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:14px}
.ph{aspect-ratio:3/4;border-radius:10px;border:1px solid var(--line);background:#fff;display:grid;place-items:center;overflow:hidden;cursor:pointer;position:relative}
.ph img{width:100%;height:100%;object-fit:cover}
.ph .cap{position:absolute;bottom:0;inset-inline:0;background:rgba(21,36,70,.85);color:#fff;font-size:12px;padding:6px}
.ph .empty{color:#9AA3AF;font-size:13px}
.lb{position:fixed;inset:0;background:rgba(10,18,36,.86);z-index:9;display:none;place-items:center}
.lb.on{display:grid}
.lb img{max-width:86vw;max-height:84vh;border-radius:8px;background:#fff}
.lb button{all:unset;cursor:pointer;position:absolute;color:#fff;font-size:30px;width:52px;height:52px;display:grid;place-items:center;border-radius:50%}
.lb button:hover{background:rgba(255,255,255,.12)}
.lb .x{top:20px;left:20px}.lb .pv{right:20px}.lb .nx{left:20px}
.back{margin-bottom:16px}



.vchart{padding:16px 18px}
.vchart h3{margin:0 0 4px;font-size:14px}
.vbars{display:flex;align-items:flex-end;gap:12px;height:190px;padding-top:22px}
.vb{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%}
.vb .v{font-weight:700;font-size:12px;margin-bottom:4px;font-variant-numeric:tabular-nums}
.vb .b{width:62%;max-width:46px;background:var(--navy);border-radius:4px 4px 0 0;height:0;transition:height .9s cubic-bezier(.2,.7,.2,1)}
.vb:hover .b{opacity:.85}
.vnames{display:flex;gap:12px;border-top:1px solid var(--line);margin-top:0}
.vnames span{flex:1;text-align:center;font-size:11px;color:var(--muted);line-height:1.3;padding-top:7px}
.p8grid{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-top:18px}

.cover{display:grid;grid-template-columns:1.1fr 1fr;align-items:center;gap:30px;min-height:560px;padding:40px 50px;position:relative}
.cover .org{position:absolute;top:26px;right:34px;font-size:13px;font-weight:700;line-height:1.3}
.cover .org small{display:block;font-weight:400;color:var(--muted);font-size:11px;direction:ltr;text-align:right}
.cover h1{font-size:40px;line-height:1.3;margin:0;font-weight:700;color:var(--navy);text-wrap:balance}
.cover .gl{height:4px;width:140px;background:var(--grad);border-radius:4px;margin-top:16px}
.cover .ft{position:absolute;bottom:24px;right:34px;font-size:12px;color:var(--muted)}
.tiles{display:grid;grid-template-columns:repeat(4,92px);grid-template-rows:repeat(3,92px);gap:12px;justify-content:center}
.tile{background:#fff;border:1px solid var(--line);border-radius:14px;display:grid;place-items:center;box-shadow:0 8px 20px rgba(21,36,70,.06);animation:float 6s ease-in-out infinite}
.tile svg{width:46px;height:46px;stroke:var(--navy);fill:none;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}
.tile:nth-child(2){animation-delay:-1.5s}.tile:nth-child(3){animation-delay:-3s}.tile:nth-child(4){animation-delay:-4.5s}.tile:nth-child(5){animation-delay:-2s}
@keyframes float{50%{transform:translateY(-5px)}}
.tiles2{display:flex;flex-direction:column;align-items:center;gap:12px}.tiles2>div{display:flex;gap:12px}.tiles2 .tile{width:96px;height:96px}

.agenda{display:grid;gap:16px;max-width:760px;margin:30px 0 0}
.ag{all:unset;cursor:pointer;display:flex;align-items:center;gap:22px;background:var(--navy);color:#fff;border-radius:16px;padding:16px;transition:transform .2s,box-shadow .2s}
.ag:hover{transform:translateX(-6px);box-shadow:0 10px 24px rgba(21,36,70,.18)}
.ag:focus-visible{outline:2px solid var(--tif);outline-offset:3px}
.ag b{width:72px;height:72px;border-radius:12px;background:var(--tif);color:var(--navy);display:grid;place-items:center;font-size:28px;font-weight:800;flex:none}
.ag span{font-size:20px;font-weight:600}
.ag i{margin-inline-start:auto;font-style:normal;color:var(--tif);font-size:20px;padding-inline-end:10px}

.pf{aspect-ratio:2.3/1;border-radius:12px;overflow:hidden;background:#E9EEF3;display:grid;place-items:center;position:relative;cursor:zoom-in;color:var(--muted);text-align:center;padding:20px}
.pf img{position:absolute;inset:0;width:100%;height:100%;object-fit:cover}
.lb.one .pv,.lb.one .nx{display:none}

.mnote{font-size:12px;color:var(--muted);margin:-10px 0 18px}
.mnote b{color:var(--red)}
.models{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:18px}
.mlab{text-align:center;font-weight:700;font-size:14px;margin-bottom:8px}
.mc{background:linear-gradient(165deg,#2F6B4E 0%,#1D4F5C 50%,#152446 100%);color:#fff;border-radius:22px;padding:22px 20px 20px;min-height:380px;display:flex;flex-direction:column;position:relative;transition:transform .25s,box-shadow .25s}
.mc:hover{transform:translateY(-4px);box-shadow:0 14px 30px rgba(21,36,70,.22)}
.mc .dot{width:12px;height:12px;border-radius:50%;position:absolute;top:18px;left:20px;box-shadow:0 0 0 3px rgba(255,255,255,.15)}
.mc h3{margin:26px 0 0;font-size:18px;font-weight:700}
.mc .ul{height:2px;width:100%;background:linear-gradient(90deg,transparent,rgba(255,255,255,.35) 60%,var(--tif));margin:8px 0 16px}
.mc p{margin:0;font-size:14px;line-height:1.9;font-weight:600}
.mc .bye{margin-top:30px}
.mc svg{margin-top:auto;align-self:center;width:44px;height:44px;stroke:#fff;fill:none;stroke-width:1.5;stroke-linecap:round;stroke-linejoin:round}
.mleg{display:flex;justify-content:space-between;flex-wrap:wrap;gap:14px;margin-top:20px;font-size:12px;color:var(--muted)}
.mleg div{display:flex;gap:18px;flex-wrap:wrap;align-items:center}
.mleg i{display:inline-block;width:11px;height:11px;border-radius:50%;margin-inline-end:6px;vertical-align:-1px}
.mleg svg{width:18px;height:18px;stroke:var(--navy);fill:none;stroke-width:1.6;vertical-align:-4px;margin-inline-end:6px;stroke-linecap:round;stroke-linejoin:round}
@media (max-width:1000px){.models,.p8grid,.cover{grid-template-columns:1fr}.tiles{grid-template-columns:repeat(4,64px);grid-template-rows:repeat(3,64px)}}

.cover .cdate{font-size:22px;color:var(--muted);margin-top:10px}
.nav li.gh{font-size:11px;font-weight:700;color:#2F8E97;padding:14px 10px 4px}
.nav li.gh:first-child{padding-top:0}
.dark{position:relative;min-height:600px;border-radius:14px;overflow:hidden;color:#fff;background:radial-gradient(ellipse at 30% 40%,#1F3A6B 0%,#14223F 55%,#0C1630 100%)}
.thanks h1{position:absolute;right:13%;top:50%;transform:translateY(-50%);font-size:64px;margin:0;padding-inline-end:22px;border-inline-end:4px solid var(--tif)}
.arc2{position:absolute;inset:0;width:100%;height:100%}
.draw{stroke-dasharray:1100;stroke-dashoffset:1100;animation:draw 2.2s .2s cubic-bezier(.3,.6,.2,1) forwards}
@keyframes draw{to{stroke-dashoffset:0}}
.tip{filter:drop-shadow(0 0 8px #fff)}
.mcover .dots{position:absolute;left:3%;top:8%;width:52%;height:84%}
.mcover .dots circle{fill:#7FD3DC;opacity:.75;animation:tw 4s ease-in-out infinite}
@keyframes tw{50%{opacity:.2}}
.mcover .org{position:absolute;top:30px;right:40px;font-weight:700;font-size:14px}
.mcover .org small{display:block;font-weight:400;font-size:11px;opacity:.75;direction:ltr;text-align:right}
.mcover .mt{position:absolute;right:40px;top:44%;max-width:50%}
.mcover h1{font-size:38px;line-height:1.35;margin:0}
.mcover .gl{height:3px;background:var(--grad);margin-top:16px;border-radius:3px}
.mcover .ft{position:absolute;bottom:26px;right:40px;font-size:13px;opacity:.85}
.lead{font-size:16px;line-height:2;margin:0 0 18px}
table.teal th{background:#2F8E97;border-color:#3FA1AA;font-size:15px}
table.teal td{font-size:13.5px;line-height:1.7;padding:12px}
.pill.amb{background:#F5ECC8;color:#7A6418}
td.t ol{margin:6px 0;padding-inline-start:18px}
.letter{padding:34px 48px;font-size:16px;line-height:2;max-width:1100px}
.letter p{margin:0 0 12px}.letter .ctr{text-align:center}
.letter ul,.letter ol{margin:0 0 12px;padding-inline-start:22px}
.pf.tall{aspect-ratio:16/8}
.gal.g4{grid-template-columns:repeat(4,minmax(0,1fr))}
.gal.g1{grid-template-columns:minmax(0,360px)}
@media (max-width:1000px){.thanks h1{font-size:44px}.mcover .mt{max-width:80%}.gal.g4{grid-template-columns:repeat(2,1fr)}}


body::before{content:"";position:fixed;top:0;inset-inline:0;height:3px;background:var(--grad);z-index:5}
.panel h2{position:relative}
.panel h2::after{content:"";position:absolute;inset-inline:0;bottom:0;height:3px;background:var(--grad)}
.tw::before{content:"";display:block;height:3px;background:var(--grad);position:sticky;right:0}
.card.chart,.card.vchart,.card.big35,.card.letter,.card.tl,.card.proc,.card.cover{position:relative;overflow:hidden}
.card.chart::before,.card.vchart::before,.card.big35::before,.card.letter::before,.card.tl::before,.card.proc::before{content:"";position:absolute;top:0;inset-inline:0;height:3px;background:var(--grad)}
.cover{grid-template-columns:1fr!important}
.cover::after{content:"";position:absolute;bottom:0;inset-inline:0;height:4px;background:var(--grad)}
.cover h1{font-size:44px}
.cover .gl{width:260px}
.cover .csub{font-size:20px;font-weight:600;color:var(--navy);margin-top:12px}
.cover .cdate{font-size:16px;margin-top:6px}
.chip{border:0!important;background:none!important;padding:2px 0!important}
.frame{padding:14px;text-align:center}
.pic{display:block;max-width:100%;height:auto;margin:0 auto;border-radius:8px;cursor:zoom-in}
.frame .pic{max-height:76vh;width:auto}
.gal{align-items:start}
.gal .ph{aspect-ratio:auto;display:block;padding:8px;cursor:default}
.gal .pic{width:100%}
.dash2{padding:22px 26px;display:grid;grid-template-columns:1fr 1fr;gap:0 34px;position:relative;overflow:hidden}
.dash2::before{content:"";position:absolute;top:0;inset-inline:0;height:3px;background:var(--grad)}
.ds{padding:18px 0;border-top:1px solid var(--line)}
.ds.full{grid-column:1/-1}
.ds:first-child{border-top:0;padding-top:4px}
.dlab span{display:inline-block;background:#E6EEF8;color:#1F5F99;font-size:13px;font-weight:600;border-radius:999px;padding:4px 14px;margin-bottom:14px}
.dts{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.dt{border-radius:14px;padding:18px 10px;text-align:center}
.dt b{display:block;font-size:40px;line-height:1.1;font-variant-numeric:tabular-nums}
.dt span{display:block;margin-top:6px;font-size:14px}
.dt.t1{background:#E8F0FA;color:#1F4E8C}.dt.t2{background:#E3F4F3;color:#1F8A84}.dt.t3{background:#FBE6E6;color:#B23A3A}
.go{cursor:pointer;transition:transform .2s,box-shadow .2s}.go:hover{transform:translateY(-2px);box-shadow:0 8px 18px rgba(21,36,70,.1)}
.pg h3{margin:18px 0 8px;font-size:17px}
.pl{display:flex;justify-content:space-between;font-size:14px;color:var(--muted)}.pl b{color:var(--ink)}
.pbar,.sbar{height:12px;border-radius:999px;background:#E3E8EF;overflow:hidden;display:flex;margin-top:8px}
.pbar i{display:block;background:var(--grad);border-radius:999px;transform-origin:right;animation:grow 1s .2s cubic-bezier(.2,.7,.2,1) both}
@keyframes grow{from{transform:scaleX(0)}}
.pn{font-size:13px;color:var(--muted);margin:8px 0 0}
.res{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.res b{font-size:42px;line-height:1.1;display:block;font-variant-numeric:tabular-nums}
.res h4{margin:4px 0 2px;font-size:16px}.res p{margin:0;font-size:13px;color:var(--muted)}
.sbar{direction:rtl;height:14px;margin-top:16px;gap:2px}
.sbar i{display:block;height:100%;transform-origin:right;animation:grow 1s .2s cubic-bezier(.2,.7,.2,1) both}
.sbar .sg{background:#89A563}.sbar .sr{background:#C0392B}
.dbs{display:grid;grid-template-columns:1fr 1fr;gap:10px}.dbs.c3{grid-template-columns:repeat(3,1fr)}
.db{background:var(--soft);border-radius:12px;padding:14px 16px}
.db b{display:block;font-size:30px;line-height:1.1;font-variant-numeric:tabular-nums}
.db.r b{color:var(--red)}
.db span{display:block;margin-top:8px;font-size:13px;color:var(--muted)}
.dn{margin:0;padding-inline-start:20px;font-size:14px;line-height:1.9}
.dn2{display:grid;grid-template-columns:1fr 1fr;gap:18px;font-size:14px;line-height:1.9}
.dn2 h4{margin:0 0 4px;font-size:15px}.dn2 p{margin:0 0 4px}
@media (max-width:1000px){.dash2,.dn2,.res{grid-template-columns:1fr}.ds.full{grid-column:auto}.dt b{font-size:30px}}
.present-btn{margin-top:14px;justify-content:center;width:100%;box-sizing:border-box}
body.present .app{grid-template-columns:1fr}
body.present .nav{display:none}
body.present main{padding:28px 48px 70px;zoom:1.18}
body.present .slide{max-width:1500px}
body.present .pager{opacity:.35;transition:opacity .2s}body.present .pager:hover{opacity:1}

@media (max-width:1000px){
  body{overflow:auto}
  .app{grid-template-columns:1fr;height:auto}
  .nav{position:sticky;top:0;z-index:3;padding:10px}
  .nav ol{flex-direction:row;overflow-x:auto}
  .nav button{white-space:nowrap}
  .nav .brand small,.nav .gl,.nav .foot{display:none}
  main{padding:20px 16px 80px;overflow:visible}
  .dash,.foot2,.ports{grid-template-columns:1fr}
  .status{grid-template-columns:repeat(4,1fr)}
  .prow,.rowshead{grid-template-columns:140px 1fr 60px 44px}
  .gal{grid-template-columns:repeat(2,1fr)}
}
</style>
</head>
<body>
<div class="lights"><i></i><i></i><i></i></div>
<div class="app">
<nav class="nav" aria-label="الشرائح">
  <div class="brand">عرض تحليل السموم لعام 2026<small>إدارة أداء رأس المال البشري وضمان الجودة</small></div>
  <div class="gl"></div>
  <ol id="menu"></ol>
  <button class="btn present-btn" id="presentBtn">وضع العرض</button>
  
</nav>
<main id="main">
<section class="slide" data-part="1" id="cover1" data-title="عرض تحليل السموم لعام 2026">
  <div class="card cover">
    <div class="org">هيئة الزكاة والضريبة والجمارك<small>Zakat, Tax and Customs Authority</small></div>
    <div><h1>عرض تحليل السموم لعام 2026</h1><div class="csub">إدارة أداء رأس المال البشري وضمان الجودة</div><div class="cdate">2026-12-01</div><div class="gl"></div></div>
    <div class="ft">وكالة رأس المال البشري | إدارة خدمات الموظفين</div>
  </div>
</section>

<section class="slide" data-part="1" id="topics" data-title="مهام الاجتماع السابق">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>مهام الاجتماع السابق</h1><div class="gl"></div></div></div>
  <div class="status" id="status"></div>
  <div class="tw"><table>
    <thead><tr><th style="width:32%">المهام</th><th>تاريخ التوجيه</th><th>الحالة</th><th>تاريخ الإقفال</th><th>المسؤول</th><th style="width:34%">التحديث</th></tr></thead>
    <tbody>
      <tr><td class="t">مراجعة شريحة العرض الأولى وتنظيم تسلسل محتواها بما يضمن الوضوح</td><td class="nowrap">17/11/2026</td><td><span class="pill">مكتمل</span></td><td class="nowrap">12/11/2026</td><td>أمل السويلم</td><td class="t">تم التحديث.</td></tr>
      <tr><td class="t">دراسة مقترح إجراء فحص شامل للموظفين الإداريين من يرد بحقهم شكاوى مع القانونية</td><td class="nowrap">17/11/2026</td><td><span class="pill">مكتمل</span></td><td class="nowrap">12/11/2026</td><td>محمد الثمالي</td><td class="t">أفادوا بأن سريان سياسة فحص السموم على العاملين في المنافذ بمختلف مسمياتهم الوظيفية، ولم يشمل نطاقها العاملين لدى الهيئة خارج المنافذ.</td></tr>
    </tbody></table></div>
</section>

<section class="slide" data-part="1" id="dash_random" data-title="لوحة البيانات: الفحص العشوائي">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>فحص السموم العشوائي 2026</h1><div class="sub">لوحة البيانات الخاصة بالتقارير (الأسبوعية/الشهرية) للإدارة العامة لخدمات رأس المال البشري · تقرير الأداء حتى 01 ديسمبر 2026</div><div class="gl"></div></div></div>
  <div class="card dash2">
    <div class="ds full"><div class="dlab"><span>01 – الملخص التنفيذي</span></div><div class="dts"><div class="dt t1"><b data-count="784">784</b><span>تم التحليل</span></div><div class="dt t2"><b>101%</b><span>نسبة الإنجاز</span></div><div class="dt t3 go" data-go="random"><b data-count="9">9</b><span>حالات إيجابية</span></div></div><div class="pg"><h3>مؤشرات تنفيذ الفحص</h3><div class="pl"><span>المستهدف (10%): <b>777</b></span><span>المحقق: <b>784</b></span></div>
<div class="pbar"><i style="width:100%"></i></div><p class="pn"><span class="g">تجاوز المستهدف بـ 7 فحوصات</span> &nbsp;·&nbsp; انتظار النتيجة: 0 &nbsp;·&nbsp; المتبقي: 0</p></div></div>
    <div class="ds "><div class="dlab"><span>02 – نتائج الفحص</span></div><div class="res"><div><b class="g" data-count="775">775</b><h4>نتائج سلبية</h4><p>98.9% من إجمالي الفحوصات</p></div>
<div><b class="r" data-count="9">9</b><h4>نتائج إيجابية</h4><p>1.1% من إجمالي الفحوصات</p></div></div>
<div class="sbar"><i class="sg" style="width:98.9%"></i><i class="sr" style="width:1.1%"></i></div></div>
    <div class="ds "><div class="dlab"><span>03 – متابعة تطبيق الجزاءات للحالات الإيجابية للمرة الأولى</span></div><div class="dbs"><div class="db r go" data-go="random"><b data-count="9">9</b><span>عدد الحالات الإيجابية</span></div><div class="db "><b data-count="8">8</b><span>الإنذار – علاقات الموظفين</span></div><div class="db "><b data-count="6">6</b><span>النقل – شركاء الأعمال</span></div><div class="db  go" data-go="noncompliance"><b data-count="11">11</b><span>عدم الامتثال</span></div></div></div>
    <div class="ds full"><div class="dlab"><span>04 – ملاحظات فريق المتابعة</span></div><ul class="dn"><li>تم إجراء تحليل موظف لأجل استكمال إجراءات التسكين.</li><li>تم إحالة عدد (9) عينات إيجابية لإدارة علاقات الموظفين والتحقيقات وإدارة شركاء الأعمال لاتخاذ الإجراءات اللازمة، وتم إصدار الإنذارات والنقل، ماعدا عدد (3) موظفين لم يتم نقلهم حتى الآن.</li><li>تم فحص 97 موظفاً من متدربي أمين، وجميع نتائجهم (سلبية).</li></ul></div>
  </div>
  <div class="foot2">
    <div class="note"><span class="r" style="font-weight:700">ملاحظة: </span>تم إجراء التحليل وتحديد نطاق الاستهداف وفق منهجية محكمة استناداً إلى معطيات والتي تمثلت في نسبة الحضور والانصراف (الغيابات) بالإضافة إلى الجزاءات المسجلة.</div>
    <div class="note"><b class="h" style="color:#1F5F99">اتفاقية مستوى الخدمة لاستلام النتيجة</b><span class="g" style="font-weight:700">السلبي</span> 5 أيام عمل &nbsp;·&nbsp; <span class="r" style="font-weight:700">الإيجابي</span> 10 أيام عمل</div>
  </div>
</section>
<section class="slide" data-part="1" id="random" data-title="الإيجابي من الفحص العشوائي">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>الحالات الإيجابية من الفحص العشوائي</h1><div class="gl"></div></div></div>
  <div class="tools"><input class="search" placeholder="ابحث بالرقم الوظيفي" data-for="tRandom"><span class="count" id="cRandom"></span></div>
  <div class="tw"><table id="tRandom"><thead><tr><th>الرقم الوظيفي</th><th>تاريخ النتيجة</th><th>إرسال النتيجة لإدارة التحقيقات</th><th>المدة بين النتيجة والإرسال لإدارة التحقيقات</th><th>تاريخ الإنذار</th><th>المدة بين إرسال النتيجة والإنذار</th><th>تاريخ النقل</th><th>المدة بين الإنذار والنقل</th><th>المادة</th><th>الفحص الثاني العشوائي</th><th>تاريخ المستهدف</th></tr></thead><tbody></tbody></table></div>
</section>
<section class="slide" data-part="1" id="referral" data-title="التحويل للصحة الافتراضي">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>سلسلة إجراء تحويل الموظفين الإيجابيين للصحة الافتراضي وغير الممتثلين</h1><div class="gl"></div></div>
    <!--OPT:contacts--><button class="btn" data-go="contacts">محاضر اتصال</button><!--/OPT:contacts--></div>
  <div class="tools"><input class="search" placeholder="ابحث بالرقم الوظيفي أو الجمرك" data-for="tRef"><span class="count" id="cRef"></span></div>
  <div class="tw"><table id="tRef"><thead><tr><th>الرقم الوظيفي</th><th>الجمرك</th><th>تاريخ إرسال الإقرار والتعهد للتوقيع</th><th>تاريخ الرد من الموظف بالتوقيع</th><th>تاريخ التحويل لمستشفى الصحة الافتراضي</th><th>تقارير الربع سنوية من مستشفى الصحة الافتراضي</th><th style="width:32%">ملاحظات</th></tr></thead><tbody></tbody></table></div>
</section>
<section class="slide" data-part="1" id="noncompliance" data-title="غير الممتثلين">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>تقرير الموظفين غير الممتثلين لإجراء فحص السموم</h1><div class="gl"></div></div></div>
  <div class="tools"><input class="search" placeholder="ابحث بالرقم الوظيفي أو الجمرك" data-for="tNon"><span class="count" id="cNon"></span></div>
  <div class="tw"><table id="tNon"><thead>
    <tr><th colspan="2" style="background:transparent;border:0"></th><th colspan="4" class="grp g1">المرة الأولى</th><th colspan="4" class="grp g2">المرة الثانية</th></tr>
    <tr><th>الرقم الوظيفي</th><th>الجمرك</th><th>تاريخ إرسال الاستدعاء للمرة (1)</th><th>تاريخ الإرسال لإدارة علاقات الموظفين والتحقيقات المرة (1)</th><th>تاريخ الإنذار المرة (1)</th><th>ملاحظات</th><th>تاريخ إرسال الاستدعاء للمرة (2)</th><th>تاريخ الإرسال لإدارة علاقات الموظفين والتحقيقات المرة (2)</th><th>تاريخ الإنذار المرة (2)</th><th>ملاحظات</th></tr>
  </thead><tbody></tbody></table></div>
</section>
<section class="slide" data-part="1" id="dash_prev" data-title="لوحة البيانات: المرحلة السابقة">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>الإيجابي من المرحلة السابقة 2026</h1><div class="sub">لوحة البيانات الخاصة بالتقارير (الأسبوعية/الشهرية) للإدارة العامة لخدمات رأس المال البشري · تقرير الأداء حتى 01 ديسمبر 2026</div><div class="gl"></div></div></div>
  <div class="card dash2">
    <div class="ds full"><div class="dlab"><span>01 – الملخص التنفيذي</span></div><div class="dts"><div class="dt t1"><b data-count="58">58</b><span>إجمالي الحالات الإيجابية السابقة</span></div><div class="dt t2"><b>57%</b><span>نسبة الإنجاز</span></div><div class="dt t3 go" data-go="previous"><b data-count="5">5</b><span>حالات إيجابية</span></div></div><div class="pg"><h3>مؤشرات تنفيذ الفحص</h3><div class="pl"><span>إجمالي الحالات: <b>58</b></span><span>تم التحليل: <b>33</b></span></div>
<div class="pbar"><i style="width:57%"></i></div><p class="pn">المتبقي: 22 &nbsp;·&nbsp; غياب: 1 &nbsp;·&nbsp; تم الفصل: 1 &nbsp;·&nbsp; تقاعد: 1 &nbsp;·&nbsp; انتظار النتيجة: 0 &nbsp;·&nbsp; عدم الامتثال: 0</p></div></div>
    <div class="ds "><div class="dlab"><span>02 – نتائج الفحص</span></div><div class="res"><div><b class="g" data-count="28">28</b><h4>نتائج سلبية</h4><p>84.8% من إجمالي الفحوصات</p></div>
<div><b class="r" data-count="5">5</b><h4>نتائج إيجابية</h4><p>15.2% من إجمالي الفحوصات</p></div></div>
<div class="sbar"><i class="sg" style="width:84.8%"></i><i class="sr" style="width:15.2%"></i></div></div>
    <div class="ds "><div class="dlab"><span>03 – متابعة تطبيق الجزاءات للحالات الإيجابية</span></div><div class="dbs c3"><div class="db r go" data-go="previous"><b data-count="5">5</b><span>عدد الحالات الإيجابية</span></div><div class="db "><b data-count="0">0</b><span>فسخ العقد</span></div><div class="db "><b data-count="0">0</b><span>تحت الإجراء</span></div></div></div>
    <div class="ds full"><div class="dlab"><span>04 – ملاحظات فريق المتابعة</span></div><div class="dn2"><div><h4>تفاصيل الحالات تحت الإجراء (0)</h4><p>تم إحالة عدد (4) إيجابيين، وحسب التوجيه بأن تعامل العينة الإيجابية الثانية بعد العينة السلبية كعينة إيجابية أولى وإحالتها للعلاج، وجميعهم بعد عينة سلبية، ويوجد موظف واحد الرقم الوظيفي (100581) موظف خدمة مدنية وكانت نتيجته للمرة الثالثة على التوالي.</p></div>
<div><h4>تفاصيل الحالات المتبقية</h4><p>يوجد موظف تم فصله بسبب تجاوز رصيد الإجازات المرضية.</p><p>يوجد موظف تم تقاعده وفقاً لطلبه.</p><p>يوجد موظف لديه غيابات بشكل مستمر رقمه الوظيفي (75967).</p></div></div></div>
  </div>
  <div class="foot2">
    <div class="note"><span class="r" style="font-weight:700">ملاحظة: </span>تم إجراء التحليل وتحديد نطاق الاستهداف وفق منهجية محكمة استناداً إلى معطيات والتي تمثلت في نسبة الحضور والانصراف (الغيابات) بالإضافة إلى الجزاءات المسجلة.</div>
    <div class="note"><b class="h" style="color:#1F5F99">اتفاقية مستوى الخدمة لاستلام النتيجة</b><span class="g" style="font-weight:700">السلبي</span> 5 أيام عمل &nbsp;·&nbsp; <span class="r" style="font-weight:700">الإيجابي</span> 10 أيام عمل</div>
  </div>
</section>
<section class="slide" data-part="1" id="previous" data-title="الإيجابي من الحالات السابقة">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>الحالات الإيجابية للحالات السابقة <span class="r">(المرة الثالثة)</span></h1><div class="gl"></div></div></div>
  <div class="tw"><table><thead><tr><th>الرقم الوظيفي</th><th>تاريخ النتيجة</th><th>إرسال النتيجة لإدارة التحقيقات</th><th>المدة بين النتيجة والإرسال لإدارة التحقيقات</th><th>تاريخ الإنذار</th><th>المدة بين الإرسال والإنذار</th><th>تاريخ النقل</th><th>المدة بين الإنذار والنقل</th><th>الفحص الثاني العشوائي</th><th>النتيجة</th><th>المادة</th><th>الفحص الثالث العشوائي</th><th>النتيجة</th><th>المادة</th><th>تاريخ الفصل</th></tr></thead>
  <tbody><tr><td class="id">100581</td><td class="nowrap">19-Jun-23</td><td class="nowrap">20-Jun-23</td><td class="r">يوم</td><td class="nowrap">28-Jul-24</td><td class="r nowrap">390 يوم<div class="m" style="font-size:11px;margin-top:4px">↓ اعتماد إجراء التعامل مع الحالات الإيجابية</div></td><td class="nowrap">19-Nov-23</td><td class="r" dir="ltr">-210</td><td class="nowrap">28-Apr-25</td><td class="r">إيجابي</td><td class="r">امفيتامين</td><td class="nowrap">14-Sep-26</td><td class="r">إيجابي</td><td class="r">امفيتامين</td><td class="r">لم يتم</td></tr></tbody></table></div>

  <div class="head" style="margin-top:34px"><div><h1 style="font-size:20px">الحالات الإيجابية للحالات السابقة <span class="r">(المرة الثانية)</span></h1><div class="sub">حسب التوجيه تعامل العينة كعينة مرة أولى وفقاً للرأي القانوني.</div><div class="gl"></div></div></div>
  <div class="tw"><table id="tSecond"><thead><tr><th>الرقم الوظيفي</th><th>تاريخ النتيجة</th><th>إرسال النتيجة لإدارة التحقيقات</th><th>المدة بين النتيجة والإرسال لإدارة التحقيقات</th><th>تاريخ الإنذار</th><th>المدة بين إرسال النتيجة والإنذار</th><th>تاريخ النقل</th><th>المدة بين الإنذار والنقل</th><th>المادة</th><th>تاريخ المستهدف</th></tr></thead><tbody></tbody></table></div>
</section>











<section class="slide" data-part="1" id="ports" data-title="المستهدفون حسب المنفذ">
  <div class="head"><div><div class="date">01 ديسمبر 26</div><h1>نسبة الموظفين الذين عليهم ملاحظات (جزاءات وغيابات) لاستهدافهم ومواقع الزيارات والكشف عن المواد السامة والمؤثرات العقلية 2026م</h1><div class="gl"></div></div></div>
  <div class="ports">
    <div class="card chart">
      <div class="top"><h3>عدد الموظفين المستهدفين وعدد العينات ونسبة المستهدفين لكل منفذ</h3>
        <div class="seg" role="group" aria-label="الترتيب"><button id="sPct" aria-pressed="true">حسب النسبة</button><button id="sOrig" aria-pressed="false">الترتيب الأصلي</button></div></div>
      <div class="legend" style="margin-bottom:10px"><span><i style="background:var(--navy)"></i>عدد الموظفين المستهدفين</span><span><i style="background:#CFEBEE"></i>عدد العينات</span></div>
      <div class="rowshead"><span>المنفذ</span><span></span><span style="text-align:left">المستهدفون / العينات</span><span style="text-align:left">النسبة</span></div>
      <div class="rows" id="prows"></div>
    </div>
    <div class="side">
      <div class="card big35"><div style="font-weight:700;font-size:14px">نسبة الموظفين الذين عليهم ملاحظات من العدد الإجمالي</div>
        <div class="donut" data-pct="35"><svg viewBox="0 0 100 100"><circle cx="50" cy="50" r="42" stroke="#E3E8EF"/><circle class="arc" cx="50" cy="50" r="42" style="stroke:var(--navy)"/></svg><span>35%</span></div>
        <div class="legend" style="justify-content:center"><span><i style="background:var(--navy)"></i>نسبة الموظفين 35%</span><span><i style="background:#E3E8EF"></i>نسبة إجمالي التحليل 65%</span></div>
        <div class="m" style="font-size:12px;margin-top:10px">270 موظفاً مستهدفاً من 764 عينة</div></div>
      <!--OPT:employees--><button class="btn" data-go="employees" style="justify-content:center">قائمة الموظفين</button><!--/OPT:employees-->
      <!--OPT:notes--><button class="link" data-go="deptnotes" style="align-self:center">اقرأ ملاحظات إدارة أداء وكالة رأس المال البشري وضمان الجودة</button><!--/OPT:notes-->
    </div>
  </div>
</section>

<section class="slide" data-part="1" id="thanks1" data-title="شكراً">
  <div class="dark thanks"><svg class="arc2" viewBox="0 0 900 460" preserveAspectRatio="none" aria-hidden="true"><defs><linearGradient id="tgthanks1" x1="0" x2="1"><stop offset="0" stop-color="#FFFFFF"/><stop offset=".45" stop-color="#4BB8C4"/><stop offset="1" stop-color="#89A563" stop-opacity=".2"/></linearGradient></defs>
  <path class="draw" d="M70 70 C 210 300, 470 400, 880 380" stroke="url(#tgthanks1)" stroke-width="3" fill="none"/><circle class="tip" cx="70" cy="70" r="7" fill="#fff"/></svg>
  <h1>شكراً</h1></div>
</section>

<section class="slide" data-part="1" id="process" data-title="إجراء التعامل مع الحالات الإيجابية">
  <div class="head"><div><div class="date">6 سبتمبر 2026</div><h1>إجراء التعامل مع الحالات الإيجابية (مستشفى الصحة الافتراضي)</h1><div class="gl"></div></div></div>
  <div class="card proc"><div class="pd" id="pd"></div></div>
</section>

<!--OPT:poster--><section class="slide" data-part="1" id="poster" data-title="نشرة شاشات التوقف">
  <button class="btn ghost back" data-go="agenda">→ العودة للأجندة</button>
  <div class="head"><div><div class="date">6 سبتمبر 2026</div><h1>تصميم نشرة توعوية على شاشات التوقف</h1><div class="gl"></div></div></div>
  <div class="card frame">{{POSTER}}</div>
</section><!--/OPT:poster-->

<section class="slide" data-part="2" id="campaign" data-title="مبادرة الحملات التوعوية">
  <div class="card cover">
    <div class="org">هيئة الزكاة والضريبة والجمارك<small>Zakat, Tax and Customs Authority</small></div>
    <div><h1>مبادرة الحملات التوعوية لمخاطر المخدرات والمؤثرات العقلية</h1><div class="gl"></div></div>
    <div class="ft">وكالة رأس المال البشري | إدارة خدمات الموظفين</div>
  </div>
</section>

<section class="slide" data-part="2" id="agenda" data-title="أجندة">
  <div class="head"><div><h1>أجندة</h1><div class="gl"></div></div></div>
  <div class="agenda">
    <button class="ag" data-go="poster"><b>01</b><span>تفاصيل الحملة التوعوية</span><i>←</i></button>
    <button class="ag" data-go="emails"><b>02</b><span>نماذج الحملات التوعوية</span><i>←</i></button>
    <button class="ag" data-go="timeline"><b>03</b><span>الخط الزمني لإقامة الحملات التوعوية</span><i>←</i></button>
  </div>
</section>

<section class="slide" data-part="2" id="emails" data-title="نماذج البريد الإلكتروني">
  <div class="head"><div><h1>نماذج رسائل البريد الإلكتروني للحملة التوعوية</h1><div class="gl"></div></div></div>
  <div class="mnote"><b>ملاحظة:</b> سيتم القيام بالمرحلة الثانية من الحملة في مطلع العام القادم بعد معرفة نجاح الحملة هذا العام.</div><div class="models"><div><div class="mlab">النموذج (1)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>المخدرات تشتت الأذهان وتهدم الأوطان</p><p class="bye">نتمنى لكم الصحة والسلامة.</p><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg></div></div><div><div class="mlab">النموذج (2)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>الوعي والمعرفة بآفة المخدرات تحميك من الضياع</p><p class="bye">نتمنى لكم دوام الصحة.</p><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg></div></div><div><div class="mlab">النموذج (3)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>المخدرات سلاح بيد أعدائك</p><p class="bye">نتمنى لكم الصحة والسلامة.</p><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg></div></div><div><div class="mlab">النموذج (4)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>الوقاية من المخدرات مسؤولية فردية، فلا تجعل الفضول يقودك إلى ما يهدد حياتك.</p><p class="bye">نتمنى لكم دوام الصحة.</p><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg></div></div></div><div class="mleg"><div><span><i style="background:#F2D43D"></i>صياغة فريق الخدمات</span><span><i style="background:#A9CB8A"></i>صياغة فريق تجربة الموظف</span></div><div><span><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg>النشر عبر البريد الإلكتروني</span><span><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg>النشر عبر الشاشات الطولية</span></div></div>
</section>

<section class="slide" data-part="2" id="screens" data-title="نماذج الشاشات الطولية">
  <div class="head"><div><h1>نماذج رسائل الشاشات الطولية للحملة التوعوية</h1><div class="gl"></div></div></div>
  <div class="mnote"><b>ملاحظة:</b> سيتم القيام بالمرحلة الثانية من الحملة في مطلع العام القادم بعد معرفة نجاح الحملة هذا العام.</div><div class="models"><div><div class="mlab">النموذج (5)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>سلامتك تبدأ بقرارك<br>المخدرات تهدد صحتك ومستقبلك الوظيفي.</p><p class="bye">نتمنى لكم الصحة والسلامة.</p><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg></div></div><div><div class="mlab">النموذج (6)</div><div class="mc"><span class="dot" style="background:#A9CB8A"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>سلامتك تبدأ بوعيك!<br>المخدرات تهدد الصحة والمستقبل الشخصي والمهني.</p><p class="bye">نتمنى لكم الصحة السلامة.</p><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg></div></div><div><div class="mlab">النموذج (7)</div><div class="mc"><span class="dot" style="background:#F2D43D"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>بعدك عن التعاطي يحميك من المشاكل المرتبطة به.</p><p class="bye">نتمنى لكم الصحة والسلامة.</p><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg></div></div><div><div class="mlab">النموذج (8)</div><div class="mc"><span class="dot" style="background:#A9CB8A"></span><h3>لأنكم أثمن ما نملك</h3><div class="ul"></div><p>المخدرات بداية الطريق المجهول!<br>لذا وعيك هو خط دفاعك الأول...</p><p class="bye">نتمنى لكم الصحة والسلامة.</p><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg></div></div></div><div class="mleg"><div><span><i style="background:#F2D43D"></i>صياغة فريق الخدمات</span><span><i style="background:#A9CB8A"></i>صياغة فريق تجربة الموظف</span></div><div><span><svg viewBox="0 0 48 48"><rect x="6" y="14" width="36" height="26" rx="2"/><path d="M6 16l18 13 18-13"/><circle cx="24" cy="12" r="5"/><path d="M26 12a2 2 0 1 1-2-2v3a1.5 1.5 0 0 0 3 0v-1a5 5 0 1 0-2 4"/></svg>النشر عبر البريد الإلكتروني</span><span><svg viewBox="0 0 48 48"><path d="M10 8h28M12 8v24h24V8M24 4v4M24 32v6M24 38l-8 8M24 38l8 8M24 38v8"/></svg>النشر عبر الشاشات الطولية</span></div></div>
</section>

<section class="slide" data-part="2" id="timeline" data-title="الخط الزمني للحملات">
  <div class="head"><div><h1>الخط الزمني لإقامة الحملات التوعوية</h1><div class="sub">مستهدف إقامة الحملات التوعوية في الأسبوع الأول من كل شهر</div><div class="gl"></div></div></div>
  <div class="card tl">
    <div class="qs"><div class="q q3">الربع الثالث</div><div class="q q4">الربع الرابع</div></div>
    <div class="mons" id="mons"></div>
    <div class="legend" style="margin-top:26px"><span><i style="background:var(--tif)"></i>أسبوع إقامة الحملة</span></div>
  </div>
</section>

<section class="slide" data-part="2" id="service" data-title="مستوى الخدمة">
  <div class="head"><div><h1>مستوى الخدمة</h1><div class="gl"></div></div></div>
  <div class="tw"><table><thead><tr><th style="width:36%">العملية</th><th>مستوى الخدمة</th><th>المسؤول</th><th style="width:32%">ملاحظات</th></tr></thead><tbody>
    <tr><td class="t">إشعار الموظف بتعبئة نماذج الإقرار (الهيئة والصحة) وحفظ نسخه بملفه بعد صدور الإنذار</td><td>1 أيام عمل</td><td>فريق السموم</td><td class="t" rowspan="2">تم تحويل عدد (2) موظف بعد موافقتهما على العلاج والمتابعة من قبل مستشفى الصحة الافتراضي، وأخذ موعد محدد لهما 29/6</td></tr>
    <tr><td class="t">مشاركة مستشفى الصحة الافتراضي الإقرار بعد توقيعه من الموظف بالموافقة</td><td>2 أيام عمل</td><td>فريق السموم</td></tr>
    <tr><td class="t">إعداد تقرير ربع سنوي لمتابعة التزام الحالات بالمواعيد والحضور مع مستشفى صحة الافتراضي</td><td>3 أيام عمل بعد تسليم التقرير</td><td>مستشفى الصحة الافتراضي</td><td class="t">تم إشعارنا هاتفياً وسيتم رفع التقارير بشكل ربع سنوي</td></tr>
  </tbody></table></div>
  <p style="margin:12px 0 0;direction:ltr;text-align:right"><a class="link" href="https://www.gosi.gov.sa/GOSIOnline/Forms" target="_blank" rel="noopener">https://www.gosi.gov.sa/GOSIOnline/Forms</a></p>
  <div class="head" style="margin-top:30px"><div><h1 style="font-size:20px">سلسلة إجراء تحويل الموظفين الإيجابيين للصحة الافتراضي وغير الممتثلين</h1><div class="gl"></div></div></div>
  <div class="tw"><table><thead><tr><th>الرقم الوظيفي</th><th>تاريخ إرسال الإقرار للتوقيع</th><th>تاريخ الرد من الموظف بالتوقيع</th><th>تاريخ التحويل لمستشفى الصحة الافتراضي</th><th>تاريخ الإرسال إلى إدارة علاقات الموظفين والتحقيقات (غير ممتثلين)</th><th>تاريخ الإنذار</th><th>تقارير الربع سنوية من مستشفى الصحة الافتراضي</th><th style="width:26%">ملاحظات</th></tr></thead><tbody>
    <tr><td class="id">74783</td><td class="nowrap">3-May-26</td><td class="nowrap">4-May-26</td><td class="nowrap">5-May-26</td><td class="m">—</td><td class="m">—</td><td></td><td class="t">تم أخذ موعد في 07/07/2026</td></tr>
    <tr><td class="id">76569</td><td class="nowrap">3-May-26</td><td class="nowrap">10-May-26</td><td class="nowrap">10-May-26</td><td class="m">—</td><td class="m">—</td><td></td><td class="t">تم أخذ موعد 24/08/2026</td></tr>
    <tr><td class="id">74856</td><td class="nowrap">3-May-26</td><td class="m">لم يرد</td><td class="m">—</td><td class="nowrap">5-May-26</td><td>انتظار</td><td></td><td class="t">تم الاتصال به وأفاد بأنه لا يحتاج للعلاج وتم إرساله إلى إدارة علاقات الموظفين والتحقيقات</td></tr>
  </tbody></table></div>
</section>

<!--OPT:employees--><section class="slide" data-part="2" id="employees" data-title="قائمة الموظفين">
  <button class="btn ghost back" data-go="ports">→ العودة للرسم البياني</button>
  <div class="head"><div><h1>قائمة الموظفين</h1><div class="gl"></div></div></div>
  {{EMPLOYEES}}
</section><!--/OPT:employees-->

<section class="slide" data-part="2" id="ports8" data-title="مواقع الزيارات">
  <div class="head"><div><h1>مواقع الزيارات والكشف عن المواد السامة والمؤثرات العقلية 2026م<br><span style="font-size:19px">نسبة الموظفين الذين عليهم ملاحظات (جزاءات وغيابات) لاستهدافهم</span></h1><div class="gl"></div></div></div>
  <div class="card vchart"><h3>عدد العينات</h3><div class="vbars" id="v1"></div><div class="vnames" id="n1"></div></div>
  <div class="p8grid">
    <div class="card vchart"><h3>عدد العينات المستهدفة</h3><div class="vbars" id="v2"></div><div class="vnames" id="n2"></div></div>
    <div class="card vchart"><h3>نسبة المستهدفين من عدد إجمالي العينات من كل جمرك</h3><div class="vbars" id="v3"></div><div class="vnames" id="n3"></div></div>
  </div>
</section>

<section class="slide" data-part="3" id="mou_cover" data-title="مذكرة تفاهم مستشفى الصحة الافتراضي">
  <div class="dark mcover"><svg class="dots" viewBox="0 0 600 480" aria-hidden="true"><circle cx="225" cy="137" r="3" style="animation-delay:-2.6s"/><circle cx="97" cy="334" r="2" style="animation-delay:-1.5s"/><circle cx="89" cy="319" r="2" style="animation-delay:-0.1s"/><circle cx="282" cy="274" r="2" style="animation-delay:-1.0s"/><circle cx="342" cy="277" r="2" style="animation-delay:-3.3s"/><circle cx="123" cy="174" r="2" style="animation-delay:-2.3s"/><circle cx="263" cy="85" r="2" style="animation-delay:-0.2s"/><circle cx="499" cy="128" r="2.5" style="animation-delay:-1.7s"/><circle cx="336" cy="120" r="2.5" style="animation-delay:-2.2s"/><circle cx="409" cy="152" r="2" style="animation-delay:-2.3s"/><circle cx="387" cy="156" r="2.5" style="animation-delay:-0.4s"/><circle cx="424" cy="92" r="2" style="animation-delay:-2.5s"/><circle cx="314" cy="408" r="3" style="animation-delay:-3.1s"/><circle cx="298" cy="359" r="3" style="animation-delay:-1.4s"/><circle cx="187" cy="152" r="2" style="animation-delay:-0.3s"/><circle cx="213" cy="328" r="3" style="animation-delay:-3.5s"/><circle cx="433" cy="289" r="2.5" style="animation-delay:-2.4s"/><circle cx="97" cy="120" r="3" style="animation-delay:-0.7s"/><circle cx="235" cy="137" r="3" style="animation-delay:-1.7s"/><circle cx="402" cy="99" r="2.5" style="animation-delay:-1.4s"/><circle cx="239" cy="364" r="3" style="animation-delay:-2.3s"/><circle cx="293" cy="95" r="2" style="animation-delay:-3.8s"/><circle cx="302" cy="416" r="2" style="animation-delay:-0.2s"/><circle cx="419" cy="218" r="3" style="animation-delay:-1.1s"/><circle cx="257" cy="402" r="2.5" style="animation-delay:-0.1s"/><circle cx="296" cy="241" r="2" style="animation-delay:-2.4s"/><circle cx="312" cy="90" r="2" style="animation-delay:-3.1s"/><circle cx="126" cy="186" r="3" style="animation-delay:-1.6s"/><circle cx="506" cy="314" r="2" style="animation-delay:-0.7s"/><circle cx="265" cy="341" r="2.5" style="animation-delay:-3.5s"/><circle cx="479" cy="280" r="2.5" style="animation-delay:-2.8s"/><circle cx="243" cy="409" r="3" style="animation-delay:-3.8s"/><circle cx="137" cy="102" r="2" style="animation-delay:-0.6s"/><circle cx="397" cy="179" r="2" style="animation-delay:-1.9s"/><circle cx="361" cy="153" r="2.5" style="animation-delay:-1.1s"/><circle cx="134" cy="274" r="2.5" style="animation-delay:-2.4s"/><circle cx="223" cy="124" r="2" style="animation-delay:-1.8s"/><circle cx="505" cy="408" r="3" style="animation-delay:-1.6s"/><circle cx="261" cy="113" r="3" style="animation-delay:-2.5s"/><circle cx="91" cy="157" r="2" style="animation-delay:-3.9s"/><circle cx="285" cy="143" r="2" style="animation-delay:-1.4s"/><circle cx="86" cy="112" r="2" style="animation-delay:-2.3s"/><circle cx="334" cy="111" r="2.5" style="animation-delay:-2.5s"/><circle cx="96" cy="166" r="3" style="animation-delay:-0.6s"/><circle cx="189" cy="237" r="2.5" style="animation-delay:-1.9s"/><circle cx="119" cy="309" r="3" style="animation-delay:-1.9s"/><circle cx="219" cy="103" r="2" style="animation-delay:-0.4s"/><circle cx="235" cy="195" r="3" style="animation-delay:-3.3s"/><circle cx="142" cy="324" r="2" style="animation-delay:-0.8s"/><circle cx="330" cy="245" r="2" style="animation-delay:-2.8s"/><circle cx="73" cy="330" r="2.5" style="animation-delay:-3.9s"/><circle cx="502" cy="106" r="2.5" style="animation-delay:-2.1s"/><circle cx="145" cy="242" r="2" style="animation-delay:-2.1s"/><circle cx="458" cy="317" r="2.5" style="animation-delay:-2.5s"/><circle cx="373" cy="159" r="2" style="animation-delay:-3.3s"/><circle cx="438" cy="176" r="2" style="animation-delay:-2.1s"/><circle cx="242" cy="74" r="2" style="animation-delay:-3.2s"/><circle cx="301" cy="192" r="2" style="animation-delay:-2.8s"/><circle cx="236" cy="288" r="2.5" style="animation-delay:-3.8s"/><circle cx="246" cy="101" r="2" style="animation-delay:-0.4s"/><circle cx="300" cy="160" r="2.5" style="animation-delay:-0.8s"/><circle cx="379" cy="372" r="2" style="animation-delay:-1.9s"/><circle cx="394" cy="236" r="2" style="animation-delay:-3.3s"/><circle cx="121" cy="258" r="2" style="animation-delay:-1.9s"/><circle cx="151" cy="282" r="2.5" style="animation-delay:-0.3s"/><circle cx="429" cy="262" r="3" style="animation-delay:-1.6s"/><circle cx="103" cy="141" r="2" style="animation-delay:-4.0s"/><circle cx="74" cy="137" r="3" style="animation-delay:-3.2s"/><circle cx="134" cy="373" r="3" style="animation-delay:-2.6s"/><circle cx="239" cy="139" r="2" style="animation-delay:-0.1s"/><circle cx="469" cy="392" r="2" style="animation-delay:-2.1s"/><circle cx="131" cy="282" r="2" style="animation-delay:-3.3s"/><circle cx="168" cy="74" r="2.5" style="animation-delay:-0.9s"/><circle cx="316" cy="183" r="2.5" style="animation-delay:-1.0s"/><circle cx="274" cy="127" r="2" style="animation-delay:-3.6s"/><circle cx="241" cy="294" r="3" style="animation-delay:-3.3s"/><circle cx="509" cy="316" r="2" style="animation-delay:-2.1s"/><circle cx="328" cy="321" r="2" style="animation-delay:-3.5s"/><circle cx="457" cy="153" r="2" style="animation-delay:-3.1s"/><circle cx="136" cy="148" r="2" style="animation-delay:-1.9s"/><circle cx="431" cy="121" r="2" style="animation-delay:-1.3s"/><circle cx="325" cy="331" r="3" style="animation-delay:-3.1s"/><circle cx="114" cy="346" r="2" style="animation-delay:-1.0s"/><circle cx="201" cy="81" r="2" style="animation-delay:-2.0s"/><circle cx="347" cy="74" r="2" style="animation-delay:-1.8s"/><circle cx="373" cy="318" r="2" style="animation-delay:-2.8s"/><circle cx="291" cy="320" r="3" style="animation-delay:-2.0s"/><circle cx="186" cy="417" r="2.5" style="animation-delay:-3.7s"/><circle cx="517" cy="163" r="3" style="animation-delay:-0.5s"/><circle cx="122" cy="260" r="3" style="animation-delay:-1.3s"/></svg>
    <div class="org">هيئة الزكاة والضريبة والجمارك<small>Zakat, Tax and Customs Authority</small></div>
    <div class="mt"><h1>مذكرة تفاهم مستشفى الصحة الافتراضي<br>2026-2027م</h1><div class="gl"></div></div>
    <div class="ft">وكالة رأس المال البشري أبريل 2026</div></div>
</section>

<section class="slide" data-part="3" id="mou" data-title="مذكرة التفاهم">
  <div class="head"><div><h1>مذكرة التفاهم مع مستشفى الصحة الافتراضي</h1><div class="gl"></div></div></div>
  <p class="lead">التعاون بين الطرفين لوضع إطار عام لتنظيم وحوكمة العلاقة بين الطرفين وذلك بما يتعلق بأوجه التعاون المشتركة بين الطرفين ومساراتها والتي تصب في مجال الخدمات الصحية النفسية التخصصية. ويبدأ العمل بهذه المذكرة من تاريخ توقيعها <span dir="ltr">2026/03/25</span> ولمدة ثلاث سنوات ميلادية وتجدد تلقائياً.</p>
  <div class="tw"><table class="teal"><thead><tr><th style="width:50%">مسار خدمات الرعاية الصحية وعلاج الإدمان</th><th>مسار تعاون عام</th></tr></thead><tbody>
  <tr><td>طلب الخدمة وتعبئة نموذج الإقرار من قبل الموظف</td><td>دعوة أو مشاركة الطرفين في ورش العمل التي يقيمها أحدهما، ذات العلاقة بمجالات العمل والتعاون المشترك وفقاً لهذه المذكرة والأنظمة واللوائح ذات العلاقة.</td></tr>
  <tr><td>التعاون بين الطرفين لمعالجة أي معلومات تنظيمية أو إجرائية قد تؤثر على تقديم الخدمة ومتابعة الحالات بما يضمن سير العملية بسلاسة وفعالية</td><td>تبادل الخبرات والاستشارات في مجال الغرض من هذه المذكرة بما يتوافق مع الأنظمة والسياسات المعمول بها لدى الطرفين</td></tr>
  <tr><td>تقديم مستشفى الصحة الافتراضي خدمات الرعاية الصحية والنفسية وعلاج الإدمان للحالات المحالة من الهيئة وإحالتها إلى المستشفيات المتخصصة إذا تطلب الأمر والتنسيق مع الجهات الصحية ذات العلاقة</td><td>التعاون لمواءمة وتخطيط تنفيذ المبادرات الحالية والمستقبلية التي تساهم في تحقيق أهداف الطرفين وفق هذه المذكرة</td></tr>
  <tr><td>التزام مستشفى الصحة الافتراضي بتقديم تقارير دورية ربع سنوية تبين مدى التزام المرضى المحالين بحضور المواعيد</td><td>في حال وجود مجالات أخرى يتم الاتفاق عليها تحقيقاً لغرض هذه المذكرة وتساهم في تعزيز التعاون من خلال توقيع ملحق.</td></tr>
  <tr><td>تقديم حملات توعوية بالخدمات المتاحة من قبل الطرف الثاني لموظفي الطرف الأول وعائلاتهم</td><td class="m">---</td></tr>
  </tbody></table></div>
</section>

<section class="slide" data-part="3" id="committee" data-title="مهام لجنة رأس المال البشري">
  <div class="head"><div><h1>مهام لجنة رأس المال البشري - السموم</h1><div class="gl"></div></div></div>
  <div class="status" id="status23"></div>
  <div class="tw"><table><thead><tr><th rowspan="2" style="width:28%">المهام</th><th rowspan="2">الحالة</th><th rowspan="2">تاريخ الإقفال</th><th colspan="2">ملاحظات</th></tr><tr><th>المسؤول</th><th style="width:40%">التحديث</th></tr></thead><tbody><tr><td class="t">مراجعة وزارة الصحة بشأن المدة الزمنية لإعادة الفحص (6 أشهر)</td><td><span class="pill">مكتمل</span></td><td class="nowrap">11/09/2025</td><td>فريق السموم</td><td class="t">يتم تحديد توقيت الفحص الإلزامي الثاني بناءً على ما تراه الجهة مناسباً وفقاً للسياسات والإجراءات المعتمدة لديها، مع الأخذ بالاعتبار أن نظام أوتار لا يقبل إنشاء طلب إلا بعد مضي 6 شهور للحالة الإيجابية.</td></tr><tr><td class="t">دراسة مقترح أن يكون فحص السموم للموظفين داخلياً بشكل شهري وذلك لمتابعة تقدم الموظف في التشافي.</td><td><span class="pill">مكتمل</span></td><td class="nowrap">11/09/2025</td><td>فريق السموم</td><td class="t">فيما يخص تكرار الفحص بشكل شهري للأشخاص الذين سبق وظهرت لديهم نتيجة إيجابية، فإن ذلك يخضع للسياسات والإجراءات المعتمدة لدى جهة العمل، ولا توجد مدة إلزامية موحدة على المستوى الرسمي. يتم تحديد آلية وعدد مرات الفحص بناءً على التقييم العلاجي وبرامج المتابعة الموضوعة لكل حالة على حدة.</td></tr><tr><td class="t">دراسة مقترح إحالة الموظفين من كانت نتيجة فحصه إيجابي إلى (جسور) مع قطاع القانونية والالتزام</td><td><span class="pill">مكتمل</span></td><td class="nowrap">1/3/2026</td><td>تجربة الموظف</td><td class="t">لا نرى مناسبة تحويل أصحاب فحص السموم الإيجابي إلى مركز جسور، وذلك استناداً على النقاط التالية:<ol><li>مراعاة لعدم اختراق خصوصية بيانات الموظف الحساسة المتعلقة بنتيجة فحص السموم ومشاركتها مع جسور.</li><li>الهدف من الجسور هو تعزيز الرفاه الوظيفي عبر تقديم جلسات استشارية توجيهية داعمة لجودة الحياة وليس التشخيص أو الجلسات العلاجية.</li><li>يمتلك الموظف تأمين طبي يتيح له فرصة الحصول على مواعيد في عيادات متخصصة وبكل سرية.</li><li>كانت هناك حالات سابقة تم تحويل موظف فيها بسبب مخالفة غير متعلقة بالسموم إلى جسور وفق التوصية القانونية، وتقدم بسببها الموظف بشكوى إلى نزاهة عبر منصة إكس «تويتر» بأنه تم تحويله إلى جسور وكأنه مريض نفسي.</li></ol>وعليه، نرى أن يتم توجيه الموظف صاحب الفحص الإيجابي بالتعرف على خدمات مركز جسور للاستفادة من الخدمات اختيارياً.</td></tr><tr><td class="t">وضع سياسة لفحص السموم</td><td><span class="pill amb">تحت الإجراء</span></td><td class="nowrap"></td><td>مركز التميز</td><td class="t">السياسة لدى سعادة الوكيل</td></tr><tr><td class="t">الإحالة إلى وزارة الصحة ومتابعة الموظفين بشكل إلزامي</td><td><span class="pill">مكتمل</span></td><td class="nowrap">1/4/2026</td><td>فريق السموم</td><td class="t">تم التوقيع</td></tr><tr><td class="t">الإحالة إلى وزارة الصحة ومتابعة الموظفين</td><td><span class="pill">مكتمل</span></td><td class="nowrap">11/09/2025</td><td>فريق السموم</td><td class="t">تم إحالة بعض الموظفين بشكل تجريبي.</td></tr></tbody></table></div>
</section>

<section class="slide" data-part="3" id="proposed" data-title="الموضوعات المقترح استكمالها">
  <div class="head"><div><div class="date">11 أغسطس 2026</div><h1>الموضوعات المقترح استكمالها ومراجعتها حسب توجيهات سعادة الوكيل</h1><div class="gl"></div></div></div>
  <div class="status" id="status24"></div>
  <div class="tw"><table><thead><tr><th rowspan="2" style="width:28%">المهام</th><th rowspan="2">الحالة</th><th rowspan="2">تاريخ الإقفال</th><th colspan="2">ملاحظات</th></tr><tr><th>المسؤول</th><th style="width:40%">التحديث</th></tr></thead><tbody><tr><td class="t">التعميم على كافة موظفي إدارة خدمات وكالة رأس المال البشري لا يتم قبول أي إفادة تخص الموظفين إلا بتضمين وثيقة تثبت التواصل مع الموظف موثقة بيوم وتاريخ التواصل وتوضيح الإجراء المتبع</td><td><span class="pill">مكتمل</span></td><td class="nowrap">2/07/2026</td><td>إدارة الخدمات</td><td class="t">تم التعميم على جميع الزملاء بإدارة الخدمات</td></tr><tr><td class="t">مشاركة الرسائل النصية ورسائل البريد الإلكتروني بشأن حملات التوعية عن المخدرات مع مدير عام تجربة الموظف بندر الصلحاني لأخذ مرئياته واعتماده</td><td><span class="pill">مكتمل</span></td><td class="nowrap">2/07/2026</td><td>إدارة الخدمات</td><td class="t">تم التعديل وأخذ الاعتماد من أبو يوسف</td></tr><tr><td class="t">متابعة بشكل دوري للحالات المرفوعة للمستشفى الافتراضي</td><td><span class="pill">مكتمل</span></td><td class="nowrap">2/07/2026</td><td>إدارة الخدمات</td><td class="t">تم العمل على ذلك بإرسال محاضر اتصال للحضور والتأكيد على ذلك</td></tr><tr><td class="t">إجراء التعامل مع الحالات الإيجابية (مستشفى صحة الافتراضي)</td><td><span class="pill">مكتمل</span></td><td class="nowrap">5/07/2026</td><td>إدارة الأداء</td><td class="t">تم طلب تعديل مرحلة فسخ العقد للحالة الإيجابية للمرة الثانية في حال وجود نتيجة سلبية سابقة.</td></tr></tbody></table></div>
</section>


<section class="slide" data-part="3" id="announce" data-title="إعلان">
  <div class="head"><div><div class="date">19 مايو 2026</div><h1>إعلان</h1><div class="gl"></div></div></div>
  <div class="card letter"><p class="ctr"><b>مذكرة التفاهم مع مستشفى الصحة الافتراضي</b></p>
  <p><b>الزملاء والزميلات،</b></p>
  <p>نود إبلاغكم بأنه تم الاتفاق والتوقيع مع مستشفى الصحة الافتراضي على التعاون المشترك لتقديم الخدمات التالية:</p>
  <ul><li>خدمات الرعاية الصحية والنفسية.</li><li>خدمات علاج الإدمان، إضافة إلى البرامج التوعوية والوقائية والإرشادية وإحالتها إلى المستشفيات المتخصصة عند اللزوم.</li></ul>
  <p>ولطلب الاستفادة من هذه الخدمات، نأمل التكرم بالتواصل عبر البريد الإلكتروني التالي:<br><a class="link" dir="ltr" href="mailto:HC-MEDICALTEST@zatca.gov.sa">HC-MEDICALTEST@zatca.gov.sa</a></p>
  <p class="ctr">بكم نرتقي،،<br>وكالة رأس المال البشري</p></div>
</section>

<!--OPT:email--><section class="slide" data-part="3" id="emailshot" data-title="تعميم توثيق التواصل">
  <div class="head"><div><div class="date">20 أغسطس 2026</div><h1>تعميم بشأن توثيق التواصل مع الموظفين أو ذويهم</h1><div class="gl"></div></div></div>
  <div class="card frame">{{EMAIL}}</div>
</section><!--/OPT:email-->

<!--OPT:contacts--><section class="slide" data-part="3" id="contacts" data-title="محاضر الاتصال">
  <button class="btn ghost back" data-go="referral">→ العودة للجدول</button>
  <div class="head"><div><div class="date">6 سبتمبر 2026</div><h1>محاضر الاتصال</h1><div class="gl"></div></div></div>
  <div class="gal" id="gal">{{CONTACTS}}</div>
</section><!--/OPT:contacts-->


<section class="slide" data-part="3" id="refmail" data-title="بريد توجيه الموظف">
  <div class="head"><div><div class="date">19 مايو 2026</div><h1>بريد توجيه الموظف لمستشفى الصحة الافتراضي</h1><div class="gl"></div></div></div>
  <div class="card letter"><p><b>مع التحية والتقدير</b></p><p><b>عزيزي الموظف</b></p>
  <p>إشارةً إلى المراسلة عبر البريد الإلكتروني بشأن الإنذار الصادر بحقكم بتاريخ &nbsp;/ &nbsp;/2026م، وحرصاً من الهيئة على منسوبيها ومساعدتهم على الوقاية الصحية.</p>
  <p>تم إطلاق برنامج علاجي مع شركائنا مستشفى الصحة الافتراضي، لتقديم الخدمات الصحية ومساعدة الموظفين في تقييم السلوك وتصحيحها.</p>
  <p>يرجى تعبئة نماذج الإقرار المرفقة وتزويدنا بها، لنتمكن من دعمكم وتسجيلكم في البرنامج مع استشاريين مختصين بسرية تامة خلال مدة 24 ساعة من تاريخ الإرسال،، وتقبلوا تحياتنا..</p>
  <p class="ctr">وكالة رأس المال البشري،، بكم نرتقي</p></div>
</section>

<section class="slide" data-part="3" id="activation" data-title="بريد تفعيل مذكرة التفاهم">
  <div class="head"><div><div class="date">11 أغسطس 2026</div><h1>بريد بشأن تفعيل مذكرة التفاهم المبرمة بين الهيئة ووزارة الصحة</h1><div class="gl"></div></div></div>
  <div class="card letter"><p><b>مع التحية والتقدير،،</b></p>
  <p>إشارةً إلى مذكرة التفاهم المبرمة بين هيئة الزكاة والضريبة والجمارك ووزارة الصحة (مستشفى صحة الافتراضي) بشأن تقديم خدمات الرعاية الصحية الافتراضية، بما في ذلك خدمات الرعاية الصحية النفسية التخصصية، وفقاً للأنظمة والتعليمات المعتمدة.</p>
  <p>نفيدكم بأن الطرف الثاني (مستشفى صحة الافتراضي)، واستناداً إلى ما ورد في المادة الثالثة من مذكرة التفاهم بشأن أوجه التعاون المشتركة، ولا سيما الفقرة (3-4)، فقد لوحظ حتى تاريخه عدم الاستفادة بالشكل المأمول من الخدمات المقدمة من الطرف الثاني، وذلك للأسباب التالية:</p>
  <ol><li>تأجيل المواعيد المخصصة للموظفين طالبي الخدمة، مما يترتب عليه تأخر حصولهم على خدمات الرعاية الصحية المطلوبة.</li>
  <li>عدم التزام الطرف الثاني بتزويد الطرف الأول بالتقارير الدورية ربع السنوية التي توضح مدى التزام المرضى المحالين من قبل الطرف الأول بحضور المواعيد والاستفادة من الخدمات المقدمة.</li>
  <li>عدم التجاوب مع المراسلات البريدية الموجهة للطرف الثاني بشأن تفعيل التعاون المشترك في تنفيذ الحملات والبرامج التوعوية، والتعريف بالخدمات الصحية المتاحة من قبل الطرف الثاني لموظفي الطرف الأول وعائلاتهم، بما يسهم في تحقيق الأهداف المرجوة من مذكرة التفاهم.</li>
  <li>عدم تقديم الدعوات في ورش العمل والفعاليات ذات العلاقة بالخدمات المشمولة بمذكرة التفاهم، بما يحد من فرص الاستفادة من مجالات التعاون المشتركة.</li></ol>
  <p>وعليه، نأمل منكم الاطلاع والإحاطة، والتوجيه بما ترونه مناسباً حيال ما سبق، بما يسهم في تفعيل مذكرة التفاهم والاستفادة من الخدمات المتاحة وتحقيق الأهداف المشتركة بين الطرفين.</p>
  <p class="ctr" style="color:#2F8E97;font-weight:700">وكالة رأس المال البشري،، بكم نرتقي</p></div>
</section>

<section class="slide" data-part="3" id="thanks3" data-title="شكراً">
  <div class="dark thanks"><svg class="arc2" viewBox="0 0 900 460" preserveAspectRatio="none" aria-hidden="true"><defs><linearGradient id="tgthanks3" x1="0" x2="1"><stop offset="0" stop-color="#FFFFFF"/><stop offset=".45" stop-color="#4BB8C4"/><stop offset="1" stop-color="#89A563" stop-opacity=".2"/></linearGradient></defs>
  <path class="draw" d="M70 70 C 210 300, 470 400, 880 380" stroke="url(#tgthanks3)" stroke-width="3" fill="none"/><circle class="tip" cx="70" cy="70" r="7" fill="#fff"/></svg>
  <h1>شكراً</h1></div>
</section>

<!--OPT:notes--><section class="slide" id="deptnotes" data-sub="ports">
  <button class="btn ghost back" data-go="ports">→ العودة للرسم البياني</button>
  <div class="head"><div><h1>ملاحظات إدارة أداء وكالة رأس المال البشري وضمان الجودة</h1><div class="gl"></div></div></div>
  {{NOTES}}
</section><!--/OPT:notes-->
</main>
</div>
<div class="pager"><button id="prev" aria-label="السابق">→</button><span id="pg"></span><button id="next" aria-label="التالي">←</button></div>
<div class="lb" id="lb"><img id="lbImg" alt=""><button class="x" aria-label="إغلاق">×</button><button class="pv" aria-label="السابق">›</button><button class="nx" aria-label="التالي">‹</button></div>

<script>
{
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];


const status=[["الإجمالي","#152446",3,2],["لم يبدأ بعد","#8A7A5C",0,0],["مستمر","#B5C96A",0,0],["معلق","#E07B39",0,0],["حرج","#C0392B",0,0],["على الوقت","#2F6DB5",0,0],["مكتمل","#89A563",3,2],["مغلق","#9AA3AF",0,0]];
const cards=(sel,vals)=>{$(sel).innerHTML=status.map((s,i)=>`<div class="card st"><div class="lab"><i style="background:${s[1]}"></i>${s[0]}</div>${vals[i][0]===null?'':`<div class="top">${vals[i][0]}</div>`}<div class="big">${vals[i][1]}</div></div>`).join('')};
cards('#status',status.map(s=>[s[2],s[3]]));
cards('#status23',[5,0,3,0,0,0,2,0].map(v=>[null,v]));
cards('#status24',[4,0,0,0,0,0,4,0].map(v=>[v,v]));

const R='r',G='g';
const random=[
["74183","26-Apr-26","28-Apr-26","يومين عمل","30-Apr-26","يومين عمل","18-May-26","11 يوم عمل","الميثا امفيتامين + امفيتامين","1-Nov-2026"],
["76569","26-Apr-26","28-Apr-26","يومين عمل","30-Apr-26","يومين عمل","31-May-26","20 يوم عمل","امفيتامين","1-Nov-2026"],
["74856","29-Apr-26","29-Apr-26","يوم عمل","30-Apr-26","يومين عمل","18-Jun-26","34 يوم عمل","امفيتامين","1-Nov-2026"],
["2647","20-Jul-26","20-Jul-26","يوم عمل","21-Jul-26","يوم عمل","29-Jul-26","6 أيام عمل","امفيتامين","30-Jan-2027"],
["75124","30-Aug-26","1-Sep-26","يوم عمل","3-Sep-26","يومين عمل","21-Sep-26","16 يوم","امفيتامين","5-Mar-2027"],
["73678","2-Sep-26","2-Sep-26","يوم عمل","3-Sep-26","يومين عمل","21-Sep-26","16 يوم","امفيتامين","5-Mar-2027"],
["100769","14-Sep-26","21-Sep-26","يوم عمل","24-Sep-26","ثلاثة أيام عمل","1-Nov-26","5 أيام","الميثا امفيتامين + امفيتامين","27-Mar-2027"],
["101366","14-Sep-26","21-Sep-26","يوم عمل","24-Sep-26","ثلاثة أيام عمل","يبقى مكانه","-","امفيتامين","27-Mar-2027"],
["76366","14-Oct-26","16-Oct-26","يوم عمل","18-Oct-26","يومين عمل","","","حشيش","27-Apr-2027"]];
$('#tRandom tbody').innerHTML=random.map((r,i)=>`<tr><td class="id">${r[0]}</td><td class="nowrap">${r[1]}</td><td class="nowrap">${r[2]}</td><td class="r nowrap">${r[3]}</td><td class="nowrap">${r[4]}</td><td class="r nowrap">${r[5]}</td><td class="nowrap">${r[6]}</td><td class="r nowrap">${r[7]}</td><td class="r">${r[8]}</td>${i===0?`<td rowspan="${random.length}" style="font-weight:600;background:#fff">سيتم استهدافهم<br>بعد 6 أشهر</td>`:''}<td class="g nowrap" style="font-weight:600">${r[9]}</td></tr>`).join('');

const second=[
["71648","21-Apr-26","22-Apr-26","يوم عمل","30-Jun-26","49 يوم عمل","—","لا يوجد بسبب النقل المسبق لديه","امفيتامين","1-Nov-2026"],
["77187","15-Sep-26","15-Sep-26","يوم عمل","15-Sep-26","يوم عمل","—","لا يوجد بسبب طبيعة الوظيفة","حشيش","30-Apr-27"],
["100403","14-Sep-26","14-Sep-26","يوم عمل","15-Sep-26","يوم عمل","—","لا يوجد بسبب النقل المسبق","امفيتامين","30-Apr-27"],
["101300","14-Sep-26","14-Sep-26","يوم عمل","15-Sep-26","يوم عمل","—","لا يوجد بسبب النقل المسبق","حشيش","30-Apr-27"]];
$('#tSecond tbody').innerHTML=second.map(r=>`<tr><td class="id">${r[0]}</td><td class="nowrap">${r[1]}</td><td class="nowrap">${r[2]}</td><td class="r nowrap">${r[3]}</td><td class="nowrap">${r[4]}</td><td class="r nowrap">${r[5]}</td><td class="m">${r[6]}</td><td class="r">${r[7]}</td><td class="r">${r[8]}</td><td class="g nowrap" style="font-weight:600">${r[9]}</td></tr>`).join('');

const non=[
["100769","ميناء جدة الإسلامي","31/3/2026","1/4/2026","لم تثبت لديه المخالفة","","14/9/2026","—","—","تم إعادة الفحص"],
["100937","ميناء جدة الإسلامي","31/3/2026","1/4/2026","26/06/2026","تم الإنذار في المرة (1)","14/9/2026","14/9/2026","",""],
["100223","البطحاء","10/6/2026","14/6/2026","29/06/2026","تم الإنذار في المرة (1)","لم يتم","لم يتم","",""],
["76515","مطار الملك خالد","11/6/2026","11/6/2026","24/6/2026","تم الإنذار في المرة (1)","لم يتم","لم يتم","",""],
["71229","ميناء الجبيل","8/9/2026","10/9/2026","لم تثبت لديه المخالفة","وفقاً لرأي القانونية وسيتم إعادة فحصه","22/11/2026","23/11/2026","","تم استدعاؤه مرة ثانية وطلب إعادة فحصه مرة أخرى"],
["74038","ميناء راس تنورة","9/9/2026","10/9/2026","لم تثبت لديه المخالفة","سيتم إعادة الفحص","لم يتم","لم يتم","",""],
["100194","ميناء الجبيل","8/9/2026","10/9/2026","","","22/11/2026","—","—","تم فحصه في المرة الثانية"],
["100644","ميناء الملك عبدالله","13/9/2026","13/9/2026","","","لم يتم","لم يتم","",""],
["77600","ميناء جدة الإسلامي","14/9/2026","14/9/2026","لم تثبت لديه المخالفة","وفقاً لرأي القانونية وسيتم إعادة فحصه","لم يتم","لم يتم","",""],
["101367","ميناء جدة الإسلامي","14/9/2026","14/9/2026","","","لم يتم","لم يتم","",""],
["73835","ميناء راس الخير","22/11/2026","23/11/2026","","","","","",""],
["74783","جسر الملك فهد","22/11/2026","23/11/2026","","","","","",""]];
const c=v=>v==='لم يتم'||v==='—'?`<td class="m nowrap">${v}</td>`:`<td class="nowrap">${v}</td>`;
$('#tNon tbody').innerHTML=non.map(r=>`<tr><td class="id">${r[0]}</td><td>${r[1]}</td>${c(r[2])}${c(r[3])}${c(r[4])}<td class="t">${r[5]}</td>${c(r[6])}${c(r[7])}${c(r[8])}<td class="t">${r[9]}</td></tr>`).join('');

const ref=[
["74783","جسر الملك فهد","3-May-26","4-May-26","5-May-26","لا يوجد","تم أخذ موعد في 29/6/2026، ومن ثم تم تأجيل الموعد إلى 3/9/26 وللمرة الثالثة تم تأجيل الموعد إلى 8/9/26",0],
["76569","مطار الأمير محمد بن عبدالعزيز","3-May-26","10-May-26","10-May-26","تم العلاج عبر وصفة طبية بتاريخ 1/11/26","تم أخذ موعد في 24/8/2026 حيث تم التواصل معه من قبل مستشفى الصحة الافتراضي وتم إبلاغه بتحويله إلى عيادة إدارة بتاريخ 9/9/2026 وإعطاء موعد آخر بتاريخ 27/9/2026",0],
["74856","جسر الملك فهد","3-May-26","لم يرد","—","","تم الاتصال به وأفاد بأنه لا يحتاج للعلاج",1],
["71648","المركز الرئيسي","30-Jun-26","6-Jul-26","6-Jul-26","تم العلاج عبر وصفة طبية بتاريخ 2610/11/","تم التواصل مع الموظف من مستشفى الصحة الافتراضي وأبلغهم بأن لا يحتاج للعلاج، وبعد أن تم التفاهم مع الموظف على إلزامه بالعلاج طلبت مستشفى الصحة الافتراضي إرسال بريد من قبل الهيئة وتم ذلك بتحديد موعد جديد في يوم 7/9/2026",0],
["2643","الحديثة","22-Jul-26","26-Jul-26","27-Jul-26","","تم إعطاؤه موعد بتاريخ 22/9/2026",0],
["75124","ميناء نيوم","6-Sep-26","لم يرد","لم يتم","","تم الاتصال على الجوال أكثر من مرة والجوال مغلق ولم يتم الرد ويطالب بإعادة التحليل",0],
["73678","مطار الأمير سلطان بن عبدالعزيز","6-Sep-26","لم يرد","—","","تم الاتصال بالموظف وأفاد بأنه لا يحتاج للعلاج ولا يستخدم العقاقير المحظورة",1],
["101300","ميناء الجبيل","20-Sep-26","20-Sep-26","21-Sep-26","تم العلاج عبر وصفة طبية بتاريخ 18/10/26","تم تحويله إلى المستشفى لتحديد موعد",0],
["100403","ميناء الجبيل","14-Sep-26","14-Sep-26","21-Sep-26","تم العلاج عبر وصفة طبية بتاريخ 1/11/26","تم تحويله إلى المستشفى لتحديد موعد",0],
["77187","ميناء الجبيل","20-Sep-26","20-Sep-26","21-Sep-26","","تم تحويله إلى المستشفى لتحديد موعد",0],
["100769","ميناء جدة الإسلامي","28-Sep-26","لم يرد","—","","تم الاتصال ولم يستجب على الاتصالات",0],
["101366","ميناء الملك عبدالله (رابغ)","29-Sep-26","لم يرد","—","","الجوال مغلق",0],
["76366","مطار الأمير نايف بن عبدالعزيز","19-Oct-26","19-Oct-26","19-Oct-26","","تم تحويله إلى المستشفى لتحديد موعد",0]];
const c2=v=>['لم يرد','لم يتم','—'].includes(v)?`<td class="m nowrap">${v}</td>`:`<td class="nowrap">${v}</td>`;
$('#tRef tbody').innerHTML=ref.map(r=>`<tr${r[7]?' class="hl"':''}><td class="id">${r[0]}</td><td>${r[1]}</td>${c2(r[2])}${c2(r[3])}${c2(r[4])}<td>${r[5]}</td><td class="t">${r[6]}</td></tr>`).join('');

const ports=[["جمرك الميناء الجاف",10,34,29],["جمرك مطار الملك خالد",25,80,31],["جمرك مطار الملك فهد الدولي",8,47,17],["جمرك ميناء الملك عبد العزيز",10,44,23],["جمرك ميناء جدة الإسلامي",16,58,28],["جمرك مطار الملك عبدالعزيز",25,76,33],["جمرك مطار الأمير محمد بن عبدالعزيز",24,28,86],["جمرك جسر الملك فهد",37,53,70],["جمرك مطار الملك خالد",38,38,100],["جمرك مطار الأحساء",0,3,0],["جمرك سلوى",2,24,8],["جمرك البطحاء",8,51,16],["جمرك الحديثة",9,31,29],["جمرك ميناء ومطار نيوم",6,23,26],["جمرك الدرة",1,20,5],["جمرك حالة عمار",12,20,60],["جمرك مطار الأمير سلطان",5,13,38],["جمرك جديدة عرعر",3,17,18],["جمرك مطار الجوف",4,7,57],["جمرك ميناء جدة الإسلامي",15,37,41],["جمرك ميناء رابغ",4,16,25],["جمرك مطار الطائف",2,8,25],["جمرك الخفجي",1,30,3],["جمرك ميناء الجبيل",4,5,80],["جمرك ميناء راس تنورة",1,1,100]];
const maxS=Math.max(...ports.map(p=>p[2]));
function drawPorts(byPct){
  const list=byPct?[...ports].sort((a,b)=>b[3]-a[3]):ports;
  $('#prows').innerHTML=list.map(p=>`<div class="prow" title="${p[0]}: ${p[1]} مستهدف من ${p[2]} عينة"><span class="nm">${p[0]}</span><div class="track"><div class="outer" style="width:0" data-w="${p[2]/maxS*100}"><div class="inner" style="width:${p[2]?p[1]/p[2]*100:0}%"></div></div></div><span class="nums">${p[1]} / ${p[2]}</span><span class="pc">${p[3]}%</span></div>`).join('');
  requestAnimationFrame(()=>requestAnimationFrame(()=>$$('#prows .outer').forEach(o=>o.style.width=o.dataset.w+'%')));
  $('#sPct').setAttribute('aria-pressed',byPct);$('#sOrig').setAttribute('aria-pressed',!byPct);
}
$('#sPct').onclick=()=>drawPorts(true);$('#sOrig').onclick=()=>drawPorts(false);


const months=[["أغسطس",2,1],["سبتمبر",1,2],["أكتوبر",1,3],["نوفمبر",1,4],["ديسمبر",1,5]];
$('#mons').innerHTML=months.map(m=>`<div><div class="mh">${m[0]}</div><div class="wks">${[1,2,3,4].map(w=>`<div class="wk"><div class="cell${w===m[1]?' on':''}">W${w}</div>${w===m[1]?`<div class="chip">الإعلان رقم (${m[2]})</div>`:''}</div>`).join('')}</div></div>`).join('');


(function(){
  const W=1200,H=600,P=(x,y)=>`left:${x/W*100}%;top:${y/H*100}%`,S=(w,h)=>`width:${w/W*100}%;height:${h/H*100}%`;
  const boxes=[
    [1010,175,120,60,"رصد حالة إيجابية","اخصائي خدمات الموظفين"],
    [830,170,150,70,"إشعار الموظف بالإحالة لمستشفى الصحة الافتراضي","اخصائي خدمات الموظفين","يومين عمل"],
    [520,50,170,70,"إحالة الموظف لإدارة علاقات الموظفين والتحقيقات","اخصائي خدمات الموظفين","يومين عمل"],
    [690,335,150,70,"إحالة الإقرار لمستشفى الصحة الافتراضي لبدء الإجراءات","اخصائي خدمات الموظفين","يوم عمل"],
    [520,335,145,70,"إرسال تقرير ربع سنوي عن حالة الموظف","مستشفى الصحة الافتراضي"],
    [360,330,150,80,"استدعاء الموظف للفحص مرة أخرى بعد مضي 6 أشهر كحد أدنى من النتيجة","اخصائي خدمات الموظفين"],
    [60,340,100,60,"فسخ العقد","","خمسة أيام عمل"],
    [212,480,180,80,"متابعة الموظف والفحص مرة أخرى بعد مضي 6 أشهر كحد أدنى من النتيجة","اخصائي خدمات الموظفين"],
    [430,490,125,60,"إيجابية بعد عينة سلبية",""]];
  let h='';
  boxes.forEach(b=>{
    h+=`<div class="bx" style="${P(b[0],b[1])};${S(b[2],b[3])}">${b[4]}</div>`;
    if(b[5])h+=`<div class="role" style="right:${(W-(b[0]+b[2]/2))/W*100}%;top:${(b[1]+b[3]+6)/H*100}%">${b[5]}</div>`;
    if(b[6])h+=`<div class="tm" style="right:${(W-(b[0]+b[2]/2))/W*100}%;top:${(b[1]-26)/H*100}%">${b[6]}</div>`;
  });
  const dia=(cx,cy,w,hh,t)=>`<polygon points="${cx},${cy-hh/2} ${cx+w/2},${cy} ${cx},${cy+hh/2} ${cx-w/2},${cy}" fill="#fff" stroke="#152446" stroke-width="1.5"/>`;
  const L=(pts,dash)=>`<polyline points="${pts.map(p=>p.join(',')).join(' ')}" fill="none" stroke="#6B7484" stroke-width="1.4" ${dash?'stroke-dasharray="5 4"':''} marker-end="url(#ah)"/>`;
  const svg=`<svg viewBox="0 0 ${W} ${H}" aria-hidden="true"><defs><marker id="ah" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="#6B7484"/></marker></defs>
    <circle cx="1165" cy="205" r="16" fill="#fff" stroke="#152446" stroke-width="2"/>
    <circle cx="45" cy="205" r="16" fill="#fff" stroke="#152446" stroke-width="5"/>
    ${dia(745,205,110,84)}${dia(302,370,96,84)}
    ${L([[1149,205],[1132,205]])}${L([[1010,205],[982,205]])}${L([[830,205],[802,205]])}
    ${L([[745,163],[745,85],[692,85]])}
    ${L([[745,247],[745,333]])}
    ${L([[520,85],[45,85],[45,187]])}
    ${L([[690,370],[667,370]])}${L([[520,370],[512,370]])}${L([[360,370],[352,370]])}
    ${L([[254,370],[162,370]])}
    ${L([[60,370],[45,370],[45,223]])}
    ${L([[302,412],[302,478]],true)}
    ${L([[390,520],[428,520]])}
    ${L([[555,520],[968,520],[968,242]])}
  </svg>`;
  h+=`<div class="dtx" style="right:${(W-745)/W*100}%;top:${205/H*100}%;width:7%">الموافقة</div>`;
  h+=`<div class="dtx" style="right:${(W-302)/W*100}%;top:${370/H*100}%;width:6%">نتيجة<br>الفحص</div>`;
  h+=`<div class="dl" style="${P(755,120)}">غير موافق / لم يرد</div>`;
  h+=`<div class="dl" style="${P(755,280)}">موافق</div>`;
  h+=`<div class="dl" style="${P(163,322)};width:${88/W*100}%;white-space:normal">إيجابي للمرة الثانية على التوالي</div>`;
  h+=`<div class="dl" style="${P(262,432)}">سلبي</div>`;
  h+=`<div class="dl" style="${P(312,432)}">خمسة أيام عمل</div>`;
  h+=`<div class="dl" style="${P(1132,232)};font-weight:600">بداية الإجراء</div>`;
  h+=`<div class="dl" style="${P(12,228)};font-weight:600">نهاية الإجراء</div>`;
  $('#pd').innerHTML=svg+h;
})();

const lb=$('#lb');let grp=[],cur=0;
const show1=()=>{$('#lbImg').src=grp[cur].src;lb.classList.toggle('one',grp.length<2)};
document.addEventListener('click',e=>{const im=e.target.closest('img[data-g]');if(!im)return;grp=$$(`img[data-g="${im.dataset.g}"]`);cur=grp.indexOf(im);show1();lb.classList.add('on')});
const step=d=>{if(!grp.length)return;cur=(cur+d+grp.length)%grp.length;show1()};
lb.querySelector('.x').onclick=()=>lb.classList.remove('on');
lb.querySelector('.nx').onclick=()=>step(1);lb.querySelector('.pv').onclick=()=>step(-1);
lb.onclick=e=>{if(e.target===lb)lb.classList.remove('on')};

const p8=[["جمرك الميناء الجاف",10,34,29],["جمرك مطار الملك خالد",25,80,31],["جمرك مطار الملك فهد الدولي",8,47,17],["جمرك ميناء الملك عبد العزيز",10,44,23],["جمرك ميناء جدة الإسلامي",16,58,28],["جمرك مطار الملك عبدالعزيز",25,76,33],["جمرك مطار الأمير محمد بن عبدالعزيز",24,28,86],["جمرك جسر الملك فهد",37,53,70]];
const vb=(id,nid,vals,fmt,color)=>{const mx=Math.max(...vals);
  $('#'+id).innerHTML=vals.map((v,i)=>`<div class="vb" title="${p8[i][0]}: ${fmt(v)}"><span class="v">${fmt(v)}</span><div class="b" data-h="${v/mx*100}" style="background:${color}"></div></div>`).join('');
  $('#'+nid).innerHTML=p8.map(p=>`<span>${p[0].replace('جمرك ','')}</span>`).join('');};
vb('v1','n1',p8.map(p=>p[2]),v=>v,'var(--navy)');
vb('v2','n2',p8.map(p=>p[1]),v=>v,'#2F6DB5');
vb('v3','n3',p8.map(p=>p[3]),v=>v+'%','var(--tif)');

$$('.search[data-for]').forEach(s=>{const t=document.getElementById(s.dataset.for),cnt=s.nextElementSibling;
  const f=()=>{const k=s.value.trim();let n=0;[...t.tBodies[0].rows].forEach(r=>{const ok=!k||r.textContent.includes(k);r.style.display=ok?'':'none';if(ok)n++});cnt.textContent=`${n} سجل`};
  s.oninput=f;f();});


const main=$('#main'),slides=$$('.slide'),deck=slides.filter(s=>!s.dataset.sub);
const PARTS={1:'عرض تحليل السموم لعام 2026',2:'مبادرة الحملات التوعوية',3:'مذكرة تفاهم مستشفى الصحة الافتراضي'};
$('#menu').innerHTML=deck.map((s,i)=>(i===0||deck[i-1].dataset.part!==s.dataset.part?`<li class="gh">${PARTS[s.dataset.part]}</li>`:'')+`<li><button data-go="${s.id}"><b>${i+1}</b><span>${s.dataset.title}</span></button></li>`).join('');
function countUp(root){
  root.querySelectorAll('[data-count]').forEach(el=>{const to=+el.dataset.count;if(!to){el.textContent='0';return}
    const t0=performance.now(),d=900;const step=t=>{const k=Math.min(1,(t-t0)/d);el.textContent=Math.round(to*(1-Math.pow(1-k,3)));if(k<1)requestAnimationFrame(step)};requestAnimationFrame(step)});
  root.querySelectorAll('.vb .b').forEach(b=>{b.style.height='0';requestAnimationFrame(()=>requestAnimationFrame(()=>b.style.height=b.dataset.h+'%'))});
  root.querySelectorAll('.donut').forEach(d=>{const a=d.querySelector('.arc'),C=2*Math.PI*42,p=Math.min(+d.dataset.pct,100);
    a.style.strokeDasharray=C;a.style.strokeDashoffset=C;requestAnimationFrame(()=>requestAnimationFrame(()=>a.style.strokeDashoffset=C*(1-p/100)))});
}
function show(id,push=true){
  const s=document.getElementById(id)||deck[0];
  slides.forEach(x=>x.classList.toggle('on',x===s));
  const navId=s.dataset.sub||s.id,i=deck.findIndex(d=>d.id===navId);
  $$('#menu button').forEach(b=>b.setAttribute('aria-current',b.dataset.go===navId));
  $('#pg').textContent=`${PARTS[deck[i].dataset.part]} · ${i+1} / ${deck.length}`;
  main.scrollTop=0;window.scrollTo(0,0);document.body.scrollTop=0;document.documentElement.scrollTop=0;countUp(s);
  if(s.id==='ports')drawPorts($('#sPct').getAttribute('aria-pressed')!=='false');
  if(push&&location.hash!=='#'+s.id)history.replaceState(null,'','#'+s.id);
}
document.addEventListener('click',e=>{const b=e.target.closest('[data-go]');if(b){show(b.dataset.go)}});
const idx=()=>{const s=slides.find(x=>x.classList.contains('on'));return deck.findIndex(d=>d.id===(s.dataset.sub||s.id))};
$('#next').onclick=()=>show(deck[Math.min(idx()+1,deck.length-1)].id);
$('#prev').onclick=()=>show(deck[Math.max(idx()-1,0)].id);
document.addEventListener('keydown',e=>{
  if(e.target.matches('input,textarea'))return;
  if(lb.classList.contains('on')){if(e.key==='Escape')lb.classList.remove('on');if(e.key==='ArrowLeft')step(1);if(e.key==='ArrowRight')step(-1);return}
  if(e.key==='f'||e.key==='F'||e.key==='ب'){togglePresent();return}
  if(e.key==='Escape'&&document.body.classList.contains('present')){togglePresent();return}
  if(e.key==='ArrowLeft')$('#next').click();if(e.key==='ArrowRight')$('#prev').click();});
const togglePresent=()=>{const on=!document.body.classList.contains('present');document.body.classList.toggle('present',on);
  try{if(on&&!document.fullscreenElement)document.documentElement.requestFullscreen();else if(!on&&document.fullscreenElement)document.exitFullscreen()}catch(e){}};
$('#presentBtn').onclick=togglePresent;
document.addEventListener('fullscreenchange',()=>{if(!document.fullscreenElement)document.body.classList.remove('present')});
window.addEventListener('hashchange',()=>show(location.hash.slice(1),false));
show(location.hash.slice(1)||'cover1',false);
window.addEventListener('load',()=>setTimeout(()=>{window.scrollTo(0,0);document.body.scrollTop=0;document.documentElement.scrollTop=0},60));
}
</script>
</body>
</html>
"""

if __name__ == "__main__":
    build()
