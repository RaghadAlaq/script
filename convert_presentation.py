# -*- coding: utf-8 -*-
"""
يسوي شيئين من عرض HTML:
  1) ملف HTML واحد فيه كل الصور (ترسلينه لوحده بالإيميل)
  2) ملف PowerPoint مطابق للعرض (كل شريحة صورة بدقة عالية)

طريقة الاستخدام:
1) ضعي هذا الملف في أي مكان (مثلاً سطح المكتب).
2) شغّليه:  python embed_images.py
3) اختاري ملف الـ HTML الأصلي (الموجود بجانب الصور، وليس النسخة المفتوحة من الإيميل).
4) ينشأ بجانبه: <الاسم>_جاهز.html  و  <الاسم>.pptx
"""

import base64
import mimetypes
import os
import re
import sys
from urllib.parse import unquote

mimetypes.add_type("image/svg+xml", ".svg")
mimetypes.add_type("image/webp", ".webp")
mimetypes.add_type("font/woff2", ".woff2")
mimetypes.add_type("font/woff", ".woff")
mimetypes.add_type("font/ttf", ".ttf")
mimetypes.add_type("font/otf", ".otf")

found, missing = [], []


def is_local(path):
    p = path.strip().lower()
    return p and not p.startswith(("data:", "http:", "https:", "//", "#", "mailto:", "javascript:"))


IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".ico", ".bmp")
SEARCH_DIRS = []
_name_index = None


def _build_index():
    """فهرس بأسماء الصور في مجلد العرض وسطح المكتب والتنزيلات والمستندات"""
    global _name_index
    _name_index = {}
    for d in SEARCH_DIRS:
        if not os.path.isdir(d):
            continue
        for root, dirs, files in os.walk(d):
            if root.count(os.sep) - d.count(os.sep) > 4:
                dirs[:] = []
                continue
            for fn in files:
                if fn.lower().endswith(IMG_EXT + (".css", ".js", ".woff", ".woff2", ".ttf", ".otf")):
                    _name_index.setdefault(fn.lower(), os.path.join(root, fn))


def resolve(path, base_dir):
    p = unquote(path.strip().split("?")[0].split("#")[0]).replace("\\\\", "\\")
    if p.lower().startswith("file:///"):
        p = p[8:]
    elif p.lower().startswith("file://"):
        p = p[7:]
    full = os.path.normpath(p if os.path.isabs(p) or re.match(r"^[a-zA-Z]:[\\/]", p)
                            else os.path.join(base_dir, p))
    if os.path.isfile(full):
        return full
    # بحث باسم الملف فقط في المجلدات القريبة
    if _name_index is None:
        _build_index()
    name = os.path.basename(p.replace("\\", "/")).lower()
    return _name_index.get(name)


def fetch_url(url):
    try:
        import urllib.request
        with urllib.request.urlopen(url, timeout=15) as r:
            data = r.read()
            mime = r.headers.get_content_type()
        if not mime.startswith("image/"):
            mime = mimetypes.guess_type(url.split("?")[0])[0] or "image/png"
        return data, mime
    except Exception:
        return None, None


def to_data_uri(path, base_dir):
    if path.lower().startswith(("http:", "https:", "//")):
        url = "https:" + path if path.startswith("//") else path
        data, mime = fetch_url(url)
        if data is None:
            missing.append(path + "   (رابط إنترنت/شبكة لم أستطع تحميله)")
            return None
        found.append(path)
        return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
    full = resolve(path, base_dir)
    if not full:
        missing.append(path)
        return None
    mime = mimetypes.guess_type(full)[0] or "application/octet-stream"
    with open(full, "rb") as f:
        data = base64.b64encode(f.read()).decode("ascii")
    found.append(path)
    return f"data:{mime};base64,{data}"


def is_image_ref(val):
    v = val.strip().split("?")[0].split("#")[0].lower()
    return v.endswith(IMG_EXT) and not v.startswith("data:")


def embed_css_urls(css, base_dir):
    def repl(m):
        quote, url = m.group(1), m.group(2)
        if not is_local(url) and not is_image_ref(url):
            return m.group(0)
        uri = to_data_uri(url, base_dir)
        return f"url({quote}{uri}{quote})" if uri else m.group(0)
    return re.sub(r"""url\(\s*(['"]?)([^'")]+)\1\s*\)""", repl, css)


def process(html, base_dir):
    # 1) ملفات CSS المحلية -> <style>
    def css_link(m):
        tag = m.group(0)
        if not re.search(r"""rel\s*=\s*["']?stylesheet""", tag, re.I):
            return tag
        href = re.search(r"""href\s*=\s*["']([^"']+)["']""", tag, re.I)
        if not href or not is_local(href.group(1)):
            return tag
        full = resolve(href.group(1), base_dir)
        if not full:
            missing.append(href.group(1))
            return tag
        with open(full, encoding="utf-8", errors="ignore") as f:
            css = embed_css_urls(f.read(), os.path.dirname(full))
        found.append(href.group(1))
        return f"<style>\n{css}\n</style>"
    html = re.sub(r"<link\b[^>]*>", css_link, html, flags=re.I)

    # 2) ملفات JS المحلية -> <script> داخلي
    def js_tag(m):
        src = m.group(2)
        if not is_local(src):
            return m.group(0)
        full = resolve(src, base_dir)
        if not full:
            missing.append(src)
            return m.group(0)
        with open(full, encoding="utf-8", errors="ignore") as f:
            js = f.read().replace("</script>", "<\\/script>")
        found.append(src)
        attrs = re.sub(r"""\s*src\s*=\s*["'][^"']*["']""", "", m.group(1) + m.group(3))
        return f"<script{attrs}>\n{js}\n</script>"
    html = re.sub(r"""<script\b([^>]*?)\bsrc\s*=\s*["']([^"']+)["']([^>]*)>\s*</script>""",
                  js_tag, html, flags=re.I)

    # 3) الصور والأيقونات والفيديو: src / href (للأيقونة) / poster / xlink:href
    def attr(m):
        name, quote, val = m.group(1), m.group(2), m.group(3)
        if not is_local(val) and not is_image_ref(val):
            return m.group(0)
        ext = os.path.splitext(unquote(val.split("?")[0]))[1].lower()
        if name.lower() in ("href", "xlink:href") and ext not in (
                ".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".ico", ".bmp"):
            return m.group(0)  # روابط عادية لا نلمسها
        uri = to_data_uri(val, base_dir)
        return f"{name}={quote}{uri}{quote}" if uri else m.group(0)
    html = re.sub(r"""\b(src|poster|href|xlink:href)\s*=\s*(["'])([^"']+)\2""", attr, html, flags=re.I)

    # 4) srcset
    def srcset(m):
        parts = []
        for item in m.group(2).split(","):
            bits = item.strip().split()
            if bits and is_local(bits[0]):
                uri = to_data_uri(bits[0], base_dir)
                if uri:
                    bits[0] = uri
            parts.append(" ".join(bits))
        return f"srcset={m.group(1)}{', '.join(parts)}{m.group(1)}"
    html = re.sub(r"""\bsrcset\s*=\s*(["'])([^"']+)\1""", srcset, html, flags=re.I)

    # 5) url(...) داخل <style> وداخل style="..."
    html = embed_css_urls(html, base_dir)

    # 6) أي مسار صورة مكتوب كنص داخل JavaScript أو أي مكان آخر
    def any_img(m):
        q, val = m.group(1), m.group(2)
        uri = to_data_uri(val, base_dir)
        return f"{q}{uri}{q}" if uri else m.group(0)
    html = re.sub(r"""(["'`])((?!data:)[^"'`\n<>]{1,400}?\.(?:png|jpe?g|gif|svg|webp|ico|bmp)(?:\?[^"'`\n]*)?)\1""",
                  any_img, html, flags=re.I)
    return html


def leftovers(html):
    """مسارات صور ما زالت خارج الملف بعد الدمج"""
    refs = re.findall(r"""["'`(]((?!data:)[^"'`()\n<>]{1,400}?\.(?:png|jpe?g|gif|svg|webp|ico|bmp))""",
                      html, flags=re.I)
    return sorted(set(r.strip() for r in refs))


def pick_file():
    if len(sys.argv) > 1:
        return sys.argv[1]
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        return filedialog.askopenfilename(title="اختاري ملف الـ HTML",
                                          filetypes=[("HTML", "*.html *.htm")])
    except Exception:
        return input("الصقي مسار ملف الـ HTML: ").strip().strip('"')




# =====================================================================
#                الجزء الثاني: تحويل العرض إلى PowerPoint
# =====================================================================
# الفكرة: نفتح العرض في متصفح Edge (بدون نافذة)، ونصوّر كل شريحة
# بدقة عالية، ثم نضع كل صورة كشريحة كاملة في ملف PowerPoint.
# النتيجة مطابقة للعرض شكلاً، لكن النصوص داخلها صورة (غير قابلة للتعديل).

import hashlib
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

W_PX, H_PX = 1920, 1080          # مقاس الصورة (16:9)
SCALE = 2                         # دقة مضاعفة حتى يكون النص حاداً
EMU_W, EMU_H = 12192000, 6858000  # مقاس شريحة PowerPoint 16:9


def find_browser():
    cands = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]
    for c in cands:
        if os.path.isfile(c):
            return c
    for name in ("msedge", "chrome", "google-chrome", "chromium"):
        p = shutil.which(name)
        if p:
            return p
    return None


def shot(browser, url, out_png, profile_dir, wait_ms):
    args = [
        browser, "--headless=new", "--disable-gpu", "--hide-scrollbars",
        "--no-first-run", "--no-default-browser-check", "--mute-audio",
        f"--user-data-dir={profile_dir}",
        f"--window-size={W_PX},{H_PX}",
        f"--force-device-scale-factor={SCALE}",
        f"--virtual-time-budget={wait_ms}",
        "--allow-file-access-from-files",
        f"--screenshot={out_png}", url,
    ]
    if os.name != "nt":
        args.insert(1, "--no-sandbox")
    subprocess.run(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
    return os.path.isfile(out_png) and os.path.getsize(out_png) > 0


def capture_slides(html_path, n_slides, wait_ms=6000, max_slides=60):
    browser = find_browser()
    if not browser:
        print("❌ لم أجد متصفح Edge أو Chrome.")
        return []
    url = Path(os.path.abspath(html_path)).as_uri()
    work = tempfile.mkdtemp(prefix="slides_")
    profile = os.path.join(work, "profile")

    limit = (n_slides + 1) if n_slides else max_slides
    slides, seen, dup_run = [], set(), 0
    # أولاً الصفحة بدون رقم، ثم #1 #2 #3 ... (يدعم العروض التي تبدأ من 0 أو 1)
    targets = [("", "")] + [(f"#{i}", str(i)) for i in range(0 if not n_slides else 1, limit + 1)]
    for frag, label in targets:
        png = os.path.join(work, f"s_{label or 'base'}.png")
        print(f"  تصوير الشريحة {len(slides) + 1} ...", end="\r")
        if not shot(browser, url + frag, png, profile, wait_ms):
            continue
        h = hashlib.md5(open(png, "rb").read()).hexdigest()
        if h in seen:
            dup_run += 1
            if not n_slides and dup_run >= 3:
                break
            continue
        dup_run = 0
        seen.add(h)
        slides.append(png)
        if n_slides and len(slides) >= n_slides:
            break
    print(" " * 40, end="\r")
    return slides


def _x(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements>
<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="152446"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="009ADE"/></a:accent1>
<a:accent2><a:srgbClr val="4BB8C4"/></a:accent2><a:accent3><a:srgbClr val="89A563"/></a:accent3><a:accent4><a:srgbClr val="152446"/></a:accent4>
<a:accent5><a:srgbClr val="00828E"/></a:accent5><a:accent6><a:srgbClr val="10CFC9"/></a:accent6><a:hlink><a:srgbClr val="009ADE"/></a:hlink>
<a:folHlink><a:srgbClr val="00828E"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme></a:themeElements></a:theme>"""

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
EMPTY_TREE = ('<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
              '<p:grpSpPr/></p:spTree></p:cSld>')
LAYOUT_TREE = EMPTY_TREE.replace("<p:cSld>", '<p:cSld name="Blank">')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def build_pptx(images, out_path, title="عرض"):
    n = len(images)
    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>']
    ct += [f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
           for i in range(1, n + 1)]
    ct.append("</Types>")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL}/officeDocument" Target="ppt/presentation.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                   '</Relationships>')
        z.writestr("docProps/core.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                   'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>' + _x(title) + '</dc:title></cp:coreProperties>')
        sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, n + 1))
        z.writestr("ppt/presentation.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation {NS}>'
                   '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                   f'<p:sldIdLst>{sld_ids}</p:sldIdLst>'
                   f'<p:sldSz cx="{EMU_W}" cy="{EMU_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>')
        rels = [f'<Relationship Id="rId1" Type="{REL}/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
        rels += [f'<Relationship Id="rId{i + 1}" Type="{REL}/slide" Target="slides/slide{i}.xml"/>' for i in range(1, n + 1)]
        rels.append(f'<Relationship Id="rId{n + 2}" Type="{REL}/theme" Target="theme/theme1.xml"/>')
        z.writestr("ppt/_rels/presentation.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(rels) + '</Relationships>')
        z.writestr("ppt/theme/theme1.xml", THEME)
        z.writestr("ppt/slideMasters/slideMaster1.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster {NS}>{EMPTY_TREE}'
                   '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
                   'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                   '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                   f'<Relationship Id="rId2" Type="{REL}/theme" Target="../theme/theme1.xml"/></Relationships>')
        z.writestr("ppt/slideLayouts/slideLayout1.xml",
                   f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout {NS} type="blank">'
                   + LAYOUT_TREE +
                   '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
        for i, img in enumerate(images, 1):
            z.write(img, f"ppt/media/image{i}.png")
            z.writestr(f"ppt/slides/slide{i}.xml",
                       f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld {NS}><p:cSld><p:spTree>'
                       '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
                       f'<p:pic><p:nvPicPr><p:cNvPr id="2" name="Slide {i}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                       '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                       f'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{EMU_W}" cy="{EMU_H}"/></a:xfrm>'
                       '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                       '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
            z.writestr(f"ppt/slides/_rels/slide{i}.xml.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       f'<Relationship Id="rId1" Type="{REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                       f'<Relationship Id="rId2" Type="{REL}/image" Target="../media/image{i}.png"/></Relationships>')


def main():
    path = pick_file()
    if not path or not os.path.isfile(path):
        print("لم يتم اختيار ملف.")
        return
    base_dir = os.path.dirname(os.path.abspath(path))
    home = os.path.expanduser("~")
    SEARCH_DIRS.extend([base_dir] + [os.path.join(home, d) for d in
                       ("Desktop", "Downloads", "Documents", "Pictures")])
    if "Content.Outlook" in path or "INetCache" in path:
        print("⚠️ اخترتِ نسخة مفتوحة من الإيميل. اختاري النسخة المحفوظة على جهازك.")

    # ---------- 1) ملف HTML مستقل ----------
    print("\n[1/2] دمج الصور داخل ملف الـ HTML ...")
    with open(path, encoding="utf-8", errors="ignore") as f:
        html = f.read()
    result = process(html, base_dir)
    left = leftovers(result)
    name, ext = os.path.splitext(path)
    out_html = f"{name}_جاهز{ext}"
    with open(out_html, "w", encoding="utf-8") as f:
        f.write(result)
    size_mb = os.path.getsize(out_html) / (1024 * 1024)
    print(f"✅ {os.path.basename(out_html)}  ({size_mb:.1f} MB) — دُمج {len(set(found))} ملف")
    if left:
        print("❌ صور ما زالت خارج الملف:")
        for m in left[:30]:
            print("   -", m)

    # ---------- 2) PowerPoint ----------
    print("\n[2/2] تحويل العرض إلى PowerPoint ...")
    try:
        ans = input("كم عدد الشرائح؟ (اضغطي Enter للتحديد التلقائي): ").strip()
    except EOFError:
        ans = ""
    n = int(ans) if ans.isdigit() else 0
    slides = capture_slides(out_html, n)
    if not slides:
        print("❌ لم أستطع تصوير الشرائح.")
    else:
        out_pptx = f"{name}.pptx"
        build_pptx(slides, out_pptx, os.path.basename(name))
        print(f"✅ {os.path.basename(out_pptx)} — {len(slides)} شريحة")
        if len(slides) == 1 and not n:
            print("⚠️ طلعت شريحة واحدة فقط. أعيدي التشغيل واكتبي عدد الشرائح بنفسك.")
        shutil.rmtree(os.path.dirname(slides[0]), ignore_errors=True)

    try:
        input("\nاضغطي Enter للإغلاق...")
    except EOFError:
        pass


if __name__ == "__main__":
    main()
