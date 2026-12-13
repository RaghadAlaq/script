# -*- coding: utf-8 -*-
"""
يدمج الصور (وملفات CSS و JS المحلية) داخل ملف HTML واحد
حتى يعمل الملف عند إرساله بالإيميل بدون مجلد الصور.

طريقة الاستخدام:
1) ضعي هذا الملف في أي مكان (مثلاً سطح المكتب).
2) شغّليه:  python embed_images.py
3) اختاري ملف الـ HTML الأصلي (الموجود بجانب الصور، وليس النسخة المفتوحة من الإيميل).
4) يُنشأ ملف جديد بجانبه باسم: <الاسم>_جاهز.html  — هذا الذي ترسلينه.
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


def resolve(path, base_dir):
    p = unquote(path.strip().split("?")[0].split("#")[0])
    if p.lower().startswith("file:///"):
        p = p[8:]
    elif p.lower().startswith("file://"):
        p = p[7:]
    full = p if os.path.isabs(p) else os.path.join(base_dir, p)
    full = os.path.normpath(full)
    return full if os.path.isfile(full) else None


def to_data_uri(path, base_dir):
    full = resolve(path, base_dir)
    if not full:
        missing.append(path)
        return None
    mime = mimetypes.guess_type(full)[0] or "application/octet-stream"
    with open(full, "rb") as f:
        data = base64.b64encode(f.read()).decode("ascii")
    found.append(path)
    return f"data:{mime};base64,{data}"


def embed_css_urls(css, base_dir):
    def repl(m):
        quote, url = m.group(1), m.group(2)
        if not is_local(url):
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
        if not is_local(val):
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
    return html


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


def main():
    path = pick_file()
    if not path or not os.path.isfile(path):
        print("لم يتم اختيار ملف.")
        return
    base_dir = os.path.dirname(os.path.abspath(path))
    with open(path, encoding="utf-8", errors="ignore") as f:
        html = f.read()

    result = process(html, base_dir)

    name, ext = os.path.splitext(path)
    out = f"{name}_جاهز{ext}"
    with open(out, "w", encoding="utf-8") as f:
        f.write(result)

    size_mb = os.path.getsize(out) / (1024 * 1024)
    print("\n✅ تم!")
    print(f"الملف الجديد: {out}")
    print(f"الحجم: {size_mb:.1f} MB")
    print(f"عدد الملفات التي دُمجت: {len(set(found))}")
    if missing:
        print("\n⚠️ ملفات لم أجدها (تأكدي أنها في نفس المجلد):")
        for m in sorted(set(missing)):
            print("  -", m)
    if size_mb > 20:
        print("\nتنبيه: الملف كبير، قد يرفضه الإيميل. صغّري حجم الصور ثم أعيدي التشغيل.")
    try:
        input("\nاضغطي Enter للإغلاق...")
    except EOFError:
        pass


if __name__ == "__main__":
    main()
