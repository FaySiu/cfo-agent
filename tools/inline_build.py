# -*- coding: utf-8 -*-
"""
把 cfo-agent 打包成单个自包含 HTML 文件，用于 GitHub Pages 网页直接上传。
所有 vendor 库与 finance.js 分析引擎全部内联，避免文件夹上传遗漏。
"""
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "index.html")
OUT = os.path.join(ROOT, "_publish", "index.html")

def read_text(path):
    with open(path, "r", encoding="utf-8") as f:
        return f.read()

def inline_script(html, src_path, rel):
    abs_path = os.path.join(ROOT, rel)
    js = read_text(abs_path)
    # 移除行尾空白，避免 HTML 解析意外
    js = js.rstrip()
    placeholder = f'<script src="{src_path}"></script>'
    replacement = f'<script>\n{js}\n</script>'
    if placeholder not in html:
        raise ValueError(f"未找到占位符: {placeholder}")
    return html.replace(placeholder, replacement, 1)

html = read_text(SRC)

# 按原顺序内联：Chart → SheetJS → PDF.js → finance.js
html = inline_script(html, "js/vendor/Chart.min.js", "js/vendor/Chart.min.js")
html = inline_script(html, "js/vendor/xlsx.full.min.js", "js/vendor/xlsx.full.min.js")
html = inline_script(html, "js/vendor/pdf.min.js", "js/vendor/pdf.min.js")
html = inline_script(html, "js/finance.js", "js/finance.js")

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)

size_kb = os.path.getsize(OUT) / 1024
print(f"已生成自包含文件: {OUT}")
print(f"大小: {size_kb:.1f} KB")
print("提示：把这个 _publish/index.html 单独上传到 GitHub Pages 即可，无需再传 js/ 和 data/ 文件夹。")
