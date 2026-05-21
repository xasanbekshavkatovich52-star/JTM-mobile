# -*- coding: utf-8 -*-
"""Word, Excel, HTML eksport."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt

    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    from openpyxl import Workbook

    XLSX_OK = True
except ImportError:
    XLSX_OK = False


def _perc(c: int, total: int) -> str:
    return f"{(c / total * 100):.1f}%" if total > 0 else "0.0%"


def stats_rows(stats: dict) -> list[tuple[str, str, str]]:
    tc = stats["total_checked"]
    tl = stats["total_list"]
    pos = stats["c5"] + stats["c4"] + stats["c3"]
    return [
        ("Ro'yxat bo'yicha:", f"{tl} ta", ""),
        ("Jami tekshirildi:", f"{tc} ta", ""),
        ("A'lo (5):", f"{stats['c5']} ta", _perc(stats["c5"], tc)),
        ("Yaxshi (4):", f"{stats['c4']} ta", _perc(stats["c4"], tc)),
        ("Qoniqarli (3):", f"{stats['c3']} ta", _perc(stats["c3"], tc)),
        ("Qoniqarsiz (2):", f"{stats['c2']} ta", _perc(stats["c2"], tc)),
        ("Ijobiy baholar:", f"{pos} ta", _perc(pos, tc)),
        ("Topshirmaganlar:", f"{stats['not_sub']} ta", _perc(stats["not_sub"], tl)),
    ]


def export_word(path: Path, headers: list, rows: list, stats: dict) -> None:
    if not DOCX_OK:
        raise RuntimeError("python-docx o'rnatilmagan")
    doc = Document()
    section = doc.sections[0]
    section.orientation = 1
    section.page_width = Inches(11.69)
    section.page_height = Inches(8.27)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    title = doc.add_heading("Harbiy Xizmatchilarning Jismoniy Tayyorgarlik Natijalari", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
        table.rows[0].cells[i].paragraphs[0].runs[0].font.bold = True
        table.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(8)

    for row in rows:
        cells = table.add_row().cells
        for j, val in enumerate(row):
            if j < len(cells):
                cells[j].text = str(val)
                if cells[j].paragraphs[0].runs:
                    cells[j].paragraphs[0].runs[0].font.size = Pt(8)

    doc.add_paragraph("")
    doc.add_heading("YAKUNIY STATISTIKA", level=2)
    st = doc.add_table(rows=0, cols=3)
    st.style = "Table Grid"
    for a, b, c in stats_rows(stats):
        row = st.add_row().cells
        row[0].text = a
        row[1].text = b
        row[2].text = c
    doc.save(str(path))


def export_excel(path: Path, headers: list, rows: list, stats: dict) -> None:
    if not XLSX_OK:
        raise RuntimeError("openpyxl o'rnatilmagan")
    wb = Workbook()
    ws = wb.active
    ws.title = "Natijalar"
    ws.append(headers)
    for r in rows:
        ws.append([str(x).replace("\n", " ") for x in r])
    ws.append([])
    ws.append(["YAKUNIY STATISTIKA"])
    for a, b, c in stats_rows(stats):
        ws.append([a, b, c])
    wb.save(str(path))


def export_html(path: Path, headers: list, rows: list, stats: dict) -> str:
    h = """<html><head><meta charset="utf-8"><style>
    body{font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;margin:16px;}
    h2{color:#0d6efd;text-align:center;}
    table{width:100%;border-collapse:collapse;background:#fff;box-shadow:0 2px 8px #0001;}
    th,td{border:1px solid #dee2e6;padding:8px;text-align:center;font-size:12px;}
    th{background:#343a40;color:#fff;}
    tr.bad{background:#ffcccc;}
    </style></head><body>"""
    h += "<h2>Harbiy Xizmatchilarning Jismoniy Tayyorgarlik Natijalari</h2><table><tr>"
    for x in headers:
        h += f"<th>{x}</th>"
    h += "</tr>"
    baho_idx = None
    for i, hd in enumerate(headers):
        if hd == "Baho":
            baho_idx = i
    for row in rows:
        cls = ""
        if baho_idx is not None and baho_idx < len(row) and str(row[baho_idx]) == "2":
            cls = ' class="bad"'
        h += f"<tr{cls}>"
        for x in row:
            h += f"<td>{str(x).replace(chr(10), '<br>')}</td>"
        h += "</tr>"
    h += "</table><br><table style='max-width:520px'>"
    h += "<tr><th colspan='3'>YAKUNIY STATISTIKA</th></tr>"
    for a, b, c in stats_rows(stats):
        h += f"<tr><td><b>{a}</b></td><td>{b}</td><td>{c}</td></tr>"
    h += "</table></body></html>"
    path.write_text(h, encoding="utf-8")
    return str(path)


def default_export_name(kind: str) -> str:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    ext = {"word": "docx", "excel": "xlsx", "html": "html"}[kind]
    return f"JTM_Natijalar_{ts}.{ext}"
