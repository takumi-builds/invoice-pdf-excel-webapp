"""請求書PDFから項目を読み取り、チェックしてExcelにまとめる処理（Webアプリとコマンドの共通部分）"""
import io
import re

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

FIELDS = {
    "請求書番号": r"請求書番号[:：]\s*(\S+)",
    "請求日": r"請求日[:：]\s*(\d{4}[/-]\d{1,2}[/-]\d{1,2})",
    "請求元": r"請求元[:：]\s*(.+)",
    "小計": r"小計\s*([\d,]+)",
    "消費税": r"消費税\S*\s*([\d,]+)",
    "合計": r"合計\s*([\d,]+)",
}
MONEY = ("小計", "消費税", "合計")


def read_pdf(data: bytes, name: str) -> dict:
    """PDFのバイト列から1件分の項目を読み取る"""
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        text = "\n".join(p.extract_text() or "" for p in pdf.pages)
    row = {"ファイル": name}
    for k, pat in FIELDS.items():
        m = re.search(pat, text)
        v = m.group(1).strip() if m else ""
        row[k] = int(v.replace(",", "")) if v and k in MONEY else v
    return row


def check(rows: list) -> list:
    """読み取り漏れ・合計の不一致・番号の重複を要確認として返す"""
    issues, seen = [], {}
    for i, r in enumerate(rows, start=1):
        for k in FIELDS:
            if r.get(k) in ("", None):
                issues.append({"行": i, "ファイル": r["ファイル"], "理由": f"{k}が読み取れない"})
        if all(isinstance(r.get(k), int) for k in MONEY) and r["小計"] + r["消費税"] != r["合計"]:
            issues.append({"行": i, "ファイル": r["ファイル"],
                           "理由": f"合計が合わない（小計+税={r['小計'] + r['消費税']:,}、記載={r['合計']:,}）"})
        no = r.get("請求書番号")
        if no:
            if no in seen:
                issues.append({"行": i, "ファイル": r["ファイル"], "理由": f"請求書番号が{seen[no]}行目と重複"})
            else:
                seen[no] = i
    return issues


def summarize(rows: list) -> list:
    """請求元ごとの件数と合計金額"""
    out = {}
    for r in rows:
        v = r.get("請求元") or "（不明）"
        o = out.setdefault(v, {"請求元": v, "件数": 0, "合計金額": 0})
        o["件数"] += 1
        o["合計金額"] += r["合計"] if isinstance(r.get("合計"), int) else 0
    return sorted(out.values(), key=lambda o: -o["合計金額"])


def build_excel(rows: list, issues: list) -> bytes:
    """一覧・請求元別・要確認の3シートのExcelを作ってバイト列で返す"""
    head = PatternFill("solid", fgColor="DDEBF7")
    warn = PatternFill("solid", fgColor="FCE4D6")
    wb = Workbook()
    ws = wb.active
    ws.title = "一覧"
    cols = ["ファイル"] + list(FIELDS)
    ws.append(["No"] + cols)
    bad = {it["行"] for it in issues}
    for i, r in enumerate(rows, start=1):
        ws.append([i] + [r.get(c, "") for c in cols])
        if i in bad:
            for c in ws[i + 1]:
                c.fill = warn
    n = len(rows) + 1
    ws.append([])
    ws.append(["", "合計", "", "", "", f"=SUM(F2:F{n})", f"=SUM(G2:G{n})", f"=SUM(H2:H{n})"])
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=8):
        for c in row:
            c.number_format = "#,##0"
    s = wb.create_sheet("請求元別")
    s.append(["請求元", "件数", "合計金額"])
    vendors = sorted({r["請求元"] for r in rows if r.get("請求元")})
    for j, v in enumerate(vendors, start=2):
        s.append([v, f"=COUNTIF(一覧!E:E,A{j})", f"=SUMIF(一覧!E:E,A{j},一覧!H:H)"])
        s.cell(j, 3).number_format = "#,##0"
    q = wb.create_sheet("要確認")
    q.append(["一覧の行No", "ファイル", "理由"])
    for it in issues:
        q.append([it["行"], it["ファイル"], it["理由"]])
    widths = {"一覧": [6, 18, 14, 12, 26, 12, 12, 12], "請求元別": [26, 8, 14], "要確認": [12, 18, 50]}
    for sh in wb:
        for c in sh[1]:
            c.font, c.fill = Font(bold=True), head
        sh.freeze_panes = "A2"
        for k, w in enumerate(widths[sh.title], start=1):
            sh.column_dimensions[chr(64 + k)].width = w
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
