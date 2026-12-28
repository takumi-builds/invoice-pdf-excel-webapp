"""請求書PDF → Excel 一覧化 Webアプリ（FastAPI）

起動: uvicorn app:app --reload  → http://127.0.0.1:8000 を開く
- アップロードされたPDFはメモリ上で読むだけで、ディスクには保存しません
- 作ったExcelは30分だけメモリに置き、ダウンロード用のIDで取り出します
"""
import time
import uuid
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, Response

from invoice_reader import build_excel, check, read_pdf, summarize

MAX_FILES = 50
MAX_BYTES = 10 * 1024 * 1024  # 1ファイル10MBまで
KEEP_SECONDS = 30 * 60

app = FastAPI(title="請求書PDF → Excel 一覧化")
STATIC = Path(__file__).parent / "static"
_results: dict = {}  # id -> (作成時刻, xlsxのバイト列)


def _cleanup():
    now = time.time()
    for k in [k for k, (t, _) in _results.items() if now - t > KEEP_SECONDS]:
        _results.pop(k, None)


@app.get("/")
def index():
    return FileResponse(STATIC / "index.html")


@app.post("/api/convert")
async def convert(files: list[UploadFile] = File(...)):
    if not files:
        raise HTTPException(400, "PDFを選んでください")
    if len(files) > MAX_FILES:
        raise HTTPException(400, f"一度に読み込めるのは{MAX_FILES}件までです")
    rows, errors = [], []
    for f in files:
        data = await f.read()
        name = Path(f.filename or "file.pdf").name
        if len(data) > MAX_BYTES:
            errors.append({"ファイル": name, "理由": "10MBを超えています"})
            continue
        if not data.startswith(b"%PDF"):
            errors.append({"ファイル": name, "理由": "PDFではありません"})
            continue
        try:
            rows.append(read_pdf(data, name))
        except Exception:
            errors.append({"ファイル": name, "理由": "PDFを開けませんでした"})
    issues = check(rows)
    _cleanup()
    rid = uuid.uuid4().hex
    _results[rid] = (time.time(), build_excel(rows, issues))
    total = sum(r["合計"] for r in rows if isinstance(r.get("合計"), int))
    return {"id": rid, "rows": rows, "issues": issues, "errors": errors,
            "by_vendor": summarize(rows), "total": total}


@app.get("/api/download/{rid}")
def download(rid: str):
    _cleanup()
    item = _results.get(rid)
    if not item:
        raise HTTPException(404, "期限切れか、見つかりません。もう一度読み込んでください")
    name = quote("請求書一覧.xlsx")
    return Response(item[1], media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{name}"})
