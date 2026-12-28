from pathlib import Path
import io, sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from app import app

client = TestClient(app)
SAMPLES = sorted((Path(__file__).resolve().parents[1] / "sample_pdfs").glob("*.pdf"))


def _upload(paths, extra=()):
    files = [("files", (p.name, p.read_bytes(), "application/pdf")) for p in paths] + list(extra)
    return client.post("/api/convert", files=files)


def test_index_page():
    r = client.get("/")
    assert r.status_code == 200 and "請求書PDF" in r.text


def test_convert_samples_finds_three_issues():
    r = _upload(SAMPLES)
    assert r.status_code == 200
    d = r.json()
    assert len(d["rows"]) == 6
    reasons = " ".join(i["理由"] for i in d["issues"])
    assert "合計が合わない" in reasons and "重複" in reasons and "請求日が読み取れない" in reasons
    assert len(d["issues"]) == 3


def test_download_excel_has_three_sheets():
    rid = _upload(SAMPLES).json()["id"]
    r = client.get(f"/api/download/{rid}")
    assert r.status_code == 200
    wb = load_workbook(io.BytesIO(r.content))
    assert wb.sheetnames == ["一覧", "請求元別", "要確認"]
    assert wb["一覧"].max_row >= 7 and wb["要確認"].max_row == 4


def test_non_pdf_is_reported_not_crashing():
    r = _upload(SAMPLES[:1], extra=[("files", ("memo.pdf", b"hello", "application/pdf"))])
    d = r.json()
    assert len(d["rows"]) == 1 and d["errors"][0]["理由"] == "PDFではありません"


def test_unknown_download_id():
    assert client.get("/api/download/nope").status_code == 404
