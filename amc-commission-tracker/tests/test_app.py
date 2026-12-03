import io

import openpyxl
import pytest
from reportlab.pdfgen import canvas

from tests.conftest import h


def make_pdf(lines):
    buf = io.BytesIO()
    c = canvas.Canvas(buf)
    for i, line in enumerate(lines):
        c.drawString(40, 800 - 18 * i, line)
    c.save()
    return buf.getvalue()


class FakeExtractor:
    """Stands in for the Claude call so tests need no API key."""
    def __init__(self, payload=None, fail=False):
        self.payload, self.fail = payload, fail

    def extract(self, text, filename, categories, amc_names):
        if self.fail:
            raise RuntimeError("provider unavailable")
        assert "UTI Asset Management" in text
        assert any(c["code"] == "large_cap" for c in categories)
        return self.payload


LETTER = make_pdf(["UTI Asset Management Company Limited - Commission structure",
                   "Validity: 01-Jan-2027 to 31-Mar-2027, exclusive of GST",
                   "UTI Large Cap Fund 1.00", "UTI Mid Cap Fund 0.95", "UTI Liquid Fund 5 bps"])
PAYLOAD = {"amc_name": "UTI Mutual Fund", "period_from": "2027-01-01", "period_to": "2027-03-31",
           "gst_basis": "Exclusive of GST",
           "lines": [{"category": "large_cap", "scheme_name": "UTI Large Cap Fund", "rate": 1.00, "basis": "ex_gst"},
                     {"category": "mid_cap", "scheme_name": "UTI Mid Cap Fund", "rate": 0.95, "basis": "ex_gst"},
                     {"category": "liquid", "scheme_name": "UTI Liquid Fund", "rate": 5, "basis": "bps"},
                     {"category": "flexi_cap", "scheme_name": "UTI Flexi Cap Fund", "rate": 1.18, "basis": "incl_gst"},
                     {"category": None, "scheme_name": "UTI Mystery Fund", "rate": 0.70, "basis": "ex_gst"}]}


def test_front_end_and_auth(client):
    assert "AMC commission tracker" in client.get("/").text
    assert client.get("/api/health").json() == {"status": "ok"}
    assert client.get("/api/matrix", headers={"X-API-Key": "nope"}).status_code == 401
    assert client.get("/api/me", headers=h("viewer")).json()["role"] == "viewer"
    assert client.put("/api/rates/uti/large_cap", json={"rate": 1}, headers=h("viewer")).status_code == 403


def test_seeded_matrix(client):
    m = client.get("/api/matrix", params={"as_of": "2026-12-03"}, headers=h("viewer")).json()
    assert len(m["categories"]) == 33 and len(m["amcs"]) == 24
    assert m["cells"]["dsp"]["large_cap"]["rate"] == pytest.approx(0.80)
    assert m["cells"]["edelweiss"]["elss"]["rate"] == pytest.approx(1.19)
    status = {a["code"]: a["status"] for a in m["amcs"]}
    assert status["axis"] == "undated" and status["icici-prudential"] == "expired"


def test_scheduled_change(client):
    get = lambda d: client.get("/api/matrix", params={"as_of": d}, headers=h("viewer")).json()["cells"]["motilal-oswal"]["arbitrage"]["rate"]
    assert get("2026-12-31") == pytest.approx(0.90) and get("2027-01-01") == pytest.approx(0.50)
    r = client.put("/api/rates/motilal-oswal/arbitrage", json={"rate": 0.8, "valid_from": "2026-12-15"}, headers=h())
    assert r.status_code == 409                                   # cannot rewrite behind a scheduled version


def test_manual_versions(client):
    put = lambda rate: client.put("/api/rates/kotak/large_cap", headers=h(),
                                  json={"rate": rate, "valid_from": "2026-12-03", "note": "RM confirmed"}).json()["result"]
    assert put(0.70) == "created" and put(0.70) == "unchanged" and put(0.72) == "corrected"
    hist = client.get("/api/rates/history", params={"amc": "kotak", "category": "large_cap"}, headers=h("viewer")).json()
    assert [v["rate"] for v in hist] == pytest.approx([0.72, 0.67])
    assert hist[1]["valid_to"] == "2026-12-02"
    assert client.delete("/api/rates/helios/overnight", params={"effective": "2026-12-04"}, headers=h()).json()["result"] == "cleared"


def test_upload_review_apply(client, cms):
    cms.EXTRACTOR = FakeExtractor(PAYLOAD)
    try:
        r = client.post("/api/structures/upload", files={"file": ("uti.pdf", LETTER, "application/pdf")}, headers=h())
    finally:
        cms.EXTRACTOR = None
    assert r.status_code == 201, r.text
    s = r.json()
    assert s["amc"] == "uti" and s["status"] == "draft"
    L = {l["scheme_name"]: l for l in s["lines"]}
    assert L["UTI Liquid Fund"]["rate"] == pytest.approx(0.05)
    assert L["UTI Flexi Cap Fund"]["rate"] == pytest.approx(1.00) and L["UTI Flexi Cap Fund"]["warnings"]
    assert any("unknown category" in w for w in L["UTI Mystery Fund"]["warnings"])
    ids = [L[n]["id"] for n in ("UTI Large Cap Fund", "UTI Mid Cap Fund", "UTI Liquid Fund", "UTI Flexi Cap Fund", "UTI Mystery Fund")]
    r = client.post(f"/api/structures/{s['id']}/apply", headers=h(), json={
        "line_ids": ids, "edits": [{"id": L["UTI Mystery Fund"]["id"], "category": "value"}], "note": "Q4 letter"})
    assert r.status_code == 200, r.text
    out = r.json()
    assert out["effective_from"] == "2027-01-01" and out["applied"] == 3 and out["unchanged"] == 2      # mid cap and liquid already at these rates
    cells = lambda d: client.get("/api/matrix", params={"as_of": d}, headers=h("viewer")).json()["cells"]["uti"]
    assert cells("2027-01-15")["large_cap"]["rate"] == pytest.approx(1.00)
    assert cells("2026-12-03")["large_cap"]["rate"] == pytest.approx(0.95)          # future letter leaves today alone
    again = client.post("/api/structures/upload", files={"file": ("again.pdf", LETTER, "application/pdf")}, headers=h())
    assert again.status_code == 409


def test_failed_extraction_and_manual_lines(client, cms):
    cms.EXTRACTOR = FakeExtractor(fail=True)
    try:
        s = client.post("/api/structures/upload", data={"amc": "sbi"}, headers=h(),
                        files={"file": ("sbi.pdf", make_pdf(["UTI Asset Management placeholder letter text"] * 3), "application/pdf")}).json()
    finally:
        cms.EXTRACTOR = None
    assert "failed" in s["error"]
    s = client.post(f"/api/structures/{s['id']}/lines", headers=h(), json=[
        {"category": "large_cap", "rate": 0.80, "scheme_name": "SBI Large Cap Fund"},
        {"category": "large_cap", "rate": 0.82, "scheme_name": "duplicate"}]).json()
    ids = [l["id"] for l in s["lines"]]
    body = {"period_from": "2026-12-01", "period_to": "2026-12-31"}
    assert client.post(f"/api/structures/{s['id']}/apply", headers=h(), json={**body, "line_ids": ids}).status_code == 422
    assert client.post(f"/api/structures/{s['id']}/apply", headers=h(), json={**body, "line_ids": ids[:1]}).json()["applied"] == 1


def test_validation_rules(cms):
    classes = {"large_cap": "equity", "liquid": "debt"}
    assert float(cms.normalise("large_cap", "X", 56, "bps", "", classes, {})["rate"]) == pytest.approx(0.56)
    assert cms.normalise("large_cap", "X", 65, "ex_gst", "", classes, {})["warnings"]          # looks like bps
    assert cms.normalise("liquid", "X", 0.76, "ex_gst", "", classes, {})["warnings"]          # implausible liquid
    from decimal import Decimal
    big = cms.normalise("large_cap", "X", 0.67, "ex_gst", "", classes, {"large_cap": Decimal("1.10")})
    assert any(w.startswith("large change") for w in big["warnings"])


def test_alerts_and_exports(client):
    kinds = {a["kind"] for a in client.get("/api/alerts", headers=h("viewer")).json()}
    assert {"letter_expired", "no_letter", "scheduled_change"} <= kinds
    r = client.get("/api/export/matrix.xlsx", params={"as_of": "2026-12-03"}, headers=h("viewer"))
    ws = openpyxl.load_workbook(io.BytesIO(r.content))["Commission Matrix"]
    assert ws["B4"].value == "DSP" and ws["B6"].value == pytest.approx(0.80)
    tpl = openpyxl.Workbook()
    tpl.active["B5"] = "Large"
    buf = io.BytesIO()
    tpl.save(buf)
    r = client.post("/api/export/tracker", files={"template": ("tracker.xlsx", buf.getvalue())}, data={"as_of": "2026-12-03"}, headers=h("viewer"))
    ws = openpyxl.load_workbook(io.BytesIO(r.content)).active
    assert ws["AR5"].value == pytest.approx(0.80) and ws["B5"].value == "Large"


def test_admin_functions(client):
    key = client.post("/api/users", json={"name": "Ops", "role": "editor"}, headers=h("admin")).json()["api_key"]
    assert client.get("/api/me", headers={"X-API-Key": key}).json()["role"] == "editor"
    assert client.post("/api/amcs", json={"code": "bandhan", "name": "Bandhan"}, headers=h("admin")).status_code == 201
    assert client.post("/api/amcs", json={"code": "bandhan", "name": "Bandhan"}, headers=h("admin")).status_code == 409
    assert client.patch("/api/amcs/bandhan", json={"rm_name": "Asha"}, headers=h("admin")).json()["rm_name"] == "Asha"


def test_self_setup_on_start(cms):
    """What a host like Render relies on: start-up is repeatable and registers ADMIN_API_KEY once."""
    cms.init_db(seed=True, admin=None, email=None, quiet=True)          # second run: no error, no duplicates
    cms.ensure_admin_key("render-generated-key-0123456789", "Admin")
    cms.ensure_admin_key("render-generated-key-0123456789", "Admin")
    with cms.connect() as c:
        assert cms.q1(c, "SELECT count(*) AS n FROM app_user WHERE api_key_hash = %s",
                      cms.hash_key("render-generated-key-0123456789"))["n"] == 1
        assert cms.q1(c, "SELECT count(*) AS n FROM amc")["n"] >= 24
    with pytest.raises(RuntimeError):
        cms.ensure_admin_key("short")
