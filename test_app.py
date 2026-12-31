"""Run: pytest -q   (Postgres too: TEST_DATABASE_URL=postgresql://... pytest -q)"""
import importlib
import io
import os
from datetime import datetime

import openpyxl
import pytest

HEAD = ["Period", "Accounts", "Category", "Subcategory", "Note", "IDR", "Income/Expense", "Tag", "Description", "Amount", "Currency", "Accounts"]
D = datetime(2026, 11, 30, 13, 50)
ROWS = [[D, "BCA", "☕️Coffe", None, "kopi go", 8000, "Exp."],
        [D, "BCA", "☕️Coffe", None, "kopi go", 8000, "Exp."],  # identical twin, must survive
        [datetime(2026, 11, 1), "BNI", "Salary", None, "gaji", 10000, "Income"],
        [datetime(2026, 11, 1), "BCA", "Cash", None, "tarik", 500, "Transfer-Out"],
        ["rusak", "BCA", "Food", None, "x", 1, "Exp."]]
PW = "kata-sandi-panjang"
USERS = f"ana:{PW},budi:{PW}-2"


def xlsx(rows=ROWS, head=HEAD):
    wb = openpyxl.Workbook()
    for r in [head, *rows]:
        wb.active.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def load(mp, **env):
    for k in ("VERCEL", "DATABASE_URL", "POSTGRES_URL", "APP_USERS", "SECRET_KEY"):
        mp.setenv(k, "")  # empty, not deleted: app.py must not fill them from a local .env
    for k, v in env.items():
        mp.setenv(k, v)
    import app
    return importlib.reload(app)


@pytest.fixture(params=["sqlite", "postgres"])
def m(request, monkeypatch, tmp_path):
    from sqlalchemy import create_engine
    if request.param == "postgres":
        url = os.environ.get("TEST_DATABASE_URL")
        if not url:
            pytest.skip("TEST_DATABASE_URL not set")
        mod = load(monkeypatch, POSTGRES_URL=url, APP_USERS=USERS, SECRET_KEY="s" * 32)
        mod.meta.drop_all(mod.engine)
    else:
        mod = load(monkeypatch)
        mod.engine = create_engine(f"sqlite:///{tmp_path / 't.db'}")  # never touch the real data
    return mod


@pytest.fixture
def c(m):
    c = m.app.test_client()
    c.base = "https://localhost"
    if m.LOGIN:
        assert c.post("/api/login", json={"username": "Ana", "password": PW}, base_url=c.base).status_code == 200
    return c


def send(c, data=None, **form):
    return c.post("/api/import", data={"file": (io.BytesIO(data or xlsx()), "a.xlsx"), **form}, base_url=c.base)


def rows(c):
    return c.get("/api/tx", base_url=c.base).get_json()["tx"]


def test_import_and_reimport(c):
    r = send(c)
    assert r.status_code == 200 and r.get_json() == {"count": 4, "skipped": 1, "last": "2026-11-30"}
    tx = rows(c)
    assert sum(t["v"] for t in tx if t["k"] == "x") == 16000
    assert {t["c"] for t in tx} == {"Kopi", "Gaji", "Transfer"}
    # A correction survives re-import, and nothing doubles.
    kopi = [t["id"] for t in tx if t["c"] == "Kopi"]
    assert c.post("/api/category", json={"ids": kopi[:1], "category": "Makan"}, base_url=c.base).get_json()["count"] == 1
    r = send(c)
    assert r.status_code == 409 and r.get_json()["replace"] == 4
    assert send(c, replace="1").status_code == 200
    assert sorted(t["c"] for t in rows(c)) == ["Gaji", "Kopi", "Makan", "Transfer"]
    # Another month leaves November alone.
    assert send(c, xlsx([[datetime(2026, 10, 5), "BCA", "Food", None, "padang", 20000, "Exp."]])).status_code == 200
    assert len(rows(c)) == 5
    assert c.delete("/api/tx", base_url=c.base).status_code == 200 and rows(c) == []


def test_bad_input(c):
    for data, word in [(b"bukan excel", "Excel"), (xlsx(head=["A"]), "Kolom"), (xlsx([]), "Tidak ada")]:
        r = send(c, data)
        assert r.status_code == 400 and word in r.get_json()["error"]
    assert c.post("/api/category", json={"ids": "x"}, base_url=c.base).status_code == 400
    assert send(c, b"x" * (5 << 20)).status_code == 413
    assert rows(c) == []


def test_login(m):
    if not m.LOGIN:
        assert m.app.test_client().get("/api/tx", base_url="http://evil.example").status_code == 400
        return
    c, b = m.app.test_client(), "https://uang.example"
    calls = [("get", "/api/tx"), ("delete", "/api/tx"), ("post", "/api/import"), ("post", "/api/category")]
    assert all(getattr(c, k)(u, base_url=b).status_code == 401 for k, u in calls)
    assert c.post("/api/login", json={"username": "budi", "password": PW}, base_url=b).status_code == 401
    assert c.post("/api/login", json={"username": "x", "password": PW}, base_url=b).status_code == 401
    assert [c.post("/api/login", json={"username": "ana", "password": "salah"}, base_url=b).status_code for _ in range(9)] == [401] * 8 + [429]


def test_hosted_refuses_unsafe_config(monkeypatch):
    pg = "postgresql://x/y"
    for env in [{"VERCEL": "1"}, {"DATABASE_URL": pg}, {"DATABASE_URL": pg, "APP_USERS": "ana:pendek", "SECRET_KEY": "s" * 32},
                {"DATABASE_URL": "sqlite:///x.db", "APP_USERS": USERS, "SECRET_KEY": "s" * 32},
                {"APP_USERS": USERS}]:
        with pytest.raises(RuntimeError):
            load(monkeypatch, **env)


def test_accounts_see_only_own_data(monkeypatch, tmp_path):
    from sqlalchemy import create_engine
    m = load(monkeypatch, APP_USERS=USERS, SECRET_KEY="s" * 32)  # local login, SQLite
    m.engine = create_engine(f"sqlite:///{tmp_path / 't.db'}")
    ana, budi = m.app.test_client(), m.app.test_client()
    for c, name, pw in [(ana, "ana", PW), (budi, "budi", PW + "-2")]:
        c.base = "http://localhost"
        assert c.post("/api/login", json={"username": name, "password": pw}, base_url=c.base).status_code == 200
    assert send(ana).status_code == 200
    assert rows(budi) == [] and send(budi).status_code == 200  # same file, no clash, no 409
    kopi = [t["id"] for t in rows(budi) if t["c"] == "Kopi"]
    budi.post("/api/category", json={"ids": kopi, "category": "Makan"}, base_url=budi.base)
    assert "Makan" not in {t["c"] for t in rows(ana)}
    budi.delete("/api/tx", base_url=budi.base)
    assert len(rows(ana)) == 4 and rows(budi) == []


def test_manual_entry(c):
    ok = dict(day="2026-11-30", kind="x", amount=15000, category="Makan", account="BCA", note="nasi")
    for bad in [dict(ok, amount=0), dict(ok, amount="15000"), dict(ok, kind="t"), dict(ok, day="besok"), dict(ok, account="")]:
        assert c.post("/api/tx", json=bad, base_url=c.base).status_code == 400
    mid = c.post("/api/tx", json=ok, base_url=c.base).get_json()["id"]
    assert send(c, replace="1").status_code == 200  # import over the same day keeps the manual entry
    assert sum(t["v"] for t in rows(c) if t["k"] == "x") == 16000 + 15000
    assert c.delete(f"/api/tx/{mid}", base_url=c.base).status_code == 200
    assert c.delete(f"/api/tx/{mid}", base_url=c.base).status_code == 404 and len(rows(c)) == 4


def test_edit_and_delete_survive_reimport(c):
    send(c)
    tx = rows(c)
    gaji = next(t["id"] for t in tx if t["c"] == "Gaji")
    kopi = next(t["id"] for t in tx if t["c"] == "Kopi")
    edit = dict(day="2026-11-02", kind="i", amount=12000, category="Bonus", account="BNI", note="gaji+")
    assert c.put(f"/api/tx/{gaji}", json=dict(edit, amount=-1), base_url=c.base).status_code == 400
    assert c.put(f"/api/tx/{gaji}", json=edit, base_url=c.base).status_code == 200
    assert c.delete(f"/api/tx/{kopi}", base_url=c.base).status_code == 200
    assert c.put(f"/api/tx/{kopi}", json=edit, base_url=c.base).status_code == 404
    assert send(c, replace="1").status_code == 200  # neither the old Gaji nor the deleted Kopi comes back
    after = sorted((t["c"], t["v"]) for t in rows(c))
    assert after == [("Bonus", 12000), ("Kopi", 8000), ("Transfer", 500)]


def test_manual_id_still_encoded_in_path(c):
    """Vercel's Python runtime passes PATH_INFO without percent-decoding, so "m:" arrives as "m%3A"."""
    tx = dict(day="2026-11-30", kind="x", amount=15000, category="Makan", account="BCA", note="nasi")
    raw = lambda i: dict(base_url=c.base, environ_overrides={"PATH_INFO": "/api/tx/" + i.replace(":", "%3A")})
    mid = c.post("/api/tx", json=tx, base_url=c.base).get_json()["id"]
    r = c.put("/api/tx/x", json=dict(tx, amount=20000), **raw(mid))
    assert r.status_code == 200 and [t["v"] for t in rows(c)] == [20000]
    assert c.delete("/api/tx/x", **raw(r.get_json()["id"])).status_code == 200 and rows(c) == []
