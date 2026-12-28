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


def xlsx(rows=ROWS, head=HEAD):
    wb = openpyxl.Workbook()
    for r in [head, *rows]:
        wb.active.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def load(mp, **env):
    for k in ("VERCEL", "DATABASE_URL", "POSTGRES_URL", "APP_PASSWORD", "SECRET_KEY"):
        mp.delenv(k, raising=False)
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
        mod = load(monkeypatch, POSTGRES_URL=url, APP_PASSWORD=PW, SECRET_KEY="s" * 32)
        mod.meta.drop_all(mod.engine)
    else:
        mod = load(monkeypatch)
        mod.engine = create_engine(f"sqlite:///{tmp_path / 't.db'}")  # never touch the real data
    return mod


@pytest.fixture
def c(m):
    c = m.app.test_client()
    c.base = "https://localhost"
    if m.HOSTED:
        assert c.post("/api/login", json={"password": PW}, base_url=c.base).status_code == 200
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
    if not m.HOSTED:
        assert m.app.test_client().get("/api/tx", base_url="http://evil.example").status_code == 400
        return
    c, b = m.app.test_client(), "https://uang.example"
    calls = [("get", "/api/tx"), ("delete", "/api/tx"), ("post", "/api/import"), ("post", "/api/category")]
    assert all(getattr(c, k)(u, base_url=b).status_code == 401 for k, u in calls)
    assert [c.post("/api/login", json={"password": "salah"}, base_url=b).status_code for _ in range(11)] == [401] * 10 + [429]


def test_hosted_refuses_unsafe_config(monkeypatch):
    pg = "postgresql://x/y"
    for env in [{"VERCEL": "1"}, {"DATABASE_URL": pg}, {"DATABASE_URL": pg, "APP_PASSWORD": "pendek", "SECRET_KEY": "s" * 32},
                {"DATABASE_URL": "sqlite:///x.db", "APP_PASSWORD": PW, "SECRET_KEY": "s" * 32}]:
        with pytest.raises(RuntimeError):
            load(monkeypatch, **env)
