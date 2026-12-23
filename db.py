"""Moliyachi bot uchun ma'lumotlar bazasi.

DATABASE_URL berilsa — PostgreSQL (masalan, tekin Neon), aks holda lokal SQLite fayl.
"""
import os
import re
import sqlite3
import threading
from collections import defaultdict
from contextlib import contextmanager
from decimal import Decimal


def _find_db_url(raw: str) -> str:
    """Neon'dan nusxa olinganda "psql 'postgresql://...'" yoki "DATABASE_URL=..." bo'lib qolishi mumkin."""
    m = re.search(r"postgres(?:ql)?://[^\s'\"]+", raw or "")
    return m.group(0) if m else ""


DATABASE_URL = _find_db_url(os.getenv("DATABASE_URL", ""))
DB_PATH = os.getenv("DB_PATH", "moliya.db")
PG = DATABASE_URL.startswith(("postgres://", "postgresql://"))

if PG:
    import psycopg
    from psycopg.rows import dict_row


_pg_conn = None
_pg_lock = threading.RLock()


@contextmanager
def connect():
    if PG:
        global _pg_conn
        with _pg_lock:
            if _pg_conn is None or _pg_conn.closed:
                _pg_conn = psycopg.connect(DATABASE_URL, row_factory=dict_row)
            try:
                yield _pg_conn
                _pg_conn.commit()
            except Exception:
                try:
                    _pg_conn.rollback()
                except Exception:
                    _pg_conn = None
                raise
    else:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        finally:
            conn.close()


def _run(fn):
    try:
        with connect() as c:
            return fn(c)
    except Exception as e:
        if PG and isinstance(e, psycopg.OperationalError):
            global _pg_conn
            with _pg_lock:
                try:
                    if _pg_conn is not None:
                        _pg_conn.close()
                except Exception:
                    pass
                _pg_conn = None
            with connect() as c:
                return fn(c)
        raise


def _q(sql: str) -> str:
    """SQLite '?' belgilarini Postgres '%s' ga almashtiradi."""
    return sql.replace("?", "%s") if PG else sql


def _exec(sql: str, params=()):
    return _run(lambda c: c.execute(_q(sql), params).rowcount)


def _one(sql: str, params=()):
    return _run(lambda c: c.execute(_q(sql), params).fetchone())


def _all(sql: str, params=()):
    return _run(lambda c: c.execute(_q(sql), params).fetchall())


def init_db():
    id_col = "BIGSERIAL PRIMARY KEY" if PG else "INTEGER PRIMARY KEY AUTOINCREMENT"
    money = "NUMERIC" if PG else "REAL"
    statements = [
        """CREATE TABLE IF NOT EXISTS users (
            user_id      BIGINT PRIMARY KEY,
            name         TEXT,
            joined_at    TEXT NOT NULL,
            last_report  TEXT
        )""",
        f"""CREATE TABLE IF NOT EXISTS transactions (
            id          {id_col},
            user_id     BIGINT NOT NULL,
            type        TEXT NOT NULL CHECK (type IN ('kirim', 'chiqim')),
            amount      {money} NOT NULL CHECK (amount > 0),
            category    TEXT NOT NULL,
            note        TEXT,
            created_at  TEXT NOT NULL
        )""",
        "CREATE INDEX IF NOT EXISTS idx_tx_user_date ON transactions (user_id, created_at)",
        f"""CREATE TABLE IF NOT EXISTS asosiy_entries (
            id          {id_col},
            user_id     BIGINT NOT NULL,
            kind        TEXT NOT NULL CHECK (kind IN ('sana', 'ish')),
            value       TEXT NOT NULL,
            created_at  TEXT NOT NULL
        )""",
        "CREATE INDEX IF NOT EXISTS idx_asosiy_user ON asosiy_entries (user_id, id)",
        f"""CREATE TABLE IF NOT EXISTS yangi_ishlar (
            id                  {id_col},
            user_id             BIGINT NOT NULL,
            turi                TEXT NOT NULL DEFAULT 'Yangi ishdan tushum',
            mijoz_tel           TEXT NOT NULL,
            kelishilgan_summa   {money} NOT NULL,
            avans_summa         {money} NOT NULL,
            mijoz_qoldiq        {money} NOT NULL,
            mijoz_fio           TEXT NOT NULL,
            adres_arentir       TEXT NOT NULL,
            chizuvchi           TEXT NOT NULL,
            olchovchi           TEXT NOT NULL,
            olchovchi_summa     {money} NOT NULL,
            olchovchi_avans     {money} NOT NULL,
            olchovchi_astatka   {money} NOT NULL,
            ish_beruvchi        TEXT NOT NULL,
            created_at          TEXT NOT NULL
        )""",
        "CREATE INDEX IF NOT EXISTS idx_yangi_ish_user ON yangi_ishlar (user_id, id)",
    ]
    with connect() as c:
        for s in statements:
            c.execute(s)
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS turi TEXT NOT NULL DEFAULT 'Yangi ishdan tushum'")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "turi" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN turi TEXT NOT NULL DEFAULT 'Yangi ishdan tushum'")
        # last_reminder: muddat eslatmasi oxirgi yuborilgan kun (YYYY-MM-DD)
        if PG:
            c.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS last_reminder TEXT")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(users)").fetchall()}
            if "last_reminder" not in cols:
                c.execute("ALTER TABLE users ADD COLUMN last_reminder TEXT")
        # topshirildi: ish topshirilgan vaqt, bo'sh bo'lsa — hali topshirilmagan
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS topshirildi TEXT")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "topshirildi" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN topshirildi TEXT")
        # taksi_puli: shu ishga ketgan taksi xarajati
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS taksi_puli NUMERIC NOT NULL DEFAULT 0")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "taksi_puli" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN taksi_puli REAL NOT NULL DEFAULT 0")
        # tasdiq: ish tasdiqlash bilan olinganmi ('Ha' yoki '-')
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS tasdiq TEXT NOT NULL DEFAULT '-'")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "tasdiq" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN tasdiq TEXT NOT NULL DEFAULT '-'")
        # olindi: topasyomka puli olinganmi ('Ha' yoki '-')
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS olindi TEXT NOT NULL DEFAULT '-'")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "olindi" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN olindi TEXT NOT NULL DEFAULT '-'")
        # topshirish_sanasi: rejadagi topshirish kuni (YYYY-MM-DD), '-' — belgilanmagan
        if PG:
            c.execute("ALTER TABLE yangi_ishlar ADD COLUMN IF NOT EXISTS topshirish_sanasi TEXT NOT NULL DEFAULT '-'")
        else:
            cols = {r["name"] for r in c.execute("PRAGMA table_info(yangi_ishlar)").fetchall()}
            if "topshirish_sanasi" not in cols:
                c.execute("ALTER TABLE yangi_ishlar ADD COLUMN topshirish_sanasi TEXT NOT NULL DEFAULT '-'")


# ---------- Foydalanuvchilar ----------

def set_last_reminder(user_id: int, day: str):
    _exec("UPDATE users SET last_reminder = ? WHERE user_id = ?", (day, user_id))


def add_user(user_id: int, name: str, now: str):
    _exec(
        "INSERT INTO users (user_id, name, joined_at) VALUES (?, ?, ?) "
        "ON CONFLICT (user_id) DO NOTHING",
        (user_id, name, now),
    )


def get_user(user_id: int):
    return _one("SELECT * FROM users WHERE user_id = ?", (user_id,))


def all_users():
    return _all("SELECT user_id, last_report, last_reminder FROM users")


def set_last_report(user_id: int, month: str):
    _exec("UPDATE users SET last_report = ? WHERE user_id = ?", (month, user_id))


# ---------- Amallar ----------

def _to_dec(val) -> Decimal:
    if isinstance(val, Decimal):
        return val
    return Decimal(str(val)) if val is not None else Decimal(0)


def add_transaction(user_id, tx_type, amount, category, note, created_at) -> int:
    val = _to_dec(amount) if PG else str(_to_dec(amount))
    row = _one(
        "INSERT INTO transactions (user_id, type, amount, category, note, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?) RETURNING id",
        (user_id, tx_type, val, category, note, created_at),
    )
    return row["id"]


def delete_transaction(user_id: int, tx_id: int) -> bool:
    return _exec("DELETE FROM transactions WHERE id = ? AND user_id = ?", (tx_id, user_id)) > 0


def recent(user_id: int, limit: int = 10):
    rows = _all(
        "SELECT * FROM transactions WHERE user_id = ? "
        "ORDER BY created_at DESC, id DESC LIMIT ?",
        (user_id, limit),
    )
    return [{**dict(r), "amount": _to_dec(r["amount"])} for r in rows]


def balance(user_id: int):
    """Umumiy (barcha vaqt) kirim va chiqim."""
    rows = _all("SELECT type, amount FROM transactions WHERE user_id = ?", (user_id,))
    kirim = sum((_to_dec(r["amount"]) for r in rows if r["type"] == "kirim"), Decimal(0))
    chiqim = sum((_to_dec(r["amount"]) for r in rows if r["type"] == "chiqim"), Decimal(0))
    return kirim, chiqim


def month_by_category(user_id: int, month: str):
    """month: 'YYYY-MM'. Turi va kategoriyasi bo'yicha jamlanma."""
    rows = _all(
        "SELECT type, category, amount "
        "FROM transactions WHERE user_id = ? AND substr(created_at, 1, 7) = ?",
        (user_id, month),
    )
    agg = {}
    for r in rows:
        key = (r["type"], r["category"])
        if key not in agg:
            agg[key] = {"type": r["type"], "category": r["category"], "total": Decimal(0), "cnt": 0}
        agg[key]["total"] += _to_dec(r["amount"])
        agg[key]["cnt"] += 1
    return sorted(agg.values(), key=lambda x: x["total"], reverse=True)


def month_transactions(user_id: int, month: str):
    rows = _all(
        "SELECT * FROM transactions WHERE user_id = ? AND substr(created_at, 1, 7) = ? "
        "ORDER BY created_at",
        (user_id, month),
    )
    return [{**dict(r), "amount": _to_dec(r["amount"])} for r in rows]


def all_transactions(user_id: int):
    rows = _all(
        "SELECT * FROM transactions WHERE user_id = ? ORDER BY created_at, id",
        (user_id,),
    )
    return [{**dict(r), "amount": _to_dec(r["amount"])} for r in rows]


def range_transactions(user_id: int, start_date: str, end_date: str):
    """start_date, end_date: 'YYYY-MM-DD' (ikkalasi ham kiritiladi)."""
    rows = _all(
        "SELECT * FROM transactions "
        "WHERE user_id = ? AND substr(created_at, 1, 10) >= ? AND substr(created_at, 1, 10) <= ? "
        "ORDER BY created_at, id",
        (user_id, start_date, end_date),
    )
    return [{**dict(r), "amount": _to_dec(r["amount"])} for r in rows]


def monthly_archive(user_id: int):
    """Barcha oylar bo'yicha jamlanma: oy, kirim, chiqim."""
    rows = _all(
        "SELECT substr(created_at, 1, 7) AS month, type, amount "
        "FROM transactions WHERE user_id = ?",
        (user_id,),
    )
    agg = defaultdict(lambda: {"kirim": Decimal(0), "chiqim": Decimal(0)})
    for r in rows:
        agg[r["month"]][r["type"]] += _to_dec(r["amount"])
    return [
        {"month": m, "kirim": v["kirim"], "chiqim": v["chiqim"]}
        for m, v in sorted(agg.items(), reverse=True)
    ]


# ---------- Asosiy bo'limi ----------

def add_asosiy(user_id: int, kind: str, value: str, created_at: str) -> int:
    row = _one(
        "INSERT INTO asosiy_entries (user_id, kind, value, created_at) "
        "VALUES (?, ?, ?, ?) RETURNING id",
        (user_id, kind, value, created_at),
    )
    return row["id"]


def recent_asosiy(user_id: int, limit: int = 10):
    return _all(
        "SELECT * FROM asosiy_entries WHERE user_id = ? ORDER BY id DESC LIMIT ?",
        (user_id, limit),
    )


def all_asosiy(user_id: int):
    return _all(
        "SELECT * FROM asosiy_entries WHERE user_id = ? ORDER BY id",
        (user_id,),
    )


# ---------- Yangi ish bo'limi ----------

_YANGI_ISH_MONEY = (
    "kelishilgan_summa", "avans_summa", "mijoz_qoldiq",
    "olchovchi_summa", "olchovchi_avans", "olchovchi_astatka", "taksi_puli",
)


def _norm_yangi_ish(r):
    d = dict(r)
    for k in _YANGI_ISH_MONEY:
        d[k] = _to_dec(d[k])
    return d


def _db_num(v):
    d = _to_dec(v)
    return d if PG else str(d)


def add_yangi_ish(user_id: int, data: dict, created_at: str, turi: str = "Yangi ishdan tushum") -> int:
    row = _one(
        "INSERT INTO yangi_ishlar ("
        "user_id, turi, mijoz_tel, kelishilgan_summa, avans_summa, mijoz_qoldiq, "
        "mijoz_fio, adres_arentir, chizuvchi, olchovchi, "
        "olchovchi_summa, olchovchi_avans, olchovchi_astatka, ish_beruvchi, created_at, topshirish_sanasi, taksi_puli, tasdiq, olindi"
        ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id",
        (
            user_id,
            turi,
            data["mijoz_tel"],
            _db_num(data["kelishilgan_summa"]),
            _db_num(data["avans_summa"]),
            _db_num(data["mijoz_qoldiq"]),
            data["mijoz_fio"],
            data["adres_arentir"],
            data["chizuvchi"],
            data["olchovchi"],
            _db_num(data["olchovchi_summa"]),
            _db_num(data["olchovchi_avans"]),
            _db_num(data["olchovchi_astatka"]),
            data["ish_beruvchi"],
            created_at,
            data.get("topshirish_sanasi", "-"),
            _db_num(data.get("taksi_puli", "0")),
            data.get("tasdiq", "-"),
            data.get("olindi", "-"),
        ),
    )
    return row["id"]


def recent_yangi_ish(user_id: int, limit: int = 10, turi: str | None = None):
    if turi:
        rows = _all(
            "SELECT * FROM yangi_ishlar WHERE user_id = ? AND turi = ? ORDER BY id DESC LIMIT ?",
            (user_id, turi, limit),
        )
    else:
        rows = _all(
            "SELECT * FROM yangi_ishlar WHERE user_id = ? ORDER BY id DESC LIMIT ?",
            (user_id, limit),
        )
    return [_norm_yangi_ish(r) for r in rows]


def pending_yangi_ish(user_id: int):
    """Hali topshirilmagan ishlar: muddati yaqini birinchi, sanasizlari oxirida."""
    rows = _all(
        "SELECT * FROM yangi_ishlar WHERE user_id = ? AND topshirildi IS NULL "
        "ORDER BY CASE WHEN topshirish_sanasi = '-' THEN 1 ELSE 0 END, topshirish_sanasi, id",
        (user_id,),
    )
    return [_norm_yangi_ish(r) for r in rows]


def set_topshirish_sanasi(user_id: int, job_id: int, day: str) -> bool:
    return _exec(
        "UPDATE yangi_ishlar SET topshirish_sanasi = ? WHERE id = ? AND user_id = ?",
        (day, job_id, user_id),
    ) > 0


def mark_topshirildi(user_id: int, job_id: int, now: str) -> bool:
    return _exec(
        "UPDATE yangi_ishlar SET topshirildi = ? WHERE id = ? AND user_id = ? AND topshirildi IS NULL",
        (now, job_id, user_id),
    ) > 0


def delete_all_yangi_ish(user_id: int) -> int:
    """Shu foydalanuvchining barcha ish kartalari. Kirim-chiqimga tegmaydi."""
    return _exec("DELETE FROM yangi_ishlar WHERE user_id = ?", (user_id,))


def get_yangi_ish(user_id: int, job_id: int):
    row = _one("SELECT * FROM yangi_ishlar WHERE id = ? AND user_id = ?", (job_id, user_id))
    return _norm_yangi_ish(row) if row else None


def all_yangi_ish(user_id: int):
    rows = _all("SELECT * FROM yangi_ishlar WHERE user_id = ? ORDER BY id", (user_id,))
    return [_norm_yangi_ish(r) for r in rows]
