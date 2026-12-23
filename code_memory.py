# -*- coding: utf-8 -*-
"""
BỘ NHỚ MÃ KỸ SƯ ĐÃ XÁC NHẬN (module độc lập).

Chỉ ghi khi kỹ sư tự chọn mã kho cho một dòng phiếu (nút "Áp dụng"). Lần sau gặp lại đúng tên đó → tự khớp.
Vẫn hỏi lại (CẦN_XÁC_NHẬN) khi: tên kho của mã đã đổi, khác loại / khác thông số, quy cách trên phiếu khác lần trước,
hoặc tên chỉ gần giống. Xóa là đánh dấu active=0 để lần đồng bộ sau không kéo mục đã xóa trở lại.
"""
import datetime
import re
import sqlite3
import unicodedata
from typing import Any, Dict, List, Optional

from name_index import _METAL, _PLASTIC, conflicts, tokens
from worker_language import canon

_DDL = """
CREATE TABLE IF NOT EXISTS confirmed_codes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_key TEXT UNIQUE,
    raw_name TEXT,
    spec TEXT,
    code TEXT,
    stock_name TEXT,
    source_doc TEXT,
    active INTEGER DEFAULT 1,
    confirmed_at TEXT
)
"""


def _norm(text: str) -> str:
    """Tên theo đúng thứ tự chữ và số, bỏ khác biệt hoa/thường, dấu cách, dấu câu, x/*, phi/Ø."""
    s = canon(unicodedata.normalize("NFC", str(text or "")))
    s = re.sub(r"\bfi\b|[øφ]", " phi ", s)
    s = re.sub(r"(?<=\d)\s*[*×]\s*(?=\d)", "x", s)
    return " ".join(re.findall(r"[^\W\d_]+|\d+(?:\.\d+)?", s))


def _plain(key: str) -> str:
    """Bỏ dấu tiếng Việt (AI hay đọc nhầm 'Bàn đưa' ↔ 'Bản đưa')."""
    s = unicodedata.normalize("NFD", key.replace("đ", "d"))
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def _numbers(text: str) -> set:
    return set(re.findall(r"\d+(?:\.\d+)?", _norm(text)))


def _part_numbers(text: str) -> set:
    """Số hiệu phụ tùng: dãy từ 5 chữ số trở lên (244111, 9/64S40011)."""
    return {n for n in re.findall(r"\d+", _norm(text)) if len(n) >= 5}


def item_key(raw_name: str, spec: str = "") -> str:
    """Tên trên phiếu; tên không có số thì kèm số và vật liệu ở quy cách ('Bạc đạn' + '6205')."""
    key = _norm(raw_name)
    if key and not _numbers(raw_name):
        extra = [t for t in _norm(spec).split() if t[0].isdigit() or t in _METAL | _PLASTIC]
        if extra:
            key += " | " + " ".join(extra)
    return key


def _connect(db_path) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute(_DDL)
    return conn


def save(db_path, raw_name: str, spec: str, code: str, stock_name: str, source_doc: str = "") -> bool:
    key = item_key(raw_name, spec)
    if not key or not str(code or "").strip():
        return False
    conn = _connect(db_path)
    try:
        with conn:
            conn.execute(
                "INSERT INTO confirmed_codes (item_key, raw_name, spec, code, stock_name, source_doc, active, confirmed_at) "
                "VALUES (?, ?, ?, ?, ?, ?, 1, ?) ON CONFLICT(item_key) DO UPDATE SET raw_name=excluded.raw_name, spec=excluded.spec, "
                "code=excluded.code, stock_name=excluded.stock_name, source_doc=excluded.source_doc, active=1, "
                "confirmed_at=excluded.confirmed_at",
                (key, str(raw_name).strip(), str(spec or "").strip(), str(code).strip(), str(stock_name).strip(), str(source_doc or ""),
                 datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    finally:
        conn.close()
    return True


def load(db_path) -> List[Dict[str, Any]]:
    conn = _connect(db_path)
    try:
        return [dict(r) for r in conn.execute("SELECT * FROM confirmed_codes WHERE active=1 ORDER BY confirmed_at DESC, id DESC")]
    finally:
        conn.close()


def forget(db_path, key: str) -> None:
    conn = _connect(db_path)
    try:
        with conn:
            conn.execute("UPDATE confirmed_codes SET active=0 WHERE item_key=?", (key,))
    finally:
        conn.close()


def _find(memory: List[Dict[str, Any]], raw_name: str, spec: str):
    """(mục nhớ, có phải đúng tên đó không)."""
    key = item_key(raw_name, spec)
    if not key:
        return None, False
    for m in memory:
        if m["item_key"] == key:
            return m, True
    parts = _part_numbers(raw_name)
    for m in memory:
        if _plain(m["item_key"]) == _plain(key):
            return m, bool(parts)  # có số hiệu phụ tùng thì sai dấu vẫn chắc là món đó
    for m in memory:
        if parts and parts == _part_numbers(m["raw_name"]):
            return m, False
    return None, False


def recall(candidates: List[Dict[str, Any]], raw_name: str, spec: str, memory: List[Dict[str, Any]], df_master,
           top_k: int = 5) -> List[Dict[str, Any]]:
    """Đưa mã kỹ sư đã xác nhận lên đầu danh sách ứng viên, kèm quyết định KHỚP hoặc CẦN_XÁC_NHẬN."""
    hit, exact = _find(memory, raw_name, spec)
    if not hit:
        return candidates
    rows = df_master[df_master["Mã hàng"].astype(str).str.strip() == hit["code"]]
    if rows.empty:
        return candidates
    row = rows.iloc[0]
    name = str(row["Tên hàng"]).strip()
    why: Optional[str] = None
    if not exact:
        why = f"tên gần giống '{hit['raw_name']}' đã xác nhận trước đây"
    elif _norm(name) != _norm(hit["stock_name"]):
        why = f"mã này trước đây tên là '{hit['stock_name']}'"
    else:
        old, new = (_numbers(s) - _numbers(raw_name) for s in (hit["spec"], spec))
        clash = conflicts(tokens(raw_name), dict(zip(("w", "n", "u"), tokens(name))))
        if old and new and not (old & new):
            why = f"quy cách khác lần xác nhận trước ({hit['spec']})"
        elif clash and clash.startswith("khác"):
            why = clash
    if why:
        verdict, note = "CẦN_XÁC_NHẬN", f"kỹ sư từng chọn {hit['code']} '{name}' nhưng {why}"
    else:
        verdict, note = "KHỚP", f"kỹ sư đã xác nhận ngày {str(hit['confirmed_at'])[:10]}"

    def num(col):
        try:
            v = float(row.get(col, 0) or 0)
            return v if v == v else 0.0
        except (TypeError, ValueError):
            return 0.0

    ton = num("Cuối kỳ SL")
    score = 99.0 if verdict == "KHỚP" else 84.0
    first = {"score": score, "pct_str": f"[{int(score)}%]", "ma": hit["code"], "ten": name, "dvt": str(row.get("ĐVT", "")), "ton": ton,
             "same_cat": True, "ly_do": note, "tier": "EXACT_MATCH" if verdict == "KHỚP" else "SIMILAR_MISMATCH",
             "don_gia_bq": round(num("Cuối kỳ GT") / ton, 0) if ton > 0 else 0.0, "price_diff_pct": None, "data_alerts": [],
             "reasons": [note], "verdict": (verdict, note)}
    return [first] + [c for c in candidates if c["ma"] != hit["code"]][: top_k - 1]
