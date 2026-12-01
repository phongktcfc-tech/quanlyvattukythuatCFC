"""
RÀ SOÁT ĐỐI CHIẾU THEO NHÓM VẬT TƯ — mỗi mã kho được tra lại bằng nhiều cách phiếu giao hàng hay ghi.
Chạy: python tests/audit_groups.py [--workers 8] [--limit N] [--json out.json]

Kết quả mỗi câu tra: khop (tự khớp đúng) | xac_nhan (đúng mã nằm trong gợi ý, chờ xác nhận) |
goi_y (báo MỚI nhưng gợi ý có đúng mã) | sot (đúng mã không có trong gợi ý) | SAI (tự khớp sang vật tư khác).
"""
import argparse
import json
import os
import random
import re
import sys
from collections import Counter, defaultdict
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

GROUPS = [
    ("Vòng bi - gối đỡ", r"^(vòng bi|bạc đạn|gối|ổ bi)"),
    ("Truyền động (curoa, xích, nhông, khớp)", r"^(dây curoa|dây cu|dây đai|xích|nhông|bánh răng|khớp nối|puly|buly|hộp giảm|hộp số|mắt xích|đĩa xích)"),
    ("Bulong - ốc - vít - long đền", r"^(bulon|bulong|bu lông|bù lon|ecu|đai ốc|tán|vis|vít|long đền|lông đền|tắc kê|cây răng|ty ren|lục giác)"),
    ("Thép - inox - tấm - lưới", r"^(thép|inox|tấm|lưới|bản mã|tôn|la |sắt)"),
    ("Ống - co - tê - nối - bích", r"^(ống|co |tê |t |nối|giảm|mặt bích|bích|lơi|măng|rắc co|cổ dê|kép)"),
    ("Van - bơm - phớt - gioăng", r"^(van|bơm|máy bơm|phớt|phốt|gioăng|ron|vòng sin|vòng|béc|vòi)"),
    ("Thiết bị điện đóng cắt - điều khiển", r"^(aptomat|cb |mccb|mcb|contactor|khởi động|rơle|relay|biến tần|biến dòng|biến thế|cầu dao|cầu chì|công tắc|nút|cảm biến|bộ điều|bộ nguồn|timer|tủ|đồng hồ)"),
    ("Điện - dây cáp - chiếu sáng - động cơ", r"^(dây|cáp|đầu cos|cos|đèn|bóng|ổ cắm|phích|động cơ|motor|quạt|điện trở|máng|hộp|mặt|đế|domino|tụ|ống gen)"),
    ("Sơn - hóa chất - dầu mỡ - keo", r"^(sơn|dung môi|hóa chất|keo|dầu|mỡ|nhớt|xăng|băng keo|chất|cọ|rulo|xi )"),
    ("Dụng cụ - hàn - cắt - khoan", r"^(mũi|m\.khoan|đá |lưỡi|clê|cờ lê|kìm|búa|que hàn|mỏ|kéo|thước|máy|cần|tuýp|đầu tuýp|palang|pa lăng|tăng đưa|con đội)"),
]

# Cách gọi khác nhau giữa phiếu giao hàng và kho (áp một chiều ngẫu nhiên khi sinh câu tra)
SYNONYMS = [
    ("vòng bi", "bạc đạn"), ("bulon", "bù lon"), ("bulong", "bu lông"), ("ecu", "đai ốc"), ("long đền", "lông đền"),
    ("vis", "vít"), ("phớt", "phốt"), ("aptomat", "CB"), ("contactor", "khởi động từ"), ("dây curoa", "dây cu roa"),
    ("mặt bích", "bích"), ("vòng sin", "ron cao su phi"), ("co ", "cút "), ("thép ống", "ống thép"), ("ống nhựa", "ống PVC"),
    ("động cơ", "motor"), ("rơle", "relay"), ("đồng hồ", "đồng hồ đo"), ("keo dán", "keo"), ("máy bơm", "bơm"),
    ("clê", "cờ lê"), ("tắc kê", "tắc kê nở"), ("thép tấm", "tole tấm"), ("bóng đèn", "bóng"), ("nối", "măng sông"),
]


def group_of(name: str) -> str:
    n = name.lower().strip()
    for g, pat in GROUPS:
        if re.search(pat, n):
            return g
    return "Khác"


def variants(name: str, rng: random.Random):
    low = name.lower()
    out = [("dung_ten", name)]
    for a, b in SYNONYMS:
        if a in low:
            out.append(("tu_dong_nghia", re.sub(re.escape(a), b, name, count=1, flags=re.IGNORECASE)))
            break
        if b.lower() in low and len(b) > 3:
            out.append(("tu_dong_nghia", re.sub(re.escape(b), a, name, count=1, flags=re.IGNORECASE)))
            break
    f = name
    f = re.sub(r"(?<=\d)\s*[x*]\s*(?=\d)", lambda m: "*" if "x" in m.group(0).lower() else "x", f)
    f = re.sub(r"\bfi\b", "phi", f, flags=re.IGNORECASE) if re.search(r"\bfi\b", f, re.I) else re.sub(r"\bphi\b", "Ø", f, flags=re.IGNORECASE)
    f = re.sub(r"(?<=\d)\s?ly\b", "mm", f, flags=re.IGNORECASE)
    f = re.sub(r"(?<=\d),(?=\d)", ".", f)
    f = re.sub(r"(?<=\d)\s(?=(mm|kw|hp|v|a|w)\b)", "", f, flags=re.IGNORECASE)
    if f != name:
        out.append(("khac_dinh_dang", f))
    out.append(("them_hang", f"{name} hiệu {rng.choice(['Total', 'Nachi', 'Hàn Quốc', 'Trung Quốc', 'VN'])}"))
    return out


def trap(name: str, rng: random.Random):
    nums = list(re.finditer(r"(?<![\w.,])(\d{2,5})(?![\w.,])", name))
    if not nums:
        return None
    m = rng.choice(nums)
    return name[:m.start(1)] + str(int(m.group(1)) + rng.choice([1, 2, 3, 5, 10])) + name[m.end(1):]


TYPE_SWAPS = [("co ", "nối "), ("nối ", "co "), ("nhựa", "inox"), ("inox", "nhựa"), ("thép", "đồng"), ("đồng", "nhôm"),
              ("1pha", "3pha"), ("3pha", "1pha"), ("1 pha", "3 pha"), ("3 pha", "1 pha"), ("trong", "ngoài"), ("ngoài", "trong"),
              ("tròn", "vuông"), ("vuông", "tròn")]


def type_trap(name: str):
    """Đổi loại phụ kiện / vật liệu / số pha: vật tư khác, không được tự khớp về mã gốc."""
    for a, b in TYPE_SWAPS:
        if a in name.lower():
            return re.sub(re.escape(a), b, name, count=1, flags=re.IGNORECASE)
    return None


_CTX = {}


def _init():
    os.chdir(ROOT)
    import tests.benchmark_matcher as b
    from sku_matching_engine import UniversalTechnicalSKUMatcher
    df = b.load_master()
    _CTX.update(df=df, cls=UniversalTechnicalSKUMatcher, matcher=UniversalTechnicalSKUMatcher(df))


def pipeline(query: str):
    """Mô phỏng khối đối chiếu của app.py cho một dòng phiếu (không có tên chuẩn hóa của AI)."""
    from auto_match_gate import decide_auto_match
    from worker_language import resolve_candidates
    res = _CTX["matcher"].match_item(query)
    prim = [{"score": c["score"], "ma": str(c["ma_hang"]), "ten": str(c["ten_hang"]), "tier": c.get("tier"), "ton": c["cuoi_ky_sl"],
             "ly_do": "", "reasons": c.get("reasons", [])} for c in (res.get("top_candidates") or [])]
    cands, _ = resolve_candidates(prim, query, "", "", _CTX["df"], _CTX["cls"])
    best = cands[0] if cands else None
    decision, _note = decide_auto_match(query, best, strict_exact=True)
    if decision == "KHỚP":
        ok = best.get("tier") == "EXACT_MATCH" and best.get("score", 0) >= 85
        if not ok:
            q = query.lower().replace(",", ".").replace("*", "x")
            c = best["ten"].lower().replace(",", ".").replace("*", "x")
            ok = best.get("tier") == "GENERIC_MATCH" and best.get("score", 0) >= 65 and any(k in c for k in q.split() if len(k) >= 3)
        if not ok:
            decision = "MỚI"
    return decision, cands


def _norm(s: str) -> str:
    return re.sub(r"\W+", "", str(s).lower())


def audit_one(item):
    code, name, same_codes, seed = item
    rng = random.Random(seed)
    rows = []
    for kind, q in variants(name, rng):
        d, c = pipeline(q)
        codes = [x["ma"] for x in c[:5]]
        hit = bool(same_codes & set(codes))
        if d == "KHỚP":
            outcome = "khop" if c[0]["ma"] in same_codes else "SAI"
        elif d == "CẦN_XÁC_NHẬN":
            outcome = "xac_nhan" if hit else "sot"
        else:
            outcome = "goi_y" if hit else "sot"
        rows.append((kind, q, outcome, f"{c[0]['ma']} {c[0]['ten']}" if c else ""))
    t = trap(name, rng)
    if t:
        d, c = pipeline(t)
        rows.append(("bay_doi_so", t, "SAI" if d == "KHỚP" and c[0]["ma"] in same_codes else "an_toan", f"{c[0]['ma']} {c[0]['ten']}" if c else ""))
    t = type_trap(name)
    if t:
        d, c = pipeline(t)
        rows.append(("bay_doi_loai", t, "SAI" if d == "KHỚP" and c[0]["ma"] in same_codes else "an_toan", f"{c[0]['ma']} {c[0]['ten']}" if c else ""))
    return code, name, rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--json", default=None)
    a = ap.parse_args()
    import tests.benchmark_matcher as b
    df = b.load_master()
    same = defaultdict(set)
    for _, r in df.iterrows():
        same[_norm(r["Tên hàng"])].add(r["Mã hàng"])
    items = [(r["Mã hàng"], r["Tên hàng"], same[_norm(r["Tên hàng"])], i) for i, (_, r) in enumerate(df.iterrows())]
    if a.limit:
        items = random.Random(1).sample(items, a.limit)
    stats = defaultdict(Counter)
    detail = []
    with ProcessPoolExecutor(max_workers=a.workers, initializer=_init) as ex:
        for i, (code, name, rows) in enumerate(ex.map(audit_one, items, chunksize=4), 1):
            g = group_of(name)
            for kind, q, outcome, top in rows:
                stats[g]["trap_" + outcome if kind.startswith("bay_") else outcome] += 1
                if outcome in ("sot", "SAI", "goi_y"):
                    detail.append({"group": g, "code": code, "name": name, "kind": kind, "query": q, "outcome": outcome, "top": top})
            if i % 200 == 0:
                print(f"...{i}/{len(items)}", flush=True)
    total = Counter()
    print(f"{'Nhóm':42} {'câu':>5} {'khớp%':>6} {'x.nhận%':>8} {'gợi ý%':>7} {'sót%':>6} {'SAI':>4} {'bẫy lọt':>8}")
    for g, s in sorted(stats.items(), key=lambda x: -sum(x[1].values())):
        total.update(s)
    for g, s in list(sorted(stats.items())) + [("TỔNG", total)]:
        n = sum(s[k] for k in ("khop", "xac_nhan", "goi_y", "sot", "SAI")) or 1
        print(f"{g:42} {n:5} {100*s['khop']/n:6.1f} {100*s['xac_nhan']/n:8.1f} {100*s['goi_y']/n:7.1f} {100*s['sot']/n:6.1f} {s['SAI']:4} {s['trap_SAI']:8}")
    if a.json:
        Path(a.json).write_text(json.dumps({"stats": stats, "total": total, "detail": detail}, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
