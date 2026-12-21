# -*- coding: utf-8 -*-
"""
CHỈ MỤC TÊN KHO DÙNG CHUNG CHO MỌI NHÓM VẬT TƯ (module độc lập, không sửa sku_matching_engine).

Ba việc:
  1. Đúng cùng một vật tư viết khác đi (từ đồng nghĩa, x/*, phi/Ø, ly/mm, thêm hãng/xuất xứ) → KHỚP.
  2. Chặn tự khớp sang vật tư khác: lệch số, lệch loại phụ kiện (co/nối/tê), vật liệu, số pha...
  3. Luôn gợi ý mã gần nhất trong kho, xếp theo độ giống.
"""
import math
import re
import unicodedata
from collections import Counter
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

# Cách gọi khác nhau → một cách chung (áp cho cả phiếu và kho). Thêm từ của thợ vào đây.
_SYNONYMS = [
    (r"bạc\s*đạ[nc]", "vòng bi"), (r"bù\s*lon|bu\s*lông|bu\s*lon|bulong|boulon", "bulon"), (r"đai\s*ốc|êcu|e\s*cu|\btán\b", "ecu"),
    (r"lông\s*đền|long\s*đềnh|lông\s*đềnh|vòng\s*đệm\s*phẳng", "long đền"), (r"\bvít\b", "vis"), (r"\bphốt\b", "phớt"),
    (r"\bcb\b|áp\s*tô\s*mát|\bat\s*tô\s*mát", "aptomat"), (r"khởi\s*động\s*từ|công\s*tắc\s*tơ", "contactor"),
    (r"dây\s*cu[\s\-]*roa|dây\s*đai\s*thang", "dây curoa"), (r"\brelay\b|\brơ\s*le\b", "rơle"), (r"\bmotor\b|\bmô\s*tơ\b", "động cơ"),
    (r"\bcút\b", "co"), (r"măng\s*[sx]ông|khâu\s*nối", "nối"), (r"\btole\b|\btôn\b", "thép"), (r"ống\s*thép", "thép ống"),
    (r"\bcờ\s*lê\b", "clê"), (r"mặt\s*bích", "bích"), (r"keo\s*dán", "keo"), (r"máy\s*bơm", "bơm"), (r"bóng\s*đèn", "bóng"),
    (r"đồng\s*hồ\s*đo", "đồng hồ"), (r"tắc\s*kê\s*nở", "tắc kê"), (r"\bm\.\s*khoan\b", "mũi khoan"), (r"\bgiối\b", "gối"),
    (r"\btê\b", "t"), (r"\binox\s*(201|304|316)\b", r"inox \1"), (r"\bfi\b|\bphi\b|[øφ]", " phi "), (r"\bthép\s+gió\b", "thép"),
]
_ORIGIN_RE = re.compile(
    r"\b(?:hiệu|hãng|xuất\s*xứ|made\s*in)\s*:?\s*(?:trung\s*quốc|hàn\s*quốc|nhật\s*bản|việt\s*nam|đài\s*loan|[\w\-]+)"
    r"|\b(?:trung\s*quốc|hàn\s*quốc|việt\s*nam|đài\s*loan|nhật\s*bản)\b|\(\s*nk\s*\)")
# Hai bên cùng ghi mà khác nhau trong một nhóm → là vật tư khác
_CONTRASTS = [
    {"co", "nối", "t", "lơi", "giảm", "bích", "kép", "bít", "van", "ống"},
    {"nhựa", "inox", "thép", "kẽm", "đồng", "gang", "nhôm", "composite", "cao", "pvc", "ppr", "pu", "hdpe"},
    {"1pha", "2pha", "3pha"}, {"trong", "ngoài"},
    {"bi", "bướm", "cổng", "cầu", "phao", "lavabo", "chiều", "góc", "y", "kim", "màng", "xả", "giảm"},  # kiểu van: "Van góc" ≠ "Van bi"
    {"tròn", "hộp", "vuông", "la", "tấm", "láp", "góc", "i", "u", "v", "h"}, {"led", "huỳnh", "compact"},
    {"lơi", "máng", "hàn", "ren"},
]
_UNIT_RE = re.compile(r"^(\d+(?:\.\d+)?)(mm|cm|m|kw|hp|w|kva|va|v|a|kg|g|l|bar|rpm|t|khz|hz|mm2|ly)?$")
_STOP = {"x", "và", "loại", "dùng", "cho", "cái", "bộ", "kt", "khổ", "cây", "kích", "thước", "đk", "đường", "kính", "quy", "cách", "phi"}


def tokens(text: str) -> Tuple[Counter, Counter, Counter]:
    """(từ, số, đơn_vị) đã chuẩn hóa của một tên vật tư."""
    from worker_language import canon  # nhập tại chỗ vì worker_language cũng nhập module này

    s = canon(unicodedata.normalize("NFC", str(text or "")))  # fi 10 (đá cắt) = 100mm, ly = mm, cm → mm
    s = _ORIGIN_RE.sub(" ", s)
    s = re.sub(r"(?<=\d),(?=\d)", ".", s)
    s = s.replace("+", " kèm ")  # "Rơle + đế" khác "Đế rơle"
    for pat, rep in _SYNONYMS:
        s = re.sub(pat, rep, s)
    s = re.sub(r"\b([123])\s*(?:pha|p)\b", r"\1pha", s)
    s = re.sub(r"(?<=\d)\s*[x*×]\s*(?=\d)", " ", s)
    s = re.sub(r"(\d+(?:\.\d+)?)\s*(?:ly|li)\b", r"\1mm", s)
    s = re.sub(r"(\d+(?:\.\d+)?)\s+(mm2|mm|kw|hp|kva|v|a|w|kg|bar|rpm|hz)\b", r"\1\2", s)
    words, nums, units = Counter(), Counter(), Counter()
    for raw in re.split(r"[^\w.]+", s):
        t = raw.strip(".")
        if not t:
            continue
        m = _UNIT_RE.match(t)
        if m:
            v = float(m.group(1))
            nums[str(int(v)) if v == int(v) else str(v)] += 1
            if m.group(2) and m.group(2) not in ("mm", "ly"):
                units[m.group(2)] += 1
            continue
        if t in ("1pha", "2pha", "3pha"):
            words[t] += 1
            continue
        for part in re.findall(r"[^\W\d_]+|\d+(?:\.\d+)?", t) if re.search(r"\d", t) else [t]:
            if part[0].isdigit():
                nums[part] += 1
            elif part not in _STOP:
                words[part] += 1
    # Ống/phụ kiện đường ống: DN và đường kính ngoài là một cỡ (DN20 = phi 27); thêm cả hai để hai cách ghi so khớp nhau
    if set(words) & _PIPE_WORDS:
        if re.search(r"\bdn\s*\d", s):
            for n in list(nums):
                if n in _DN_TO_OD and str(_DN_TO_OD[n]) not in nums:
                    nums[str(_DN_TO_OD[n])] += 1
        if re.search(r"\bphi\b", s):
            for n in list(nums):
                if n in _OD_TO_DN and str(_OD_TO_DN[n]) not in nums:
                    nums[str(_OD_TO_DN[n])] += 1
    return words, nums, units


_DN_TO_OD = {"15": 21, "20": 27, "25": 34, "32": 42, "40": 49, "50": 60, "65": 76, "80": 90, "100": 114, "125": 140, "150": 168,
             "200": 219, "250": 273, "300": 325}
_OD_TO_DN = {str(v): int(k) for k, v in _DN_TO_OD.items()}
_PIPE_WORDS = {"ống", "co", "t", "nối", "van", "bích", "lơi", "giảm", "kép", "lọc", "rắc", "măng", "mặt", "bẫy", "ren"}


_CACHE: Dict[Any, Any] = {}


def _index(df: pd.DataFrame):
    names = df["Tên hàng"].astype(str)
    key = (len(df), int(pd.util.hash_pandas_object(names, index=False).sum() % (1 << 62)),
           float(pd.to_numeric(df.get("Cuối kỳ SL"), errors="coerce").fillna(0).sum()) if "Cuối kỳ SL" in df.columns else 0.0)
    idx = _CACHE.get(key)
    if idx is None:
        rows, freq = [], Counter()
        for _, r in df.iterrows():
            w, n, u = tokens(r["Tên hàng"])
            freq.update(set(w))
            ton = pd.to_numeric(r.get("Cuối kỳ SL"), errors="coerce")
            val = pd.to_numeric(r.get("Cuối kỳ GT"), errors="coerce")
            ton = 0.0 if pd.isna(ton) else float(ton)
            rows.append({"ma": str(r["Mã hàng"]).strip(), "ten": str(r["Tên hàng"]), "dvt": str(r.get("ĐVT", "")), "ton": ton,
                         "bq": float(val) / ton if ton > 0 and not pd.isna(val) else 0.0, "w": w, "n": n, "u": u})
        idf = {t: math.log(1 + len(rows) / c) for t, c in freq.items()}
        idx = (rows, idf, math.log(1 + len(rows)))
        _CACHE.clear()
        _CACHE[key] = idx
    return idx


def _units_ok(a: Counter, b: Counter) -> bool:
    return not a or not b or set(a) <= set(b) or set(b) <= set(a)


def is_same_item(q, row) -> bool:
    qw, qn, qu = q
    return qw == row["w"] and qn == row["n"] and _units_ok(qu, row["u"])


def conflicts(q, row) -> Optional[str]:
    """Lý do hai bên là vật tư khác nhau (None nếu không thấy mâu thuẫn)."""
    qw, qn, qu = q
    extra_q, extra_k = qn - row["n"], row["n"] - qn  # so cả số lần xuất hiện: 23/21 ≠ 21/21, "la 2 (2x3)" ≠ "la 3 (2x3)"
    if extra_q and extra_k:
        return f"khác thông số ({', '.join(sorted(extra_q))} ↔ {', '.join(sorted(extra_k))})"
    if set(row["n"]) - set(qn):
        return f"phiếu thiếu thông số {', '.join(sorted(set(row['n']) - set(qn)))} so với tên kho"
    for group in _CONTRASTS:
        a = Counter({t: c for t, c in qw.items() if t in group})
        b = Counter({t: c for t, c in row["w"].items() if t in group})
        if a - b and b - a:
            return f"khác loại ({'/'.join(sorted(a - b))} ↔ {'/'.join(sorted(b - a))})"
    head = next(iter(row["w"]), "")  # "Co nối ống..." là phụ kiện, không phải "ống..."
    if head in {"co", "nối", "t", "lơi", "bích", "giảm", "van"} and qw and head not in qw:
        return f"khác loại (kho là '{head}', phiếu không ghi)"
    if not _units_ok(qu, row["u"]):
        return "khác đơn vị thông số"
    return None


def similarity(q, row, idf, default_idf) -> float:
    qw, qn, _ = q
    qs, ks = set(qw), set(row["w"])
    weight = lambda ts: sum(idf.get(t, default_idf * 0.5) for t in ts)
    inter = weight(qs & ks)
    word = 2 * inter / (weight(qs) + weight(ks)) if (qs or ks) else 0.0
    shared_part_no = any(len(k) >= 5 and k.isdigit() for k in qn if k in row["n"])
    if not (qs & ks) and not shared_part_no:
        return 0.0
    union = sum((qn | row["n"]).values())  # đếm cả số lần xuất hiện của mỗi số
    jaccard = sum((qn & row["n"]).values()) / union if union else 1.0
    recall = sum((qn & row["n"]).values()) / sum(qn.values()) if qn else 1.0  # phiếu cần cỡ nào thì kho có đúng cỡ đó
    num = 0.5 * jaccard + 0.5 * recall
    score = min(0.99, 0.5 * word + 0.5 * num)  # cỡ đúng quan trọng ngang tên; 1.0 chỉ dành cho đúng cùng vật tư
    if shared_part_no:
        score = max(score, 0.78)  # trùng số hiệu phụ tùng (vd 244111) → rất có thể cùng một món, để kỹ sư xác nhận
    for group in _CONTRASTS:
        a, b = qs & group, ks & group
        if a and b and not (a & b):
            score *= 0.6
    return score


def search(query: str, df: pd.DataFrame, top_k: int = 5, min_score: float = 0.3) -> List[Tuple[float, Dict[str, Any]]]:
    rows, idf, default_idf = _index(df)
    q = tokens(query)
    scored = []
    for row in rows:
        sc = similarity(q, row, idf, default_idf)
        if is_same_item(q, row):
            sc = 1.0 + (0.01 if row["ten"].strip().lower() == str(query).strip().lower() else 0.0)
        if sc >= min_score:
            scored.append((sc, row))
    scored.sort(key=lambda x: (-round(x[0], 4), -x[1]["ton"], x[1]["ma"]))
    return scored[:top_k]


def _candidate(row, score: float, tier: str, note: str, verdict: Optional[str]) -> Dict[str, Any]:
    out = {"score": round(score, 1), "pct_str": f"[{int(score)}%]", "ma": row["ma"], "ten": row["ten"], "dvt": row["dvt"],
           "ton": row["ton"], "same_cat": True, "ly_do": note, "tier": tier, "don_gia_bq": row["bq"], "price_diff_pct": None,
           "data_alerts": [], "reasons": [note]}
    if verdict:
        out["verdict"] = (verdict, note)
    return out


def _query_text(name: str, spec: str) -> str:
    """Tên + phần quy cách chưa có trong tên (AI hay chép lại thông số hai lần)."""
    nw, nn, _ = tokens(name)
    extra = [p for p in str(spec or "").split() if (lambda t: bool(set(t[0]) - set(nw)) or bool(set(t[1]) - set(nn)))(tokens(p))]
    return f"{name} {' '.join(extra)}".strip()


def refine(t_goc: str, t_chuan: str, q_cach: str, engine: List[Dict[str, Any]], engine_auto: bool,
           df: pd.DataFrame, top_k: int = 5) -> List[Dict[str, Any]]:
    """
    Gộp kết quả engine với chỉ mục tên kho và đưa ra quyết định cho ứng viên đầu:
      KHỚP (đúng cùng vật tư) / CẦN_XÁC_NHẬN (rất giống) / MỚI (kèm gợi ý gần nhất).
    engine_auto = engine đang định tự khớp ứng viên đầu của nó.
    """
    queries = [_query_text(t_goc, q_cach)]
    if str(t_chuan or "").strip() and str(t_goc or "").strip():
        queries.append(_query_text(t_chuan, q_cach))
    rows, idf, default_idf = _index(df)
    by_code = {r["ma"]: r for r in rows}
    primary_q = tokens(queries[0] if str(t_goc or "").strip() else f"{t_chuan} {q_cach}")

    # 1. Đúng cùng vật tư
    for text in queries:
        q = tokens(text)
        if not set(primary_q[1]) <= set(q[1]):
            continue
        hits = [(s, r) for s, r in search(text, df, top_k=top_k + 3) if s >= 1.0]
        if hits:
            first = hits[0][1]
            note = f"đúng vật tư trong kho: {first['ten']}"
            rest = [r for _, r in search(text, df, top_k=top_k + 3) if r["ma"] != first["ma"]]
            return [_candidate(first, 98.0, "EXACT_MATCH", note, "KHỚP")] + [
                _candidate(r, 60.0, "SIMILAR_MISMATCH", "gợi ý gần giống", None) for r in rest[: top_k - 1]]

    ranked: Dict[str, float] = {}
    for text in queries:
        for s, r in search(text, df, top_k=top_k + 3):
            ranked[r["ma"]] = max(s, ranked.get(r["ma"], 0.0))
    if not ranked:  # không có gì đủ giống: vẫn gợi ý mã gần nhất còn chung ít nhất một từ
        for text in queries:
            for s, r in search(text, df, top_k=top_k, min_score=0.08):
                ranked[r["ma"]] = max(s, ranked.get(r["ma"], 0.0))
    order = sorted(ranked, key=lambda m: (-ranked[m], -by_code[m]["ton"], m))

    def suggestions(skip: str) -> List[Dict[str, Any]]:
        out = [_candidate(by_code[m], min(84.0, ranked[m] * 85), "SIMILAR_MISMATCH",
                          conflicts(primary_q, by_code[m]) or "gợi ý gần giống", None) for m in order if m != skip]
        seen = {skip} | {c["ma"] for c in out}
        for c in engine:  # mã engine gợi ý mà chỉ mục chưa xếp: tính lại điểm theo cùng thước đo để danh sách đúng thứ tự
            if c["ma"] not in seen and c["ma"] in by_code:
                sc = max(similarity(tokens(t), by_code[c["ma"]], idf, default_idf) for t in queries)
                if sc >= 0.3:
                    out.append(_candidate(by_code[c["ma"]], min(84.0, sc * 85), "SIMILAR_MISMATCH", "gợi ý gần giống", None))
        out.sort(key=lambda c: -c["score"])
        return out[: top_k - 1]

    # 2. Engine định tự khớp: chỉ cho qua khi không mâu thuẫn và không có mã khác giống hơn hẳn
    if engine and engine_auto and engine[0]["ma"] in by_code:
        pick = by_code[engine[0]["ma"]]
        pick_score = max(similarity(tokens(t), pick, idf, default_idf) for t in queries)
        problem = None
        qsets = [tokens(t) for t in queries]
        if all(conflicts(q, pick) for q in qsets):
            problem = conflicts(primary_q, pick) or conflicts(qsets[-1], pick)
        elif order and order[0] != pick["ma"] and ranked[order[0]] >= pick_score + 0.12:
            problem = f"có mã giống hơn: {order[0]} {by_code[order[0]]['ten']}"
        if not problem:
            return [engine[0]] + suggestions(pick["ma"])

    if not order:
        return []
    top = by_code[order[0]]
    why = conflicts(primary_q, top)
    hard = why and (why.startswith("khác thông số") or why.startswith("khác loại"))
    sure = ranked[top["ma"]]
    covers = bool(top["n"]) and set(top["n"]) <= set(primary_q[1]) and bool(set(top["w"]) & set(primary_q[0]))  # đủ cỡ + chung loại
    if not hard and (sure >= 0.72 or (sure >= 0.5 and covers)):
        verdict, note = "CẦN_XÁC_NHẬN", f"rất giống {top['ma']} '{top['ten']}'" + (f" — {why}" if why else "") + ", kỹ sư xác nhận"
    else:
        verdict, note = "MỚI", f"gần nhất {top['ma']} '{top['ten']}'" + (f" — {why}" if why else "") + " (chỉ tham khảo)"
    first = _candidate(top, min(84.0, sure * 85), "SIMILAR_MISMATCH", note, verdict)
    return [first] + suggestions(top["ma"])
