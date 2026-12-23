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
    (r"côn\s*(?:thu|giảm)|bầu\s*giảm|\bchuyển(?=\s+(?:thép|inox|nhựa|đồng|hàn|bm|ren|phi|sch|[øφ\d]))", "giảm"),  # đầu chuyển cỡ ống
    (r"đồng\s*hồ\s*đo", "đồng hồ"), (r"tắc\s*kê\s*nở", "tắc kê"), (r"\bm\.\s*khoan\b", "mũi khoan"), (r"\bgiối\b", "gối"),
    (r"\bnối\s+(?:chữ\s+)?t\b", "t"), (r"\btê\b", "t"), (r"\binox\s*(201|304|316)\b", r"inox \1"), (r"\bfi\b|\bphi\b|[øφ]", " phi "), (r"\bthép\s+gió\b", "thép"),
]
_ORIGIN_RE = re.compile(
    r"\b(?:hiệu|hãng|xuất\s*xứ|made\s*in)\s*:?\s*(?:trung\s*quốc|hàn\s*quốc|nhật\s*bản|việt\s*nam|đài\s*loan|[\w\-]+)"
    r"|\b(?:trung\s*quốc|hàn\s*quốc|việt\s*nam|đài\s*loan|nhật\s*bản)\b|\(\s*nk\s*\)")
# Hai bên cùng ghi mà khác nhau trong một nhóm → là vật tư khác
_CONTRASTS = [
    {"co", "nối", "t", "lơi", "giảm", "bích", "kép", "bít", "van", "ống"},
    {"nhựa", "inox", "thép", "kẽm", "đồng", "gang", "nhôm", "composite", "cao", "pvc", "ppr", "pu", "hdpe"},
    {"1pha", "2pha", "3pha"}, {"trong", "ngoài"},
    {"bi", "bướm", "cổng", "cầu", "phao", "lavabo", "chiều", "góc", "y", "kim", "màng", "xả", "giảm", "hơi"},  # kiểu van: "Van góc" ≠ "Van bi"
    {"tròn", "hộp", "vuông", "la", "tấm", "láp", "góc", "i", "u", "v", "h"}, {"led", "huỳnh", "compact"},
    {"lơi", "máng", "hàn", "ren"}, {"đen", "kẽm"},
]
_UNIT_RE = re.compile(r"^(\d+(?:\.\d+)?)(mm|cm|m|kw|hp|w|kva|va|v|a|kg|g|l|bar|rpm|t|khz|hz|mm2|ly)?$")
_STOP = {"x", "và", "loại", "dùng", "cho", "cái", "bộ", "kt", "khổ", "cây", "kích", "thước", "đk", "đường", "kính", "quy", "cách", "phi"}


_M = r"(\d{1,2}(?:[.,]\d{1,2})?)\s*m(\d{1,2})?"  # 1m, 1.2m, 1m2 (= 1,2 m), 1m25
_SHEET_RE = re.compile(r"\b(?:tấm|tole?|tôn|lưới|bạt|màng|banner|khổ)\b")


def _sheet_size(text: str) -> str:
    """Khổ tấm/lưới về mm: '1m0x1m2' = '1m x 1,2m' = '100x120cm' = '1000x1200'. '1m2' đứng riêng (mét vuông) giữ nguyên."""
    mm = lambda a, frac=None: str(int(round(float(f"{a}.{frac}" if frac and a.isdigit() else a.replace(",", ".")) * 1000)))
    s = str(text).lower()
    s = re.sub(r"(?<![\w.,])" + _M + r"\s*[x*×]\s*" + _M + r"(?![\w²³])", lambda m: f"{mm(m[1], m[2])}x{mm(m[3], m[4])}", s)
    if _SHEET_RE.search(s):  # "Thép tấm 8ly (1,5x6)m": hai số đều là mét
        s = re.sub(r"(?<![\w.,*×])(?<!\dx)(?<!x )([1-3]|\d[.,]\d{1,2})\s*[x*×]\s*(\d{1,3}(?:[.,]\d{1,2})?)\s*\)?\s*m(?![\w²³])",
                   lambda m: f"{mm(m[1])}x{mm(m[2])} ", s)
    s = re.sub(r"\bkhổ\s*(\d)m(\d{1,2})(?!\w)", lambda m: f"khổ {mm(m[1], m[2])}", s)
    return re.sub(r"(?<![\d.,x*×])(?<!x )(\d{1,3})\s*[x*×]\s*(\d{1,3})\s*cm\b", lambda m: f"{int(m[1]) * 10}x{int(m[2]) * 10}mm", s)


def tokens(text: str) -> Tuple[Counter, Counter, Counter]:
    """(từ, số, đơn_vị) đã chuẩn hóa của một tên vật tư."""
    from worker_language import canon  # nhập tại chỗ vì worker_language cũng nhập module này

    s = canon(_sheet_size(unicodedata.normalize("NFC", str(text or ""))))  # fi 10 (đá cắt) = 100mm, ly = mm, cm → mm
    s = _ORIGIN_RE.sub(" ", s)
    s = re.sub(r"(?<=\d),(?=\d)", ".", s)
    s = s.replace("+", " kèm ")  # "Rơle + đế" khác "Đế rơle"
    for pat, rep in _SYNONYMS:
        s = re.sub(pat, rep, s)
    s = _pipe_text(s)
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
        if t in ("1pha", "2pha", "3pha") or _GRADE_RE.match(t):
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

# Đường kính ngoài thật (mm) và cỡ inch của ống → cỡ gọi trong kho
_REAL_OD = {"21.3": 21, "26.7": 27, "26.9": 27, "33.4": 34, "33.7": 34, "42.2": 42, "42.4": 42, "48.3": 49, "60.3": 60, "76.1": 76,
            "88.9": 90, "114.3": 114, "139.7": 140, "141.3": 140, "168.3": 168, "219.1": 219, "273.1": 273, "323.9": 325}
_INCH_TO_DN = {"1/2": 15, "3/4": 20, "1": 25, "1.1/4": 32, "1.1/2": 40, "2": 50, "2.1/2": 65, "3": 80, "4": 100, "5": 125, "6": 150,
               "8": 200, "10": 250, "12": 300}
_PIPE_RE = re.compile(r"\b(?:" + "|".join(sorted(_PIPE_WORDS)) + r")\b")
_REAL_OD_RE = re.compile(r"(?<![\d.])(" + "|".join(re.escape(k) for k in _REAL_OD) + r")(?!\d)")
_INCH_RE = re.compile(r"(?<![\d./])((?:[12][.\s\-])?\d/\d|\d{1,2})\s*(?:\"|”|″|''|inch\b)")
_GRADE_RE = re.compile(r"^(?:sch|ansi)\d+$")  # cấp độ dày / cấp áp: là chủng loại, không phải kích thước
_METAL = {"thép", "inox", "kẽm", "đồng", "gang", "nhôm"}
_PLASTIC = {"nhựa", "bm", "pvc", "upvc", "ppr", "hdpe", "pu"}  # bm = ống nhựa Bình Minh
_KINDS = {"co", "t", "nối", "van", "bích", "lơi", "giảm", "kép", "lọc", "rắc", "bẫy", "ống"}


def _pipe_text(s: str) -> str:
    """Đưa cỡ ống về cách gọi chung: SCH 80, ANSI#300, 60.3 = phi 60, 1.1/2" = DN40, bỏ 'co 90 độ'."""
    s = re.sub(r"\bsch\s*(\d+)s?\b", r" sch\1 ", s)
    s = re.sub(r"\b(?:ansi|class)\s*#?\s*(\d+)\b", r" ansi\1 ", s)
    if not _PIPE_RE.search(s):
        return s
    s = re.sub(r"\b90\s*(?:độ\b|°)", " ", s)
    s = _REAL_OD_RE.sub(lambda m: f" phi {_REAL_OD[m.group(1)]} ", s)
    return _INCH_RE.sub(lambda m: (lambda dn: f" dn {dn} " if dn else m.group(0))(_INCH_TO_DN.get(re.sub(r"[\s\-]", ".", m.group(1)))), s)


def pipe_kind(words) -> str:
    """Loại vật tư đường ống theo từ đứng đầu tên ('' nếu không phải đường ống)."""
    seq = list(words)
    if seq[:2] == ["thép", "ống"]:
        return "ống"
    head = seq[0] if seq else ""
    if head == "nối" and "giảm" in seq:
        return "giảm"
    return ("co" if head == "lơi" else head) if head in _KINDS else ""


def pipe_sizes(nums) -> set:
    """Các đường kính ống danh nghĩa có trong tên (DN đã được tokens() quy ra phi)."""
    return set(nums) & set(_OD_TO_DN)


def same_pipe_part(q, row) -> bool:
    """Cùng loại phụ kiện và cùng (các) cỡ ống."""
    kind, sizes = pipe_kind(q[0]), pipe_sizes(q[1])
    return bool(kind and sizes) and kind == pipe_kind(row["w"]) and sizes == pipe_sizes(row["n"])


def metal_vs_plastic(words, row) -> bool:
    """Phiếu là đồ kim loại (hoặc có cấp áp ANSI) mà mã kho là đồ nhựa, hoặc ngược lại."""
    q, k = set(words), set(row["w"])
    q_metal, q_plastic = bool(q & _METAL) or any(t.startswith("ansi") for t in q), bool(q & _PLASTIC)
    k_metal, k_plastic = bool(k & _METAL), bool(k & _PLASTIC)
    return bool(pipe_kind(row["w"])) and ((q_metal and not q_plastic and k_plastic and not k_metal)
                                          or (q_plastic and not q_metal and k_metal and not k_plastic))


# Tiếng đứng đầu chưa đủ nghĩa, phải lấy cả tiếng sau: "cầu dao" ≠ "cầu răng", "máy mài" ≠ "máy khoan"
_TWO_PART_HEADS = {"may", "cau", "mo", "dong", "vong", "mui", "banh", "cong", "ban", "dien", "dieu", "cam", "bien", "co", "tac",
                   "con", "lo", "dau", "bo", "o", "gia", "qua", "xi", "luc", "rong", "dia", "bu"}
_HEAD_SYNONYMS = [(r"^(?:pt|phu tung|thiet bi|hoa chat) (?:may bao|may mat|may may|pccc|kcs) ", ""), (r"^(?:may bao|pccc) ", ""),
                  (r"^(?:fos|phos|phot|sin)\b", "phot"), (r"^(?:ro|gio)?(?:ang|oang|ron)\b", "ron"), (r"^sen\b", "xich"),
                  (r"^dia xich\b", "nhong"), (r"^(?:xilanh|xy lanh|ben hoi)\b", "xi lanh"), (r"^(?:pa lang|palang)\b", "palang"),
                  (r"^(?:ong noi cot|dau cot|dau cos|cos)\b", "dau cos"), (r"^m khoan\b", "mui khoan"), (r"^tol\b", "thep"),
                  (r"^bulong\b", "bulon"), (r"^om cam\b", "o cam"), (r"^kieng\b", "kinh")]


def item_head(words) -> List[str]:
    """Các tiếng đầu của tên món hàng (bỏ dấu, bỏ tiền tố 'PT may bao:'), dùng để biết đó là món gì."""
    s = " ".join(w for w in words if len(w) > 1 or w == "t" or w == "ổ")
    s = "".join(c for c in unicodedata.normalize("NFD", s.replace("đ", "d")) if unicodedata.category(c) != "Mn")
    for pat, rep in _HEAD_SYNONYMS:
        s = re.sub(pat, rep, s, count=1)
    return s.split()


_FIRST_ONLY = {"thep", "inox", "nhua", "nhom", "sat", "may"}  # đứng sau thì chỉ là vật liệu / máy dùng kèm: "Than máy mài" không phải máy mài


def _named_in(head: List[str], other: List[str]) -> bool:
    n = 2 if head[0] in _TWO_PART_HEADS and len(head) > 1 else 1
    return any(other[i:i + n] == head[:n] for i in ((0,) if head[0] in _FIRST_ONLY else (0, 1)))  # "điện trở" ↔ "thanh điện trở", "than" ↔ "chổi than"


def different_item(queries, row) -> Optional[str]:
    """Tên món hàng khác hẳn nhau theo mọi cách ghi của dòng phiếu ('Ròng rọc treo cáp' ↔ 'Cáp thép')."""
    k = item_head(row["w"])
    for q in queries:
        h = item_head(q[0])
        if not h or not k or _named_in(h, k) or _named_in(k, h) or any(len(n) >= 5 and n.isdigit() and n in row["n"] for n in q[1]):
            return None
    return f"khác loại (phiếu là '{' '.join(list(queries[0][0])[:2])}', kho là '{' '.join(list(row['w'])[:3])}')"


_VALVE_TYPES = {"chiều": "1 chiều", "bướm": "bướm", "cổng": "cổng", "cầu": "cầu", "góc": "góc", "phao": "phao", "kim": "kim",
                "màng": "màng", "xả": "xả", "giảm": "giảm áp", "toàn": "an toàn", "từ": "điện từ"}


def underspecified(q, row) -> Optional[str]:
    """Đồ đường ống: phiếu ghi vật liệu / SCH / ANSI / kiểu van mà tên kho bỏ trống → chưa đủ căn cứ để tự khớp."""
    if not pipe_kind(q[0]) or not pipe_kind(row["w"]):
        return None
    qs, ks = set(q[0]), set(row["w"])
    if pipe_kind(q[0]) == "van":
        for a, b, who in ((qs, ks, "tên kho"), (ks, qs, "phiếu")):
            missing = [v for t, v in _VALVE_TYPES.items() if t in a and t not in b]
            if missing:
                return f"{who} không ghi là van {missing[0]}"
    if qs & (_METAL | _PLASTIC) and not ks & (_METAL | _PLASTIC):
        return "tên kho không ghi vật liệu"
    grade = sorted(t.upper() for t in qs if _GRADE_RE.match(t))
    if grade and not any(_GRADE_RE.match(t) for t in ks):
        return f"tên kho không ghi {'/'.join(grade)}"
    return None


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
    kinds = pipe_kind(qw), pipe_kind(row["w"])
    if all(kinds):
        if kinds[0] != kinds[1]:
            return f"khác loại ({kinds[0]} ↔ {kinds[1]})"
        qz, kz = pipe_sizes(qn), pipe_sizes(row["n"])
        if qz and kz and qz != kz:
            return f"khác thông số (cỡ ống {'/'.join(sorted(qz))} ↔ {'/'.join(sorted(kz))})"
        if metal_vs_plastic(qw, row):
            return "khác loại (kim loại ↔ nhựa)"
        qg, kg = ({t for t in w if _GRADE_RE.match(t)} for w in (qw, row["w"]))
        if qg and kg and not qg & kg:
            return f"khác loại ({'/'.join(sorted(qg))} ↔ {'/'.join(sorted(kg))})"
        if kg and not qg:
            return f"phiếu thiếu thông số {'/'.join(sorted(kg))} so với tên kho"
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
    kinds = pipe_kind(qw), pipe_kind(row["w"])
    if all(kinds):  # đường ống: cùng loại + cùng cỡ phải đứng trên món trùng nhiều chữ mà khác cỡ
        if same_pipe_part(q, row):
            score = min(0.99, score + 0.15)
        elif kinds[0] != kinds[1] or (pipe_sizes(qn) and pipe_sizes(row["n"])):
            score *= 0.7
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
    spec = _sheet_size(spec or "")
    extra = [p for p in str(spec or "").split() if (lambda t: bool(set(t[0]) - set(nw)) or bool(set(t[1]) - set(nn)))(tokens(f"{name} {p}"))]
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

    q_words = set(primary_q[0])  # vật liệu: lấy theo phiếu, phiếu không ghi thì theo tên chuẩn hóa
    if not q_words & (_METAL | _PLASTIC):
        q_words |= set(tokens(queries[-1])[0]) & (_METAL | _PLASTIC)

    qsets = [tokens(t) for t in queries]
    other = lambda m: different_item(qsets, by_code[m])
    ranked: Dict[str, float] = {}
    for text in queries:
        for s, r in search(text, df, top_k=top_k + 10):
            ranked[r["ma"]] = max(s, ranked.get(r["ma"], 0.0))
    ranked = {m: s for m, s in ranked.items() if not metal_vs_plastic(q_words, by_code[m])}  # không gợi ý đồ nhựa cho đồ thép
    if not ranked:  # không có gì đủ giống: vẫn gợi ý mã gần nhất còn chung ít nhất một từ
        for text in queries:
            for s, r in search(text, df, top_k=top_k + 10, min_score=0.08):
                if not metal_vs_plastic(q_words, r):
                    ranked[r["ma"]] = max(s, ranked.get(r["ma"], 0.0))
    closest = max(ranked.values(), default=0.0)
    ranked = {m: s * 0.6 if other(m) else s for m, s in ranked.items()}  # khác món hàng thì xếp sau dù trùng số
    order = sorted(ranked, key=lambda m: (-ranked[m], -by_code[m]["ton"], m))

    def suggestions(skip: str) -> List[Dict[str, Any]]:
        out = [_candidate(by_code[m], min(84.0, ranked[m] * 85), "SIMILAR_MISMATCH",
                          other(m) or conflicts(primary_q, by_code[m]) or "gợi ý gần giống", None) for m in order if m != skip]
        seen = {skip} | {c["ma"] for c in out}
        for c in engine:  # mã engine gợi ý mà chỉ mục chưa xếp: tính lại điểm theo cùng thước đo để danh sách đúng thứ tự
            if c["ma"] not in seen and c["ma"] in by_code and not metal_vs_plastic(q_words, by_code[c["ma"]]):
                sc = max(similarity(tokens(t), by_code[c["ma"]], idf, default_idf) for t in queries) * (0.6 if other(c["ma"]) else 1.0)
                if sc >= 0.3:
                    out.append(_candidate(by_code[c["ma"]], min(84.0, sc * 85), "SIMILAR_MISMATCH", "gợi ý gần giống", None))
        out.sort(key=lambda c: -c["score"])
        return out[: top_k - 1]

    # 2. Engine định tự khớp: chỉ cho qua khi không mâu thuẫn và không có mã khác giống hơn hẳn
    if engine and engine_auto and engine[0]["ma"] in by_code:
        pick = by_code[engine[0]["ma"]]
        pick_score = max(similarity(tokens(t), pick, idf, default_idf) for t in queries)
        problem = None
        if all(conflicts(q, pick) for q in qsets):
            problem = conflicts(primary_q, pick) or conflicts(qsets[-1], pick)
        elif other(pick["ma"]):
            problem = other(pick["ma"])
        elif metal_vs_plastic(q_words, pick):
            problem = "khác loại (kim loại ↔ nhựa)"
        elif order and closest >= pick_score + 0.12:
            problem = f"có mã giống hơn: {order[0]} {by_code[order[0]]['ten']}"
        vague = None if problem else next((u for u in (underspecified(q, pick) for q in qsets) if u), None)
        if vague:
            note = f"giống {pick['ma']} '{pick['ten']}' nhưng {vague}, kỹ sư xác nhận"
            return [{**engine[0], "verdict": ("CẦN_XÁC_NHẬN", note)}] + suggestions(pick["ma"])
        if not problem:
            return [engine[0]] + suggestions(pick["ma"])

    if not order:
        return []
    top = by_code[order[0]]
    why = other(top["ma"]) or conflicts(primary_q, top)
    hard = why and (why.startswith("khác thông số") or why.startswith("khác loại"))
    sure = ranked[top["ma"]]
    covers = bool(top["n"]) and set(top["n"]) <= set(primary_q[1]) and bool(set(top["w"]) & set(primary_q[0]))  # đủ cỡ + chung loại
    goc_w, top_w = set(tokens(t_goc)[0]), set(top["w"]) - {"pt", "may", "bao"}  # tên kho không ghi cỡ nhưng nằm trọn trong tên trên phiếu
    covers = covers or (sure >= 0.3 and not top["n"] and (len(top_w) >= 3 and top_w <= goc_w or len(top_w) == 2 and top_w == goc_w))
    if not hard and (sure >= 0.72 or (sure >= (0.5 if top["n"] else 0.3) and covers) or same_pipe_part(primary_q, top)):
        verdict, note = "CẦN_XÁC_NHẬN", f"rất giống {top['ma']} '{top['ten']}'" + (f" — {why}" if why else "") + ", kỹ sư xác nhận"
    else:
        verdict, note = "MỚI", f"gần nhất {top['ma']} '{top['ten']}'" + (f" — {why}" if why else "") + " (chỉ tham khảo)"
    first = _candidate(top, min(84.0, sure * 85), "SIMILAR_MISMATCH", note, verdict)
    return [first] + suggestions(top["ma"])
