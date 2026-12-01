# -*- coding: utf-8 -*-
"""
ĐỐI CHIẾU THEO KÝ HIỆU VÒNG BI / GỐI ĐỠ (module độc lập, không sửa sku_matching_engine).

Phiếu thường chỉ ghi ký hiệu ("608Z", "6312ZZ", "30206J", "UCFC207") nên so chữ thông thường không ra.
Ký hiệu được tách thành: tiền tố (UC, UCFC, NJ...) + số cơ bản (608, 6312, 30206) + nắp/phớt (Z, ZZ, RS) + hậu tố khác.

Quy tắc kỹ thuật:
  - Cùng tiền tố + cùng số cơ bản là cùng cỡ. Khác số cơ bản là KHÁC CỠ, không bao giờ tự khớp.
  - Kho ghi không hậu tố ("Vòng bi 6312") → là tên chung, khớp.
  - Phiếu không ghi hậu tố, kho ghi nắp ("6203" ↔ "6203 ZZ") → khớp, có ghi chú.
  - Hai bên cùng ghi mà khác nhau (ZZ ↔ 2RS, KE ↔ trơn, Z ↔ ZZ) → kỹ sư xác nhận.
  - Không có đúng cỡ → vật tư mới, kèm gợi ý cùng dòng gần cỡ nhất (chỉ để tham khảo).
"""
import re
from typing import Any, Dict, List, Optional

import pandas as pd

_PREFIX = r"(UCFC|UCFL|UCPA|UCF|UCP|UCT|UKP|UC|NNCF|NNU|NCF|NUP|NJ|NU|NN|NF|SN)"
_DESIG_RE = re.compile(r"(?<![A-Z0-9.,])(?:" + _PREFIX + r"\s*)?(\d{3,5})((?:[A-Z0-9/]|-(?=2?[A-Z]))*)(?![0-9.,])")  # nhận cả "6211-2RS"
_BRAND_RE = re.compile(r"\b(SKF|NSK|NTN|FAG|KOYO|DYZV|FYH|NACHI|TIMKEN|ASAHI|IKO|INA|NK|KG)\b")
_SPACED_SUFFIX_RE = re.compile(r"^(ZZ|Z|2Z|2RS1?|RS|DDU\w*|LLU|VV|C[2-5]|W33\w*|K[A-Z]?|J2?|E[A-Z0-9/]{0,6}|CA[\w/]*|CC[\w/]*|M[AB]\w*|P[456])$")
_NOT_SUFFIX_RE = re.compile(r"^(MM|CM|M|L|KW|W|V|A|KG|LY|LI|HP|AH|VA|RPM|HZ|KV|BAR|T)$|^[X*]")
_SEAL_RE = re.compile(r"^(2RSR|2RS1|2RS|DDU|LLU|RS|ZZ|2Z|VV|Z)")
_KEYWORD_RE = re.compile(r"vòng\s*bi|bạc\s*đạ[nc]|ổ\s*bi|ổ\s*lăn|gối\s*(đỡ|bi)?|bearing", re.IGNORECASE)
# Vật tư chỉ "dính tới" vòng bi, không phải bản thân vòng bi
_OTHER_PRODUCT_RE = re.compile(r"bánh\s*xe|phớt|mỡ|cảo|vam|ống\s*lót|măng\s*xông|ca\s*trong|ca\s*ngoài|chặn\s*mỡ|nắp\s*chặn|moay|bộ\s*gối", re.IGNORECASE)
_STOCK_NAME_RE = re.compile(r"^\s*(vòng\s*bi|bạc\s*đạ[nc]|ổ\s*bi|gối\s*đỡ)", re.IGNORECASE)


def _split_suffix(suffix: str):
    s = suffix.replace("-", "").replace("/", "").replace(" ", "")
    seal = ""
    m = _SEAL_RE.match(s)
    if m:
        seal = {"2Z": "ZZ", "2RSR": "RS", "2RS1": "RS", "2RS": "RS", "DDU": "RS", "LLU": "RS", "VV": "VV"}.get(m.group(1), m.group(1))
        s = s[m.end():]
    extra = re.sub(r"J2?", "", s)  # J chỉ là kiểu vòng cách của bi côn, không đổi kích thước lắp
    return seal, extra


def parse(text: str) -> Optional[Dict[str, str]]:
    """Ký hiệu vòng bi đầu tiên trong chuỗi: {prefix, base, seal, extra, code} hoặc None."""
    s = _BRAND_RE.sub(" ", re.sub(r"\([^)]*\)", " ", str(text or "").upper()))
    for m in _DESIG_RE.finditer(s):
        prefix, base, attached = m.group(1) or "", m.group(2), m.group(3) or ""
        if _NOT_SUFFIX_RE.search(attached):
            continue
        if re.search(r"(\bPHI|\bFI|\bDN|\bD|Ø|Φ)\s*$", s[:m.start()]):
            continue
        suffix = attached
        for tok in s[m.end():].split():
            if not _SPACED_SUFFIX_RE.match(tok):
                break
            suffix += tok
        seal, extra = _split_suffix(suffix)
        return {"prefix": prefix, "base": base, "seal": seal, "extra": extra, "code": f"{prefix}{base}{suffix}"}
    return None


def query_designation(t_goc: str, t_chuan: str = "", q_cach: str = "") -> Optional[Dict[str, str]]:
    """Ký hiệu vòng bi của một dòng phiếu, chỉ khi đủ dấu hiệu đó là vòng bi/gối đỡ."""
    context = f"{t_goc} {t_chuan} {q_cach}"
    if _OTHER_PRODUCT_RE.search(context):
        return None
    d = parse(t_goc) or parse(t_chuan) or parse(q_cach)
    if not d:
        return None
    has_keyword = bool(_KEYWORD_RE.search(context))
    # Dòng chỉ có ký hiệu (kèm hãng) — như cột "Model No." trên phiếu
    bare = _BRAND_RE.sub(" ", str(t_goc or "").upper()).strip()
    only_code = bool(bare) and re.sub(r"[\s\-/]", "", bare) == re.sub(r"[\s\-/]", "", d["code"])
    if not (has_keyword or d["prefix"] or only_code):
        return None
    if len(d["base"]) == 3 and not (has_keyword or d["prefix"] or d["seal"]):
        return None
    d["housing"] = "gối" in str(t_goc or t_chuan).lower()
    return d


def _judge(q: Dict[str, str], k: Dict[str, str]):
    """Cùng tiền tố + số cơ bản: trả về (hạng, quyết_định, ghi_chú). Hạng nhỏ hơn là sát hơn."""
    q_suf, k_suf = (q["seal"], q["extra"]), (k["seal"], k["extra"])
    if q_suf == k_suf:
        return 0, "KHỚP", f"đúng ký hiệu {k['code']}"
    if ("K" in q["extra"]) != ("K" in k["extra"]) and k_suf != ("", ""):
        return 3, "CẦN_XÁC_NHẬN", f"cùng cỡ nhưng khác kiểu lỗ côn (phiếu {q['code']}, kho {k['code']})"
    if k_suf == ("", ""):
        return 1, "KHỚP", f"cùng cỡ {k['code']}, kho ghi tên chung không hậu tố (phiếu {q['code']}) — kiểm tra nắp che khi nhận"
    if q_suf == ("", "") and not k["extra"]:
        return 2, "KHỚP", f"cùng cỡ, phiếu không ghi nắp che, kho là {k['code']}"
    return 3, "CẦN_XÁC_NHẬN", f"cùng cỡ nhưng khác hậu tố (phiếu {q['code']}, kho {k['code']})"


def judge_same_size(q: Dict[str, str], k: Dict[str, str]):
    """(quyết_định, lý_do) khi đối chiếu một ký hiệu phiếu với một tên kho cụ thể."""
    if (q["prefix"], q["base"]) != (k["prefix"], k["base"]):
        return "CẦN_XÁC_NHẬN", f"khác ký hiệu/khác cỡ (phiếu {q['code']}, kho {k['code']})"
    _, verdict, why = _judge(q, k)
    return verdict, why


def _near_score(q: Dict[str, str], k: Dict[str, str]):
    """Gợi ý khi không có đúng cỡ: (điểm, ghi chú) hoặc None."""
    qb, kb = q["base"], k["base"]
    if qb == kb:
        return 48.0, f"cùng số {qb} nhưng khác kiểu ({k['code']} so với {q['code']})"
    if q["prefix"] != k["prefix"] or len(qb) != len(kb):
        return None
    if qb[:-2] == kb[:-2]:
        return 45.0 - min(abs(int(qb[-2:]) - int(kb[-2:])), 40) * 0.25, f"cùng dòng {q['prefix']}{qb[:-2]}xx, KHÁC CỠ — chỉ tham khảo"
    if qb[0] == kb[0] and qb[-2:] == kb[-2:]:
        return 32.0, f"cùng cỡ lỗ nhưng khác dòng ({k['code']}) — chỉ tham khảo"
    return None


def _candidate(row, score: float, tier: str, note: str, verdict: str) -> Dict[str, Any]:
    ton = float(pd.to_numeric(row.get("Cuối kỳ SL"), errors="coerce") or 0)
    ton = 0.0 if pd.isna(ton) else ton
    value = pd.to_numeric(row.get("Cuối kỳ GT"), errors="coerce")
    price = float(value) / ton if ton > 0 and not pd.isna(value) else 0.0
    return {
        "score": round(score, 1), "pct_str": f"[{int(score)}%]", "ma": str(row["Mã hàng"]).strip(), "ten": str(row["Tên hàng"]),
        "dvt": str(row.get("ĐVT", "")), "ton": ton, "same_cat": True, "ly_do": note, "tier": tier,
        "don_gia_bq": price, "price_diff_pct": None, "data_alerts": [], "reasons": [note],
        "bearing_verdict": (verdict, note),
    }


def bearing_candidates(t_goc: str, t_chuan: str, q_cach: str, df_master: pd.DataFrame, top_k: int = 5) -> Optional[List[Dict[str, Any]]]:
    """
    None  = dòng này không phải vòng bi (dùng cách dò thông thường).
    []    = là vòng bi nhưng kho không có gì gần.
    [...] = ứng viên xếp hạng; phần tử đầu mang 'bearing_verdict' (quyết định, ghi chú).
    """
    q = query_designation(t_goc, t_chuan, q_cach)
    if not q:
        return None
    exact, near = [], []
    for _, row in df_master.iterrows():
        name = str(row["Tên hàng"])
        if not _STOCK_NAME_RE.match(name) or _OTHER_PRODUCT_RE.search(name):
            continue
        k = parse(name)
        if not k:
            continue
        # "Gối đỡ vòng bi 22236" là thân gối, không phải vòng bi 22236 (và ngược lại)
        is_housing = name.lower().lstrip().startswith("gối")
        if not q["prefix"] and not k["prefix"] and is_housing != bool(q.get("housing")):
            continue
        ton = pd.to_numeric(row.get("Cuối kỳ SL"), errors="coerce")
        ton = 0.0 if pd.isna(ton) else float(ton)
        if k["prefix"] == q["prefix"] and k["base"] == q["base"]:
            rank, verdict, note = _judge(q, k)
            score = {0: 97.0, 1: 92.0, 2: 90.0, 3: 70.0}[rank]
            tier = "EXACT_MATCH" if verdict == "KHỚP" else "GENERIC_MATCH"
            # cùng hạng: ưu tiên đúng loại (gối/vòng bi), đúng nguyên ký hiệu, rồi mã còn tồn
            exact.append(((rank, is_housing != bool(q.get("housing")), k["code"] != q["code"], -ton), _candidate(row, score, tier, note, verdict)))
        else:
            ns = _near_score(q, k)
            if ns:
                near.append(((-ns[0], -ton), _candidate(row, ns[0], "SIMILAR_MISMATCH", ns[1], "MỚI")))
    ordered = [c for _, c in sorted(exact, key=lambda x: x[0])] + [c for _, c in sorted(near, key=lambda x: x[0])]
    return ordered[:top_k]
