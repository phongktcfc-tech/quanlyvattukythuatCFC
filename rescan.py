# -*- coding: utf-8 -*-
"""
QUÉT LẠI KHO CHO PHIẾU ĐANG MỞ (module độc lập, nút "Quét lại kho" ở tab Đổi mã).

Dùng đúng chuỗi dò và cổng chống khớp nhầm như lúc quét phiếu, nên quét lại ngay thì kết quả không đổi;
chỉ khác khi tồn kho hoặc bộ nhớ mã đã thay đổi. Dòng kỹ sư đã tự chọn mã hoặc đã duyệt mã mới được giữ nguyên.
"""
from typing import Any, Callable, Dict, List

import code_memory
from auto_match_gate import check_ai_claimed_match, decide_auto_match, extract_spec_numbers
from worker_language import resolve_candidates

ENGINEER_NOTES = ("✓ Kỹ sư chọn mã kho", "✓ Đã duyệt & học vào bộ nhớ kho")
_GROUP_02 = ("xi măng", "cát", "đá 1*", "đá 4*", "gạch", "vôi bột", "bê tông tươi")


def _code(value: Any) -> str:
    s = str(value or "").strip()
    return "" if s in ("null", "-", "None") else s


def _suggestions(cands: List[Dict[str, Any]]) -> str:
    lines = []
    for c in cands:
        ly_do = f" [{c['ly_do']}]" if c.get("ly_do") else ""
        alert = f" {' '.join(c.get('data_alerts') or [])}" if c.get("data_alerts") else ""
        price = f" | BQ: {c['don_gia_bq']:,.0f}đ" if c.get("don_gia_bq", 0) > 0 else ""
        lines.append(f"• [{c['score']}%] {c['ma']}: {c['ten']} (Tồn: {c['ton']}{price}{alert}{ly_do})")
    return "\n".join(lines) if lines else "Không có mã tương tự"


def _no_code(it: Dict[str, Any], status: str, note: str) -> None:
    it.update(trang_thai=status, ma_vat_tu_cu=None, ten_trong_kho="-", ton_kho=0, ma_de_xuat="-", ghi_chu=note)
    it.pop("canh_bao_gia", None)


def rescan(items: List[Dict[str, Any]], df_master, corpus, get_candidates: Callable, matcher,
           confirmed: List[Dict[str, Any]], allocate: Callable) -> Dict[str, int]:
    """Cập nhật trực tiếp các dòng trong `items`. Trả về số dòng đổi kết quả / giữ nguyên vì kỹ sư đã chọn / lỗi."""
    name_by_code = dict(zip(df_master["Mã hàng"].astype(str).str.strip(), df_master["Tên hàng"].astype(str)))
    used = {_code(it.get("ma_de_xuat")) for it in items} | set(name_by_code)
    stats = {"doi": 0, "giu": 0, "loi": 0}

    def new_code(group: str) -> str:
        code = next(c for c in allocate(df_master, len(used - set(name_by_code)) + 1, group=group) if c not in used)
        used.add(code)
        return code

    for it in items:
        if str(it.get("ghi_chu") or "").startswith(ENGINEER_NOTES):
            stats["giu"] += 1
            continue
        before = (it.get("trang_thai"), _code(it.get("ma_vat_tu_cu")), _code(it.get("ma_de_xuat")))
        try:
            _rescan_one(it, df_master, corpus, get_candidates, matcher, confirmed, name_by_code, new_code)
        except Exception as e:
            print(f"[rescan] dòng {it.get('stt')} lỗi, giữ kết quả cũ: {e}")
            stats["loi"] += 1
            continue
        stats["doi"] += before != (it.get("trang_thai"), _code(it.get("ma_vat_tu_cu")), _code(it.get("ma_de_xuat")))
    return stats


def _rescan_one(it, df_master, corpus, get_candidates, matcher, confirmed, name_by_code, new_code) -> None:
    raw, std, spec = (str(it.get(k) or "") for k in ("ten_trich_xuat", "ten_chuan_hoa", "quy_cach"))
    search = f"{raw} {spec}".strip()
    gate_text = raw if extract_spec_numbers(raw) else search
    try:
        price = float(it.get("don_gia", 0) or 0)
    except (TypeError, ValueError):
        price = 0.0

    cands = get_candidates(search, corpus, top_k=5, input_price=price)
    cands, _ = resolve_candidates(cands, raw, std, spec, df_master, matcher, input_price=price, top_k=5)
    cands = code_memory.recall(cands, raw, spec, confirmed, df_master, top_k=5)
    best = cands[0] if cands else None
    decision, why = decide_auto_match(gate_text, best, strict_exact=True)
    it["candidates"] = cands
    it["goi_y_tuong_duong"] = _suggestions(cands)

    note, held = str(it.get("ghi_chu") or ""), _code(it.get("ma_vat_tu_cu"))
    # Mã do AI đọc phiếu chọn (không phải do cách dò tìm ra) thì kiểm tra lại như lúc quét phiếu
    ai_claim = it.get("trang_thai") == "KHỚP" and held and not note.startswith(
        (f"✓ Khớp mã kho {held} (", f"✓ Khớp danh mục chung mã {held} ("))

    generic_ok = False
    if best and best.get("tier") == "GENERIC_MATCH" and best.get("score", 0) >= 65 and decision == "KHỚP":
        name, words = (s.lower().replace(",", ".").replace("*", "x") for s in (best.get("ten", ""), search))
        generic_ok = any(w in name for w in words.split() if len(w) >= 3)

    if best and decision == "CẦN_XÁC_NHẬN" and not ai_claim:
        _no_code(it, "CẦN_XÁC_NHẬN", f"⚠️ CẦN XÁC NHẬN: {why}")
    elif best and (generic_ok or (best.get("tier") == "EXACT_MATCH" and best.get("score", 0) >= 85 and decision == "KHỚP")):
        label = "Khớp tương đương quy cách" if generic_ok else best.get("ly_do", "Trùng khớp quy cách kỹ thuật")
        alert = f" {' '.join(best['data_alerts'])}" if best.get("data_alerts") else ""
        it.update(trang_thai="KHỚP", ma_vat_tu_cu=best["ma"], ten_trong_kho=best["ten"], ton_kho=best["ton"], ma_de_xuat="-",
                  ghi_chu=f"✓ Khớp mã kho {best['ma']} ({label}){alert}")
        it.pop("canh_bao_gia", None)
        avg = best.get("don_gia_bq", 0) or 0
        if price > 0 and avg > 0:
            diff = round((price - avg) / avg * 100, 1)
            if abs(diff) >= 20:
                it["canh_bao_gia"] = f"⚠️ Giá lệch {'+' if diff > 0 else ''}{diff}% (Xuất: {price:,.0f}đ vs BQ: {avg:,.0f}đ)"
                it["ghi_chu"] += f" | {it['canh_bao_gia']}"
    elif ai_claim:
        ok, ai_why = check_ai_claimed_match(gate_text, held, name_by_code)
        if not ok:
            _no_code(it, "CẦN_XÁC_NHẬN", f"⚠️ CẦN XÁC NHẬN: {ai_why}")
    elif it.get("trang_thai") == "CẦN_XÁC_NHẬN" and "AI chọn" in note:
        pass  # AI từng chọn mã không hợp lệ và vẫn chưa dò ra mã nào → vẫn để kỹ sư xem
    else:
        proposed = _code(it.get("ma_de_xuat")) if it.get("trang_thai") == "MỚI" else ""
        keep = proposed and proposed not in name_by_code
        if not keep:  # chưa có mã đề xuất, hoặc mã đó nay đã thuộc về món khác trong kho
            text = f"{raw} {std} {spec}".lower()
            proposed = new_code("02" if any(w in text for w in _GROUP_02) else "03")
            _no_code(it, "MỚI", f"Chưa có trong kho. Đề xuất cấp mã mới {proposed}")
            it["ma_de_xuat"] = proposed
        if best and best.get("tier") == "GENERIC_MATCH":
            it["ghi_chu"] = f"Chưa có quy cách chính xác trong kho. Đề xuất mã mới {proposed} (Gợi ý tương tự: {best['ma']} - {best['ten']})"
