"""Test nút "Quét lại kho". Chạy: python tests/test_rescan.py"""
import copy
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT)); os.chdir(ROOT)

import pandas as pd
import code_memory as cm
import rescan as rs

DF = pd.DataFrame([(c, n, "Cái", 10, 1000) for c, n in [
    ("03.9462", "PT may bao: Vít"), ("03.0100", "Mũi khoan thép 8.5mm"), ("03.0200", "Vòng bi 6205"), ("03.0300", "Co nhựa 27")]],
    columns=["Mã hàng", "Tên hàng", "ĐVT", "Cuối kỳ SL", "Cuối kỳ GT"])


def cand(code, name, score, tier, **k):
    return {"score": score, "ma": code, "ten": name, "dvt": "Cái", "ton": 10, "tier": tier, "ly_do": "x", "reasons": [], "don_gia_bq": 0, "data_alerts": [], **k}


def row(name, status="MỚI", code=None, new="-", note="", spec="", price=0):
    return {"stt": 1, "ten_trich_xuat": name, "ten_chuan_hoa": name, "quy_cach": spec, "trang_thai": status, "ma_vat_tu_cu": code,
            "ma_de_xuat": new, "ghi_chu": note, "don_gia": price}


def scan(items, engine, confirmed=(), df=DF):
    rs.resolve_candidates = lambda c, *a, **k: (c, None)  # chỉ kiểm tra phần quyết định; chuỗi dò có bộ test riêng
    alloc = lambda d, n, group: [f"{group}.{9500 + i}" for i in range(n)]
    return rs.rescan(items, df, None, lambda q, *a, **k: copy.deepcopy(engine.get(q.strip(), [])), None, list(confirmed), alloc)


def main():
    # Điểm 60-80 mà không chắc: nút cũ tự khớp, nay không được khớp
    it = row("Vít 9/64S40043", new="03.9467")
    scan([it], {"Vít 9/64S40043": [cand("03.9462", "PT may bao: Vít", 78, "SIMILAR_MISMATCH")]})
    assert (it["trang_thai"], it["ma_vat_tu_cu"], it["ma_de_xuat"]) == ("MỚI", None, "03.9467"), it

    # Lệch số → hỏi lại, bỏ mã tự khớp cũ
    it = row("Vòng bít 6206", "KHỚP", "03.0200", note="✓ Khớp danh mục chung mã 03.0200 (x)")
    scan([it], {"Vòng bít 6206": [cand("03.0200", "Vòng bi 6205", 90, "EXACT_MATCH")]})
    assert it["trang_thai"] == "CẦN_XÁC_NHẬN" and it["ma_vat_tu_cu"] is None, it

    # Đúng hàng → khớp, cảnh báo giá lệch; cảnh báo cũ được bỏ khi giá hết lệch
    q = "Mũi khoan thép 8.5mm"
    it = row(q, new="03.9467", price=200)
    st = scan([it], {q: [cand("03.0100", q, 100, "EXACT_MATCH", don_gia_bq=100)]})
    assert it["trang_thai"] == "KHỚP" and it["ma_de_xuat"] == "-" and "+100.0%" in it["canh_bao_gia"] and st["doi"] == 1, it
    it["don_gia"] = 100
    assert scan([it], {q: [cand("03.0100", q, 100, "EXACT_MATCH", don_gia_bq=100)]})["doi"] == 0 and "canh_bao_gia" not in it, it

    # Dòng kỹ sư đã chọn hoặc đã duyệt: không đụng tới
    for note in ("✓ Kỹ sư chọn mã kho 03.9462 (kỹ sư nhập mã)", "✓ Đã duyệt & học vào bộ nhớ kho (Mã: 03.9462)"):
        it = row(q, "KHỚP", "03.9462", note=note); before = dict(it)
        assert scan([it], {q: [cand("03.0100", q, 100, "EXACT_MATCH")]})["giu"] == 1 and it == before, it

    # Mã đã xác nhận trong bộ nhớ được dùng khi quét lại
    n = "9/64S40011 Vít"
    mem = [{"item_key": cm.item_key(n), "raw_name": n, "spec": "", "code": "03.9462", "stock_name": "PT may bao: Vít", "confirmed_at": "2026-12-23"}]
    it = row(n, new="03.9467"); scan([it], {}, mem)
    assert (it["trang_thai"], it["ma_vat_tu_cu"]) == ("KHỚP", "03.9462"), it
    # ... và xóa mục nhớ rồi quét lại thì không giữ mã đó nữa
    scan([it], {})
    assert it["trang_thai"] == "MỚI" and it["ma_vat_tu_cu"] is None, it

    # Mã AI chọn: hợp lệ thì giữ, sai cỡ thì hỏi lại
    ok, bad = row("Co nhựa 27", "KHỚP", "03.0300", note="AI khớp"), row("Co nhựa 34", "KHỚP", "03.0300", note="AI khớp")
    scan([ok, bad], {})
    assert ok["trang_thai"] == "KHỚP" and bad["trang_thai"] == "CẦN_XÁC_NHẬN", (ok, bad)

    # Mã đề xuất nay đã thuộc món khác trong kho → cấp mã khác, không trùng nhau
    a, b, c = row("Món A", new="03.0100"), row("Món B", new="03.0200"), row("Món C", new="03.9500")
    scan([a, b, c], {})
    codes = [x["ma_de_xuat"] for x in (a, b, c)]
    assert codes[2] == "03.9500" and len(set(codes)) == 3 and not set(codes) & set(DF["Mã hàng"]), codes

    # Một dòng lỗi không làm hỏng các dòng khác
    x, y = row("Lỗi"), row(q)
    def boom(query, *a, **k):
        if "Lỗi" in query: raise RuntimeError("thử")
        return [cand("03.0100", q, 100, "EXACT_MATCH")]
    st = rs.rescan([x, y], DF, None, boom, None, [], lambda d, n, group: [f"{group}.{9500 + i}" for i in range(n)])
    assert st["loi"] == 1 and x["trang_thai"] == "MỚI" and y["trang_thai"] == "KHỚP", st
    print("TẤT CẢ TEST QUÉT LẠI KHO ĐẠT")


if __name__ == "__main__":
    main()
