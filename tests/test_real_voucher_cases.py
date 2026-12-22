"""Hồi quy từ các dòng phiếu THẬT đã xử lý trên Cloud (tháng 12/2026). Chạy: python tests/test_real_voucher_cases.py"""
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.chdir(ROOT)

import tests.audit_groups as a
from auto_match_gate import check_ai_claimed_match

# (dòng phiếu, quyết định cho phép, mã phải đứng đầu danh sách gợi ý)
CASES = [
    ("Co hàn thép đúc SCH40 - DN20", ("KHỚP", "CẦN_XÁC_NHẬN"), "03.6684"),   # DN20 = phi 27
    ("Tê hàn thép đúc SCH40 - DN20", ("KHỚP", "CẦN_XÁC_NHẬN"), "03.5577"),
    ("Mặt bích thép PN16 - DN25", ("KHỚP", "CẦN_XÁC_NHẬN"), "03.5872"),
    ("Van bi INOX tay gạt DN20 nối ren", ("KHỚP", "CẦN_XÁC_NHẬN", "MỚI"), "03.7216"),
    ("244111 Bản đưa", ("CẦN_XÁC_NHẬN",), "02.0695"),                           # trùng số hiệu phụ tùng
    ("243102 Mũi thùa", ("CẦN_XÁC_NHẬN",), "03.1045"),
    ("Cờ lê vòng miệng 13", ("CẦN_XÁC_NHẬN",), "03.0312"),
    ("Đá cắt sắt Ø100", ("KHỚP",), "02.1284"),
    ("Cáp thép Ø10", ("KHỚP",), "03.6252"),
    ("Vòng bi 6312ZZ", ("KHỚP",), "03.1880"),
    # Đơn PO-261210-01: cỡ ống thật / inch, "chuyển" = giảm, đồ thép ≠ đồ nhựa
    ("Ống thép đúc đen SCH80 60,3x5,54mm cán nóng, cây 6m", ("CẦN_XÁC_NHẬN",), "03.3493"),
    ("Ống thép đúc đen SCH80 33,4x4,55mm cán nóng, cây 6m", ("CẦN_XÁC_NHẬN",), "03.2609"),
    ("Ống thép đúc đen SCH80 21,3x3,73mm cán nóng, cây 6m", ("CẦN_XÁC_NHẬN",), "03.2929"),
    ("Chuyển thép đúc Ø90/60 SCH80", ("CẦN_XÁC_NHẬN",), "03.7037"),
    ("Chuyển thép đúc Ø34/21 SCH80", ("CẦN_XÁC_NHẬN",), "03.1428"),
    ('Mặt bích 1/2" Ansi#300', ("CẦN_XÁC_NHẬN",), "03.1337"),
    ('Mặt bích 1.1/2" Ansi#300', ("CẦN_XÁC_NHẬN",), "03.7010"),
    ("Co thép đúc Ø49 dày 5,08mm SCH80", ("MỚI",), "03.7156"),               # kho là SCH40: chỉ gợi ý
]
# Kho chỉ có đồ nhựa / khác cỡ → phải báo MỚI và không gợi ý đồ nhựa
NEW_ITEMS = ['Mặt bích 2" Ansi#300 thép DN50', "Chuyển thép đúc Ø60/49 SCH80", "Co thép đúc Ø60 dày 6,35mm SCH80",
             "T thép đúc Ø60/34 dày 6,35mm SCH80", 'Van bi Inox ren 1" NPT 1000Psi']


def main():
    a._init()
    for q, allowed, top in CASES:
        d, c = a.pipeline(q)
        assert d in allowed, f"{q}: quyết định {d}, cho phép {allowed}"
        assert c and c[0]["ma"] == top, f"{q}: đứng đầu {c[0]['ma'] if c else None}, mong {top}"
        scores = [x["score"] for x in c]
        assert scores == sorted(scores, reverse=True), f"{q}: danh sách gợi ý không xếp theo điểm {scores}"

    for q in NEW_ITEMS:
        d, c = a.pipeline(q)
        assert d == "MỚI", f"{q}: quyết định {d}, mong MỚI"
        assert c, f"{q}: mất hết gợi ý"
        assert not any("nhựa" in x["ten"].lower() or " bm " in x["ten"].lower() for x in c), f"{q}: gợi ý đồ nhựa {[x['ten'] for x in c]}"

    # Tên AI chuẩn hóa không được làm tự khớp vào mã kho không ghi vật liệu (đơn PO-261210-01 dòng 2)
    from worker_language import resolve_candidates
    from auto_match_gate import decide_auto_match
    c, _ = resolve_candidates([], "T thép đúc Ø60 x 6,35 SCH80", "Tê thép đúc SCH80", "Ø60 x 6.35mm SCH80", a._CTX["df"], a._CTX["cls"])
    assert decide_auto_match("T thép đúc Ø60 x 6,35 SCH80", c[0], strict_exact=True)[0] != "KHỚP", "Tê D60 không ghi vật liệu, không được tự khớp"

    # AI tự chọn mã sai loại / sai cỡ phải bị chặn
    names = dict(zip(a._CTX["df"]["Mã hàng"], a._CTX["df"]["Tên hàng"]))
    ok, why = check_ai_claimed_match("Van góc DN50 DN50 (Phi 60)", "03.4583", names)  # 03.4583 là Van bi
    assert not ok, "Van góc không được khớp Van bi"
    assert check_ai_claimed_match("Van bi tay gạt inox M60 DN50, 2 inch, phi 60", "03.4583", names)[0], "Van bi đúng phải qua"
    assert not check_ai_claimed_match("T thép đúc Ø60 x 6,35 SCH80", "03.1409", names)[0], "AI chọn Tê D60 cho tê thép SCH80 phải bị chặn"
    assert check_ai_claimed_match("Đá cắt sắt Ø100 Phi 100", "02.1284", names)[0]
    print("TẤT CẢ TEST DÒNG PHIẾU THẬT ĐẠT")


if __name__ == "__main__":
    main()
