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
]


def main():
    a._init()
    for q, allowed, top in CASES:
        d, c = a.pipeline(q)
        assert d in allowed, f"{q}: quyết định {d}, cho phép {allowed}"
        assert c and c[0]["ma"] == top, f"{q}: đứng đầu {c[0]['ma'] if c else None}, mong {top}"
        scores = [x["score"] for x in c]
        assert scores == sorted(scores, reverse=True), f"{q}: danh sách gợi ý không xếp theo điểm {scores}"

    # AI tự chọn mã sai loại / sai cỡ phải bị chặn
    names = dict(zip(a._CTX["df"]["Mã hàng"], a._CTX["df"]["Tên hàng"]))
    ok, why = check_ai_claimed_match("Van góc DN50 DN50 (Phi 60)", "03.4583", names)  # 03.4583 là Van bi
    assert not ok, "Van góc không được khớp Van bi"
    assert check_ai_claimed_match("Van bi tay gạt inox M60 DN50, 2 inch, phi 60", "03.4583", names)[0], "Van bi đúng phải qua"
    assert check_ai_claimed_match("Đá cắt sắt Ø100 Phi 100", "02.1284", names)[0]
    print("TẤT CẢ TEST DÒNG PHIẾU THẬT ĐẠT")


if __name__ == "__main__":
    main()
