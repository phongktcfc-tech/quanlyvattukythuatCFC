"""Test đối chiếu theo ký hiệu vòng bi. Chạy: python tests/test_bearing_codes.py"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import pandas as pd
from auto_match_gate import check_ai_claimed_match, decide_auto_match
from bearing_codes import bearing_candidates, parse, query_designation


def master(*rows):
    return pd.DataFrame([{"Mã hàng": c, "Tên hàng": n, "ĐVT": "Cái", "Cuối kỳ SL": s, "Cuối kỳ GT": s * 1000} for c, n, s in rows])


KHO = master(
    ("A608", "Vòng bi 608", 10), ("A6203", "Vòng bi 6203 ZZ", 640), ("A6211", "Vòng bi 6211ZZ", 5), ("A6312", "Vòng bi 6312", 0),
    ("A6202", "Vòng bi 6202", 1), ("A6202Z", "Vòng bi 6202 ZZ", 3), ("A30203J", "Vòng bi 30203J", 2), ("A30207", "Vòng bi 30207", 4),
    ("A22224KE", "Vòng bi 22224KE", 4), ("AUCP213", "Gối đỡ UCP213", 0), ("AUCFC207", "Gối đỡ UCFC  207", 20),
    ("AUC207", "Vòng bi  UC 207", 30), ("AG22236", "Gối đỡ vòng bi 22236", 8), ("ABANH", "Bánh xe 300 + vòng bi 6206", 10),
    ("ADAU", "Dầu DO 0.05%S", 5),
)


def decide(code, t_chuan="", qc=""):
    c = bearing_candidates(code, t_chuan, qc, KHO)
    assert c is not None, f"{code}: không được nhận là vòng bi"
    return (decide_auto_match(code, c[0] if c else None)[0], c[0]["ma"] if c else None, c)


def main():
    assert parse("Vòng bi NSK 6303DDUC3")["base"] == "6303" and parse("Vòng bi NSK 6303DDUC3")["seal"] == "RS"
    assert parse("Gối đỡ UCFC  207")["prefix"] == "UCFC"

    # đúng cỡ → khớp
    for code, want in [("608Z", "A608"), ("6203", "A6203"), ("6211ZZ", "A6211"), ("6312ZZ", "A6312"), ("UCFC207", "AUCFC207"),
                       ("30203", "A30203J"), ("6202", "A6202"), ("6202ZZ", "A6202Z")]:
        d, ma, _ = decide(code, f"Vòng bi {code}")
        assert (d, ma) == ("KHỚP", want), f"{code}: {d} {ma}, mong {want}"

    # cùng cỡ nhưng khác hậu tố → kỹ sư xác nhận
    for code, want in [("6211-2RS", "A6211"), ("22224", "A22224KE")]:
        d, ma, _ = decide(code, f"Vòng bi {code}")
        assert (d, ma) == ("CẦN_XÁC_NHẬN", want), f"{code}: {d} {ma}"

    # khác cỡ / khác kiểu → MỚI, gợi ý cùng dòng, không bao giờ gợi ý vật tư khác loại
    for code, top in [("30208J", "A30207"), ("UC213", "AUCP213"), ("6212", None)]:
        d, ma, c = decide(code, f"Vòng bi {code}")
        assert d == "MỚI", f"{code}: {d} {ma}"
        assert top is None or ma == top, f"{code}: gợi ý đầu {ma}, mong {top}"
        assert not {"ADAU", "ABANH", "AG22236"} & {x["ma"] for x in c}

    # không phải vòng bi → để cách dò thường
    for t in ["Mũi khoan 8.5mm", "Đá cắt sắt 100mm", "Phớt chắn mỡ 6205", "Bánh xe 300 + vòng bi 6206", "Điện trở 220V 150W",
              "Ống thép phi 600", "Sơn EP 170PTA 2260", "Bulong M8x60"]:
        assert query_designation(t) is None, f"{t}: bị nhận nhầm là vòng bi"

    # mã AI tự chọn
    names = dict(zip(KHO["Mã hàng"], KHO["Tên hàng"]))
    assert check_ai_claimed_match("Vòng bi 6312ZZ", "A6312", names)[0]
    assert not check_ai_claimed_match("Vòng bi 6212ZZ", "A6211", names)[0], "AI khớp khác cỡ phải bị chặn"
    print("TẤT CẢ TEST KÝ HIỆU VÒNG BI ĐẠT")


if __name__ == "__main__":
    main()
