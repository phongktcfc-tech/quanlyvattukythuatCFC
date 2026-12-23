"""Test tên món hàng, kiểu van và khổ tấm/lưới. Chạy: python tests/test_item_noun_valve_size.py"""
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT)); os.chdir(ROOT)

import pandas as pd
import name_index as ni
from auto_match_gate import check_ai_claimed_match

NAMES = {"03.9101": "Cầu dao điện 100A", "03.9463": "PT may bao: Cầu răng cưa may bao", "03.6469": "Cây răng M 24",
         "03.0729": "Đá mài fi 10", "03.6252": "Cáp thép 10mm", "03.8516": "Nối PU khí nén phi 10", "03.1359": "Van nhựa 27",
         "03.7798": "Van cầu Inox DN 25 - phi 34", "03.9453": "Lưới inox 2mm lỗ 3mm khổ 1m0x1m2", "03.9454": "Lưới inox 2mm lỗ 5mm khổ 1m0x1m2",
         "03.0689": "Thép tấm 8ly (1,5x6)m", "03.9370": "MÁY KHOAN TỪ DX-120X", "03.9429": "Mỏ cắt", "03.1987": "Than máy mài",
         "03.9371": "Ống nối cốt đồng"}
DF = pd.DataFrame([(c, n, "Cái", 10, 1000) for c, n in NAMES.items()], columns=["Mã hàng", "Tên hàng", "ĐVT", "Cuối kỳ SL", "Cuối kỳ GT"])


def ask(name, std="", spec="", engine=None):
    """Kết quả cho dòng phiếu; engine = mã mà cách dò cũ định tự khớp."""
    e = [{"ma": engine, "ten": NAMES[engine], "score": 95, "tier": "EXACT_MATCH", "ton": 10}] if engine else []
    c = ni.refine(name, std, spec, e, bool(e), DF)
    return (c[0]["ma"], c[0].get("verdict", ("KHỚP",))[0]) if c else ("", "MỚI")


def main():
    # Khác món hàng: không khớp, không hỏi "có phải mã này không", kể cả khi cách dò cũ định tự khớp
    for name, std, wrong in [("Ròng rọc treo cáp 10li", "Ròng rọc treo cáp", "03.6252"), ("Mỏ lết răng 24Inch", "Mỏ lết răng", "03.6469"),
                             ("Máy mài góc 100mm Makita", "Máy mài góc", "03.0729"), ("Nối T khí nén PU Ø10", "T nối khí nén PU", "03.8516")]:
        assert ask(name, std)[1] == "MỚI", (name, ask(name, std))
        assert ask(name, std, engine=wrong) != (wrong, "KHỚP"), name
    # Đúng món thì được đưa lên đầu để kỹ sư xác nhận
    assert ask("CẦU RĂNG CƯA MAY BAO NEWLONG", "Răng cưa máy may bao Newlong", "HH100") == ("03.9463", "CẦN_XÁC_NHẬN")
    assert ask("Mỏ cắt", "Mỏ cắt Plasma", "Dùng cho máy CUT120") == ("03.9429", "CẦN_XÁC_NHẬN")
    assert ask("Chổi than máy mài Bosch", "Chổi than") == ("03.1987", "CẦN_XÁC_NHẬN")
    # Tên kho không ghi cỡ mà phiếu có: hỏi lại, không tự khớp
    assert ask("Ống nối cốt đồng GG-GTY-50", "Đầu cốt đồng") == ("03.9371", "CẦN_XÁC_NHẬN")

    # Van: kiểu van chỉ có ở một bên thì phải hỏi lại
    assert ask("Van nhựa 1 chiều Ø27", "Van một chiều nhựa", engine="03.1359") == ("03.1359", "CẦN_XÁC_NHẬN")
    assert ask("Van nhựa Ø27", engine="03.1359") == ("03.1359", "KHỚP")
    assert not check_ai_claimed_match("Van nhựa 1 chiều Ø27", "03.1359", NAMES)[0]

    # Khổ tấm, lưới: các cách ghi là một
    nums = lambda t: sorted(ni.tokens(t)[1].elements())
    for a, b in [("Lưới khổ 1m0x1m2", "Lưới (1200 x 1000)mm"), ("Lưới 1,2m*1,0m", "Lưới 120x100cm"), ("Thép tấm 8ly (1,5x6)m", "Tol 8ly 1500x6000"),
                 ("Lưới khổ (1 x 2)m", "Lưới 1mx2m")]:
        assert nums(a) == nums(b), (a, nums(a), b, nums(b))
    # ... còn mét vuông, chiều dài cây thép và quy cách 3 số thì giữ nguyên
    for t in ("vải 1m2", "thép ống phi 34 x 6m", "co lên 200*100*1.2m", "đà composite 75x75x2.4m"):
        assert ni._sheet_size(t) == t, ni._sheet_size(t)
    for lo, code in (("3", "03.9453"), ("5", "03.9454")):
        assert ask(f"Lưới INOX 304 dây 2mm lỗ {lo}mm - 1200x1000mm", "Lưới inox 304", engine=code) == (code, "KHỚP")
        assert ask(f"Lưới INOX 304 dây 2mm lỗ {lo}mm - 1200x1000mm", "Lưới inox 304")[0] == code
    assert ask("Lưới INOX dây 2mm lỗ 3mm - 1200x2000mm", engine="03.9453")[1] != "KHỚP"  # khác khổ
    assert ask("Tol 8ly 1.5 x 6m", "Tấm thép đen", "8mm x 1.5m x 6m")[0] == "03.0689"
    print("TẤT CẢ TEST TÊN MÓN HÀNG, VAN, KHỔ TẤM ĐẠT")


if __name__ == "__main__":
    main()
