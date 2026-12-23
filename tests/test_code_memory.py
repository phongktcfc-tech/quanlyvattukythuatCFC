"""Test bộ nhớ mã đã xác nhận. Chạy: python tests/test_code_memory.py"""
import os
import sqlite3
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT)); os.chdir(ROOT)

import pandas as pd
import code_memory as cm
from auto_match_gate import decide_auto_match
from persistent_store import merge_sqlite

DF = pd.DataFrame([(c, n, "Cái", 10, 1000) for c, n in [
    ("03.9462", "PT may bao: Vít"), ("03.9464", "PT may bao: Bàn đưa"), ("03.9463", "PT may bao: Cầu răng cưa may bao"),
    ("03.1409", "Tê D60"), ("03.9398", "Phốt chắn dầu 135*170*12"), ("03.9438", "Vòng bi 6203"), ("03.1359", "Van nhựa 27")]],
    columns=["Mã hàng", "Tên hàng", "ĐVT", "Cuối kỳ SL", "Cuối kỳ GT"])
OTHER = [{"ma": "02.1635", "ten": "Vis M5x40", "score": 30, "tier": "SIMILAR_MISMATCH", "reasons": []}]


def ask(db, name, spec="", df=DF):
    c = cm.recall(list(OTHER), name, spec, cm.load(db), df)
    return decide_auto_match(name, c[0], strict_exact=True)[0], c[0]["ma"]


def main():
    with tempfile.TemporaryDirectory() as t:
        db = Path(t) / "m.db"
        assert ask(db, "9/64S40011 Vít") == ("MỚI", "02.1635"), "chưa xác nhận thì không đổi gì"
        cm.save(db, "9/64S40011 Vít", "9/64S40011", "03.9462", "PT may bao: Vít")
        assert ask(db, "9/64S40011 Vít", "9/64S40011") == ("KHỚP", "03.9462")
        assert ask(db, "9/64s40011  VÍT", "khác chữ") == ("KHỚP", "03.9462"), "khác hoa/thường, dấu cách vẫn nhận"
        assert ask(db, "9/64S40043 Vít")[1] == "02.1635", "vít số hiệu khác không được ăn theo"

        cm.save(db, "244111 Bàn đưa", "", "03.9464", "PT may bao: Bàn đưa")
        assert ask(db, "244111 Bản đưa") == ("KHỚP", "03.9464"), "sai dấu nhưng cùng số hiệu"
        assert ask(db, "244111 Răng cưa") == ("CẦN_XÁC_NHẬN", "03.9464"), "cùng số hiệu, khác tên → hỏi lại"

        cm.save(db, "T thép đúc Ø60 x 6,35 SCH80", "", "03.1409", "Tê D60")
        assert ask(db, "T thép đúc phi 60x6.35 SCH80") == ("KHỚP", "03.1409"), "Ø = phi, dấu phẩy = dấu chấm"
        assert ask(db, "T thép đúc Ø49 x 5,08 SCH80")[1] == "02.1635", "khác cỡ không dùng lại"

        cm.save(db, "Phốt chắn dầu 40*65*10", "", "03.9398", "Phốt chắn dầu 135*170*12")
        assert ask(db, "Phốt chắn dầu 40*65*10")[0] == "CẦN_XÁC_NHẬN", "mã xác nhận lệch thông số vẫn phải hỏi"

        cm.save(db, "Bạc đạn", "6203", "03.9438", "Vòng bi 6203")
        assert ask(db, "Bạc đạn", "6203") == ("KHỚP", "03.9438")
        assert ask(db, "Bạc đạn", "6204")[1] == "02.1635", "số nằm ở quy cách cũng phải so"
        assert cm.item_key("Bulon M10x16") != cm.item_key("Bulon M16x10"), "thứ tự kích thước có nghĩa"

        cm.save(db, "Van 2 đầu rắc nhựa", "DN20", "03.1359", "Van nhựa 27")
        assert ask(db, "Van 2 đầu rắc nhựa", "DN50")[0] == "CẦN_XÁC_NHẬN", "quy cách khác lần trước"

        renamed = DF.replace("PT may bao: Vít", "Đèn chiếc lá 200W")
        assert ask(db, "9/64S40011 Vít", df=renamed) == ("CẦN_XÁC_NHẬN", "03.9462"), "ERP đổi tên mã → hỏi lại"
        assert ask(db, "9/64S40011 Vít", df=DF[DF["Mã hàng"] != "03.9462"])[1] == "02.1635", "mã không còn trong kho"

        cm.save(db, "9/64S40011 Vít", "", "03.9463", "PT may bao: Cầu răng cưa may bao")
        assert ask(db, "9/64S40011 Vít")[1] == "03.9463", "xác nhận lại thì ghi đè"

        remote = db.read_bytes()
        cm.forget(db, cm.item_key("9/64S40011 Vít"))
        merge_sqlite(db, remote)
        assert ask(db, "9/64S40011 Vít")[1] == "02.1635", "mục đã xóa không sống lại sau khi đồng bộ"

        fresh = Path(t) / "cloud.db"
        sqlite3.connect(fresh).close()
        merge_sqlite(fresh, db.read_bytes())
        assert len(cm.load(fresh)) == len(cm.load(db)), "đồng bộ sang máy mới giữ đủ mục nhớ"
    print("TẤT CẢ TEST BỘ NHỚ MÃ ĐẠT")


if __name__ == "__main__":
    main()
