"""ฟีเจอร์ 1.3.0: ตรวจคุณภาพข้อมูล, แนะนำคู่ที่อาจเป็นคนเดียวกัน, เทียบไฟล์สองรุ่น, สรุปตามกลุ่ม,
เปิดไฟล์ Excel ที่มีรหัสผ่าน, ตัวเขียน Excel แบบเร็ว"""
import os
import zipfile

import openpyxl
import polars as pl
import pytest

from arunlab_merge import engine as E


def S(**cols):
    return pl.DataFrame({k: pl.Series(v, dtype=pl.String) for k, v in cols.items()})


def tid(first12: str) -> str:
    """เลขเฉพาะ 13 หลักที่หลักตรวจสอบถูกต้อง (ข้อมูลสมมติ)"""
    s = sum(int(d) * (13 - i) for i, d in enumerate(first12))
    return first12 + str((11 - s % 11) % 10)


GOOD = [tid(f"1100{n:08d}") for n in range(1, 8)]


# ---------- ตรวจคุณภาพข้อมูล
def test_quality_report_finds_problems():
    bad_check = GOOD[0][:-1] + str((int(GOOD[0][-1]) + 1) % 10)
    a = S(PID=[GOOD[1], bad_check, "12345", None, "1.10000000001E+12", GOOD[2], GOOD[3], "11000000x0011"],
          DATE=["05/01/2569", "31/02/2569", "2026-01-05", "ไม่ทราบ", "05/01/2569", "05/01/2569", "05/01/2569",
                "05/01/2569"])
    b = S(CID=GOOD[1:4], D=["2026-01-05"] * 3)
    st = E.MergeSettings([E.KeyPair("PID", "CID", "digits"), E.KeyPair("DATE", "D", "date")], "left", quality=True)
    r = E.merge(a, b, st)
    q = r.quality
    probs = set(zip(q["ลำดับแถวข้อมูล"].to_list(), q["ปัญหา"].to_list()))
    assert (2, "เลขตรวจสอบ (หลักที่ 13) ไม่ถูกต้อง อาจพิมพ์ผิด") in probs
    assert (3, "ความยาวไม่ใช่ 13 หลัก") in probs
    assert (4, "ค่าว่าง (จับคู่ไม่ได้)") in probs
    assert (5, "เป็นตัวเลขแบบ E+ (Excel อาจทำให้หลักท้ายหายไปแล้ว)") in probs
    assert (8, "มีตัวอักษรปนอยู่ในเลข") in probs
    assert (2, "อ่านเป็นวันที่ไม่ได้") in probs and (4, "อ่านเป็นวันที่ไม่ได้") in probs
    assert not any(row == 1 for row, _ in probs)            # แถวที่ถูกต้องไม่ถูกรายงาน
    assert r.stats["quality_issues"] == q.height and "ปัญหาข้อมูล" in dict(E.excel_sheets(r))


def test_quality_off_by_default():
    r = E.merge(S(PID=["1"]), S(CID=["1"]), E.MergeSettings([E.KeyPair("PID", "CID")], "left"))
    assert r.quality is None and r.suggestions is None and r.groups is None


# ---------- แนะนำคู่ที่อาจเป็นคนเดียวกัน
def test_suggest_typo_and_transposition_and_names():
    x = GOOD[4]
    typo = x[:6] + str((int(x[6]) + 1) % 10) + x[7:]
    swap = x[:3] + x[4] + x[3] + x[5:]
    a = S(PID=[GOOD[0], typo, swap if x[3] != x[4] else GOOD[5], "9999999999999"], NAME=["ก", "ข", "ค", "ง"])
    b = S(CID=[GOOD[0], x], INS=["UCS", "OFC"])
    r = E.merge(a, b, E.MergeSettings([E.KeyPair("PID", "CID")], "left", suggest=True))
    sg = r.suggestions
    reasons = dict(zip(sg["แถวใน A"].to_list(), sg["เหตุผล"].to_list()))
    assert reasons[2] == "เลขต่างกัน 1 หลัก (หลักที่ 7)"
    if x[3] != x[4]:
        assert reasons[3].startswith("เลขสลับที่กัน")
    assert 4 not in reasons and 1 not in reasons                   # แถวที่จับคู่ได้แล้ว / ไม่ใกล้เลย
    assert set(sg["แถวใน B"].to_list()) == {2}
    assert "A: PID" in sg.columns and "B: INS" in sg.columns
    # ผลจับคู่จริงไม่เปลี่ยน (ไม่รวมให้เอง)
    assert r.stats["matched_a"] == 1

    a2 = S(NAME=["นาย สมชาย ใจดี", "สมหญิง รักดี"], DOB=["1990-01-01", "1985-05-05"])
    b2 = S(N=["สมชาย ใจดีย์", "สมศรี มีสุข"], D=["1990-01-01", "1985-05-05"])
    r2 = E.merge(a2, b2, E.MergeSettings([E.KeyPair("NAME", "N", "name"), E.KeyPair("DOB", "D", "date")], "left",
                                         suggest=True))
    assert r2.suggestions.height == 1 and r2.suggestions["เหตุผล"][0].startswith("ชื่อคล้ายกัน")


def test_suggest_date_swap():
    a = S(PID=["1", "2"], D=["05/01/2569", "10/02/2569"])
    b = S(CID=["1", "2"], D2=["2026-01-05", "2026-10-02"])
    r = E.merge(a, b, E.MergeSettings([E.KeyPair("PID", "CID"), E.KeyPair("D", "D2", "date")], "left", suggest=True))
    assert r.suggestions["เหตุผล"].to_list() == ["วันกับเดือนสลับกัน"]


def test_suggest_skips_special_keys():
    a, b = S(N=["สมชาย"]), S(N=["สมหญิง"])
    r = E.merge(a, b, E.MergeSettings([E.KeyPair("N", "N", "fuzzy", threshold=95)], "left", suggest=True))
    assert any("key แบบพิเศษ" in w for w in r.warnings)


# ---------- สรุปตามกลุ่ม
def test_group_summary_by_column_and_month():
    a = S(PID=["1", "2", "3", "4"], HCODE=["10670", "10670", "10671", None],
          DATE=["05/01/2569", "20/01/2569", "03/02/2569", "04/02/2569"], AMT=["10", "20", "30", "40"])
    b = S(CID=["1", "3"], PAID=["10", "31"])
    st = E.MergeSettings([E.KeyPair("PID", "CID")], "left", group_by="HCODE", compares={"PAID": "AMT"})
    g = E.merge(a, b, st).groups
    rows = {r[0]: r for r in g.iter_rows()}
    assert rows["10670"][1:4] == (2, 1, 1) and rows["10671"][1:5] == (1, 1, 0, 1)
    assert rows["(ว่าง)"][1] == 1 and rows["รวม"][1:3] == (4, 2) and rows["รวม"][-1] == 50.0
    st.group_by = "DATE"
    g2 = E.merge(a, b, st).groups
    assert g2.columns[0] == "เดือน (DATE)" and g2[g2.columns[0]].to_list() == ["2026-01", "2026-02", "รวม"]


# ---------- เทียบไฟล์สองรุ่น
def test_compare_versions():
    old = S(PID=["1", "2", "3", "4"], NAME=["ก", "ข", "ค", "ง"], AMT=["100", "200", "300", "400"],
            D=["05/01/2569", "06/01/2569", "07/01/2569", "08/01/2569"])
    new = S(PID=["1", "2", "3", "5"], NAME=["ก", "ข", "คค", "จ"], AMT=["100.00", "250", "300", "500"],
            D=["2026-01-05", "2026-01-06", "2026-01-07", "2026-01-09"], NOTE=["x", "y", "z", "w"])
    st = E.MergeSettings([E.KeyPair("PID", "PID")], "versions")
    r = E.merge(old, new, st)
    s = r.stats
    assert (s["added"], s["removed"], s["changed"], s["same"]) == (1, 1, 2, 1)
    st_col = r.status_col
    by = dict(zip(r.result["PID"].to_list(), r.result[st_col].to_list()))
    assert by == {"1": "เหมือนเดิม", "2": "ค่าเปลี่ยน", "3": "ค่าเปลี่ยน", "4": "หายไป", "5": "เพิ่มใหม่"}
    row2 = r.result.filter(pl.col("PID") == "2").row(0, named=True)
    assert row2["AMT"] == "250" and row2["คอลัมน์ที่เปลี่ยน"] == "AMT" and "AMT: 200 → 250" in row2["ค่าเดิม → ค่าใหม่"]
    assert r.mismatch_mask.columns == ["NAME", "AMT", "D"]   # วันที่ต่างรูปแบบแต่วันเดียวกัน = ไม่เปลี่ยน
    names = [n for n, _ in E.excel_sheets(r)]
    assert names == ["ผลลัพธ์", "ค่าเปลี่ยน", "เพิ่มใหม่", "หายไป"]
    assert any("NOTE" in w for w in r.warnings)


def test_compare_versions_needs_common_columns():
    with pytest.raises(E.MergeError, match="ไม่มีคอลัมน์ชื่อเดียวกัน"):
        E.merge(S(PID=["1"], A=["x"]), S(ID=["1"], B=["y"]), E.MergeSettings([E.KeyPair("PID", "ID")], "versions"))


def test_versions_excel_colors(tmp_path):
    old = S(PID=["1", "2"], AMT=["1", "2"])
    new = S(PID=["2", "3"], AMT=["5", "3"])
    st = E.MergeSettings([E.KeyPair("PID", "PID")], "versions")
    r = E.merge(old, new, st)
    out = tmp_path / "v.xlsx"
    E.write_excel(r, str(out), E.summary_rows(r, st, "old", "new"))
    ws = openpyxl.load_workbook(out)["ผลลัพธ์"]
    fills = {ws.cell(row=i, column=1).value: ws.cell(row=i, column=2).fill.fgColor.rgb for i in range(2, ws.max_row + 1)}
    assert fills["1"] == "FFFDE2E1" and fills["3"] == "FFFFF2CC" and fills["2"] == "FFFFE0B2"


# ---------- เปิดไฟล์ Excel ที่ตั้งรหัสผ่าน
def test_password_excel(tmp_path):
    from msoffcrypto.format.ooxml import OOXMLFile
    plain = tmp_path / "p.xlsx"
    E.write_excel(E.merge(S(PID=["1", "2"]), S(CID=["1"]), E.MergeSettings([E.KeyPair("PID", "CID")], "left")),
                  str(plain), [("x", "")])
    enc = tmp_path / "enc.xlsx"
    with open(plain, "rb") as f, open(enc, "wb") as o:
        OOXMLFile(f).encrypt("รหัส1234", o)
    E.forget_passwords()
    assert E.needs_password(str(enc)) and not E.needs_password(str(plain))
    with pytest.raises(E.PasswordRequired):
        E.list_sheets(str(enc))
    with pytest.raises(E.MergeError, match="รหัสผ่านไม่ถูกต้อง"):
        E.unlock(str(enc), "ผิด")
    E.unlock(str(enc), "รหัส1234")
    assert E.list_sheets(str(enc))[0] == "ผลลัพธ์"
    df = E.load_table(str(enc))
    assert df["PID"].to_list() == ["1", "2"]
    E.forget_passwords()
    assert E.needs_password(str(enc))


# ---------- ตัวเขียน Excel แบบเร็ว
def test_fast_writer_types_escape_and_no_metadata(tmp_path):
    a = S(PID=["0012", "2"], D=["2026-01-05", None], T=["2026-01-05 10:30:00", None], N=["1250.5", "-3"],
          X=["a<b>&\x01c", "=SUM(A1)"])
    r = E.merge(a, S(CID=["12"]), E.MergeSettings([E.KeyPair("PID", "CID")], "left"))
    out = tmp_path / "f.xlsx"
    E.write_excel(r, str(out), E.summary_rows(r, E.MergeSettings([E.KeyPair("PID", "CID")]), "a", "b"))
    wb = openpyxl.load_workbook(out)
    ws = wb["ผลลัพธ์"]
    row = [c.value for c in ws[2]]
    assert row[0] == "0012" and row[1].year == 2026 and row[2].hour == 10 and row[3] == 1250.5
    assert row[4] == "a<b>&c" and ws["E3"].value == "=SUM(A1)" and ws["E3"].data_type == "s"
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref.startswith("A1:")
    assert ws["A3"].fill.fgColor.rgb == "FFFDE2E1"       # ไม่พบใน B
    assert wb["สรุป"]["A1"].font.b
    names = zipfile.ZipFile(out).namelist()
    assert not any(n.startswith("docProps/") for n in names)   # ไม่มีข้อมูลแฝงของผู้สร้าง


def test_fast_writer_cancel(tmp_path):
    n = 50_000
    a = S(PID=[str(i) for i in range(n)])
    r = E.merge(a, S(CID=["1"]), E.MergeSettings([E.KeyPair("PID", "CID")], "left"))
    out = tmp_path / "c.xlsx"
    with pytest.raises(E.Cancelled):
        E.write_excel(r, str(out), [], cancel=lambda: True)
    assert not out.exists() and not os.path.exists(str(out) + ".tmp-arunlab")


def test_versions_group_and_quality():
    a = S(K=["1", "2", "3"], H=["04223", "04223", "10670"], V=["a", "b", "c"])
    b = S(K=["1", "2", "4"], H=["04223", "04223", "10670"], V=["a", "x", "d"])
    r = E.merge(a, b, E.MergeSettings([E.KeyPair("K", "K")], "versions", group_by="H", quality=True, suggest=True))
    rows = {x[0]: x for x in r.groups.iter_rows()}
    assert rows["04223"][1:] == (2, 0, 0, 1, 1) and rows["10670"][1:] == (2, 1, 1, 0, 0)
    assert rows["รวม"][1] == 4 and r.stats["quality_issues"] == 0
    assert any("ใช้ไม่ได้กับการเทียบไฟล์สองรุ่น" in w for w in r.warnings)
    assert "สรุปตามกลุ่ม" in [n for n, _ in E.excel_sheets(r)]
