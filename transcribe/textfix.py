# -*- coding: utf-8 -*-
"""แก้ข้อความหลังถอดเสียง
- คำเฉพาะของผู้ใช้: คำที่โมเดลถอดผิดประจำ -> คำที่ถูก (เช่น ชื่อหน่วยงาน ชื่อคน) แก้ให้อัตโนมัติทุกไฟล์
- เปลี่ยนคำอ่านตัวเลขเป็นตัวเลข: "หนึ่งพันสองร้อยห้าสิบบาท" -> "1,250 บาท"
  เปลี่ยนเฉพาะที่มั่นใจว่าเป็นตัวเลข (มีหลักสิบ/ร้อย/พัน… หรือมีหน่วยนับต่อท้าย) ไม่แตะคำอย่าง สามารถ เก้าอี้ พันธุ์ ร้อยเอ็ด
"""
from __future__ import annotations

import json
import re
from pathlib import Path

SETTINGS = Path.home() / ".arunlab-transcribe.json"

DIGIT = {"ศูนย์": 0, "หนึ่ง": 1, "เอ็ด": 1, "สอง": 2, "ยี่": 2, "สาม": 3, "สี่": 4, "ห้า": 5, "หก": 6,
         "เจ็ด": 7, "แปด": 8, "เก้า": 9}
MULT = {"สิบ": 10, "ร้อย": 100, "พัน": 1000, "หมื่น": 10_000, "แสน": 100_000, "ล้าน": 1_000_000}
_TOK = re.compile("|".join(sorted(list(DIGIT) + list(MULT), key=len, reverse=True)))
# คำที่ขึ้นต้นเหมือนตัวเลขแต่ไม่ใช่ (ตรวจที่ตำแหน่งเริ่มของคำ)
PROTECT = ("พันธ", "พันเอก", "พันโท", "พันตรี", "พันจ่า", "ร้อยเอก", "ร้อยโท", "ร้อยตรี", "ร้อยตำรวจ", "ร้อยเรียง",
           "ร้อยกรอง", "แสนดี", "แสนสุข", "แสนสาหัส", "แสนรู้", "ล้านนา", "ล้านช้าง", "สิบเอก", "สิบโท", "สิบตรี",
           "สิบตำรวจ", "หนึ่งเดียว", "เก้าอี้", "สามารถ", "สามี", "สามเณร", "ห้าง", "ห้าม", "หกล้ม", "แปดเปื้อน",
           "สี่แยก", "สองแง่", "สองจิต")
# หน่วยนับที่ตามหลังตัวเลขหลักเดียว (ทำให้แน่ใจว่าเป็นตัวเลข)
UNITS = ("บาท", "เปอร์เซ็นต์", "โมง", "นาฬิกา", "นาที", "วินาที", "ชั่วโมง", "วัน", "เดือน", "ปี", "คน", "ราย",
         "ครั้ง", "แห่ง", "เล่ม", "กล่อง", "รีม", "ชุด", "ชิ้น", "ตัว", "กิโล", "เมตร", "ลิตร", "หลัง", "ข้อ",
         "หน้า", "ฉบับ", "เท่า", "อำเภอ", "จังหวัด", "โรงพยาบาล", "แห่ง", "หน่วย", "สัปดาห์", "ไตรมาส")
BEFORE = ("วันที่", "ร้อยละ", "ข้อที่", "ครั้งที่", "ลำดับที่", "หมายเลข", "เลขที่", "ห้อง", "ชั้น", "จำนวน",
          "ไตรมาสที่", "ที่")


def _parse(tokens: list[str]) -> int | None:
    """คำอ่านตัวเลขไทยเรียงกัน -> ค่าตัวเลข (None ถ้าไม่ใช่รูปแบบที่ถูกต้อง)"""
    total, section, d, last_mult = 0, 0, None, 10 ** 9
    for t in tokens:
        if t in DIGIT:
            if d is not None:
                return None
            if t == "ยี่" or (t == "เอ็ด" and last_mult > 10 ** 8):
                pass
            d = DIGIT[t]
        else:
            m = MULT[t]
            if m == 1_000_000:
                section += d or 0
                total = (total + section) * m if (total + section) else m
                section, d, last_mult = 0, None, 10 ** 9
                continue
            if m >= last_mult:
                return None
            if d == 0:
                return None
            section += (1 if d is None else d) * m
            d, last_mult = None, m
    return total + section + (d or 0)


_MONTH_M = ("ห้ามกรา", "ห้ามีนา", "ห้ามิถุนา")   # ห้า + เดือนที่ขึ้นต้นด้วย ม ไม่ใช่คำว่า "ห้าม"


def _protected(text: str, i: int) -> bool:
    return text.startswith(PROTECT, i) and not text.startswith(_MONTH_M, i)


def _runs(text: str):
    """หาช่วงคำอ่านตัวเลขที่ติดกัน: [(เริ่ม, จบ, [โทเคน])]"""
    i, n = 0, len(text)
    while i < n:
        m = _TOK.match(text, i)
        if not m or _protected(text, i):
            i += 1
            continue
        a, toks = i, []
        while m and not _protected(text, i):
            toks.append(m.group())
            i = m.end()
            m = _TOK.match(text, i)
        yield a, i, toks


_DGT = re.compile("|".join(k for k in DIGIT if k not in ("ยี่", "เอ็ด")))
_DEC = re.compile(r"จุด((?:" + _DGT.pattern + r")+)")


def numbers_to_digits(text: str) -> tuple[str, int]:
    """คืน (ข้อความใหม่, จำนวนจุดที่เปลี่ยน)"""
    out, last, n = [], 0, 0
    for a, b, toks in _runs(text):
        if a < last:              # ส่วนทศนิยมที่ใช้ไปแล้ว
            continue
        after, before = text[b:], text[:a]
        has_mult = any(t in MULT for t in toks)
        only_mult = all(t in MULT for t in toks)
        unit_ctx = after.lstrip().startswith(UNITS) or before.rstrip().endswith(BEFORE)
        rep = None
        dec = _DEC.match(after)            # ทศนิยม: สาม จุด ห้า -> 3.5
        if dec:
            unit_ctx = True
        if has_mult and toks != ["ร้อย", "เอ็ด"] and (not (only_mult and len(toks) == 1) or unit_ctx):
            v = _parse(toks)
            if v is not None:
                rep = f"{v:,}"
        elif dec and len(toks) == 1 and toks[0] in DIGIT:
            rep = str(DIGIT[toks[0]])
        if rep is not None and dec:
            rep += "." + "".join(str(DIGIT[x]) for x in _DGT.findall(dec.group(1)))
            b += dec.end()
        elif rep is None and not has_mult and (len(toks) >= 3 or unit_ctx) and "ยี่" not in toks and "เอ็ด" not in toks:
            rep = "".join(str(DIGIT[t]) for t in toks)   # เลขเรียงตัว เช่น เบอร์โทร รหัส
            if len(toks) == 1 and toks[0] == "หนึ่ง" and not unit_ctx:
                rep = None
        if rep is None:
            continue
        pre = " " if a > 0 and not text[a - 1].isspace() else ""
        post = " " if b < len(text) and not text[b].isspace() else ""
        out.append(text[last:a] + pre + rep + post)
        last, n = b, n + 1
    out.append(text[last:])
    return "".join(out), n


# ---------------------------------------------------------------- คำเฉพาะของผู้ใช้
def load_settings() -> dict:
    try:
        return json.loads(SETTINGS.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def save_settings(d: dict):
    try:
        SETTINGS.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


def get_replacements() -> list[tuple[str, str]]:
    return [(a, b) for a, b in load_settings().get("replacements", []) if a]


def set_replacements(pairs: list[tuple[str, str]]):
    d = load_settings()
    d["replacements"] = [[a, b] for a, b in pairs if a and a != b]
    save_settings(d)


def parse_pairs(text: str) -> list[tuple[str, str]]:
    """ข้อความหลายบรรทัด "คำที่ถอดผิด => คำที่ถูก" -> รายการคู่คำ"""
    pairs = []
    for ln in text.splitlines():
        for sep in ("=>", "→", "->", "\t", "="):
            if sep in ln:
                a, b = ln.split(sep, 1)
                a, b = a.strip(), b.strip()
                if a and a != b:
                    pairs.append((a, b))
                break
    return pairs


def format_pairs(pairs) -> str:
    return "\n".join(f"{a} => {b}" for a, b in pairs)


def replace_all(text: str, pairs) -> tuple[str, int]:
    """แทนที่คำ (คำยาวก่อน) ไม่แทนซ้ำตรงที่ถูกแก้ไปแล้ว เช่น สปสช -> สปสช. รันสองรอบก็ยังเป็น สปสช."""
    n = 0
    for a, b in sorted(pairs, key=lambda x: len(x[0]), reverse=True):
        if not a or a not in text:
            continue
        k = b.find(a)
        pat = re.escape(a)
        if k >= 0:   # คำที่ถูกมีคำผิดอยู่ข้างใน: ข้ามตรงที่เป็นคำที่ถูกอยู่แล้ว
            pre, post = b[:k], b[k + len(a):]
            pat = (f"(?<!{re.escape(pre)})" if pre else "") + pat + (f"(?!{re.escape(post)})" if post else "")
        text, c = re.subn(pat, lambda m, b=b: b, text)
        n += c
    return text, n
