"""ตรวจ repo อัตโนมัติ — ทุกข้อมาจากความผิดพลาดที่เคยเกิดจริง จะได้ไม่เกิดซ้ำ

    python tools/check_repo.py          (รันที่โฟลเดอร์บนสุดของ repo)

ผ่านทุกข้อ = exit 0 · ไม่ผ่าน = แสดงรายการพร้อมที่มาของกฎ แล้ว exit 1
CI รันไฟล์นี้ทุกครั้งที่ push / เปิด PR (.github/workflows/checks.yml)

กฎแต่ละข้อมีที่มากำกับไว้ (บรรทัด "ที่มา:") เพิ่มกฎใหม่ได้ด้วยการเขียนฟังก์ชัน check_* แล้วใส่ใน CHECKS
"""
from __future__ import annotations

import re
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PROBLEMS: list[str] = []


def fail(rule: str, msg: str):
    PROBLEMS.append(f"[{rule}] {msg}")


def read(p: str | Path) -> str:
    return (ROOT / p).read_text(encoding="utf-8")


def tracked(*patterns: str) -> list[Path]:
    out = subprocess.run(["git", "ls-files", *patterns], cwd=ROOT, capture_output=True, text=True, check=True)
    return [ROOT / f for f in out.stdout.splitlines() if (ROOT / f).is_file()]


def grab(pattern: str, text: str, what: str, rule: str) -> str | None:
    m = re.search(pattern, text, re.M)
    if not m:
        fail(rule, f"หา {what} ไม่เจอ (รูปแบบ {pattern!r})")
        return None
    return m.group(1)


# ------------------------------------------------------------------ 1. เลขรุ่นต้องตรงกันทุกที่
def check_versions():
    """ที่มา: OCR 1.9.1 ออกไปแล้ว FileVersion ใน version_info.txt ยังเป็นรุ่นเก่า (Windows แสดงรุ่นผิด)
    และคู่มือ/README เคยลืมแก้เลขรุ่น"""
    rule = "เลขรุ่น"
    apps = {
        "OCR": dict(
            src=grab(r'^\s*VERSION = "([\d.]+)"', read("app.py"), "VERSION ใน app.py", rule),
            others={
                "version_info.txt FileVersion": (r"'FileVersion', '([\d.]+)'", "version_info.txt"),
                "version_info.txt ProductVersion": (r"'ProductVersion', '([\d.]+)'", "version_info.txt"),
                "setup.iss": (r'#define AppVersion "([\d.]+)"', "setup.iss"),
                "README_TH.txt (หัวข้อใหม่ล่าสุด)": (r"^ใหม่ใน v([\d.]+)", "README_TH.txt"),
                "คู่มือ (ชื่อเรื่อง)": (r"^# .*รุ่น ([\d.]+)", "manual/MANUAL_TH.md"),
                "คู่มือ (ไฟล์ติดตั้ง)": (r"ArunlabOCR\\_Setup\\_v([\d.]+)\.exe", "manual/MANUAL_TH.md"),
            },
            tuple_file="version_info.txt"),
        "ถอดเสียง": dict(
            src=grab(r'^VERSION = "([\d.]+)"', read("transcribe/app.py"), "VERSION ใน transcribe/app.py", rule),
            others={
                "setup.iss": (r'#define AppVersion "([\d.]+)"', "transcribe/setup.iss"),
                "README_TH.txt (บรรทัดแรก)": (r"\Av?.*?v([\d.]+)", "transcribe/README_TH.txt"),
                "README_TH.txt (หัวข้อใหม่ล่าสุด)": (r"^ใหม่ใน v([\d.]+)", "transcribe/README_TH.txt"),
                "คู่มือ (ชื่อเรื่อง)": (r"^# .*รุ่น ([\d.]+)", "transcribe/docs/MANUAL_TH.md"),
                "คู่มือ (ไฟล์ติดตั้ง)": (r"ArunlabTranscribe\\_Setup\\_v([\d.]+)\.exe", "transcribe/docs/MANUAL_TH.md"),
            }),
        "Merge": dict(
            src=grab(r'__version__ = "([\d.]+)"', read("merge/arunlab_merge/__init__.py"), "__version__", rule),
            others={
                "README_TH.txt": (r"รุ่น ([\d.]+) · พัฒนาโดย", "merge/README_TH.txt"),
                "คู่มือ (ชื่อเรื่อง)": (r"^# .*รุ่น ([\d.]+)", "merge/docs/MANUAL_TH.md"),
                "คู่มือ (ไฟล์ติดตั้ง)": (r"ArunlabMerge\\_Setup\\_v([\d.]+)\.exe", "merge/docs/MANUAL_TH.md"),
                "คู่มือ (ประวัติรุ่น แถวล่าสุด)": (r"(?s).*^\| (\d+\.\d+\.\d+) \|", "merge/docs/MANUAL_TH.md"),
            }),
    }
    for app, a in apps.items():
        v = a["src"]
        if not v:
            continue
        for what, (pat, f) in a["others"].items():
            got = grab(pat, read(f), f"{app}: {what}", rule)
            if got and got != v:
                fail(rule, f"{app}: {what} = {got} แต่โปรแกรมเป็น {v} ({f})")
        if a.get("tuple_file"):
            t = re.search(r"filevers=\((\d+), (\d+), (\d+), (\d+)\)", read(a["tuple_file"]))
            if not t or ".".join(t.groups()[:3]) != v:
                fail(rule, f"{app}: filevers ใน {a['tuple_file']} ไม่ตรงกับ {v}")


# ------------------------------------------------------------------ 2. หน้าเว็บต้องสร้างจากคู่มือล่าสุด
def check_site_in_sync():
    """ที่มา: แก้คู่มือแล้วลืมรัน tools/build_site.py หน้าเว็บเลยยังเป็นคู่มือเก่า"""
    rule = "หน้าเว็บ"
    subprocess.run([sys.executable, "tools/build_site.py"], cwd=ROOT, check=True, capture_output=True)
    diff = subprocess.run(["git", "status", "--porcelain", "--", "docs"], cwd=ROOT, capture_output=True,
                          text=True).stdout.strip()
    if diff:
        fail(rule, "หน้าเว็บใน docs/ ไม่ตรงกับคู่มือ — รัน python tools/build_site.py แล้ว commit ไฟล์ที่เปลี่ยน:\n    "
             + diff.replace("\n", "\n    "))


def check_site_links():
    """ที่มา: ปุ่มคู่มือ/ดาวน์โหลดเคยลิงก์ไปหน้าว่าง และรูปในคู่มือเคยหาย"""
    rule = "ลิงก์ในเว็บ"
    for html in tracked("docs/*.html", "docs/**/*.html"):
        text = html.read_text(encoding="utf-8")
        for ref in re.findall(r'(?:href|src)="([^"#?]+)', text):
            if re.match(r"^(https?:|mailto:|data:|javascript:|//)", ref) or "{" in ref or "$" in ref:
                continue
            target = (html.parent / ref).resolve()
            if ref.endswith("/"):
                target = target / "index.html"
            if not target.exists():
                fail(rule, f"{html.relative_to(ROOT)} ลิงก์ไป {ref} ที่ไม่มีอยู่จริง")
    for md in ("manual/MANUAL_TH.md", "transcribe/docs/MANUAL_TH.md", "merge/docs/MANUAL_TH.md"):
        for img in re.findall(r"!\[[^\]]*\]\(([^)]+)\)", read(md)):
            if not (ROOT / md).parent.joinpath(img).exists():
                fail(rule, f"{md} ใช้รูป {img} ที่ไม่มีอยู่จริง")


def check_store_links():
    """ที่มา: เพิ่มลิงก์ Store แล้วต้องไม่หายไปตอนสร้างหน้าเว็บใหม่ — ต้องอยู่ในกล่องดาวน์โหลดและหน้าแรก"""
    rule = "Microsoft Store"
    ids = {"merge": "9NL2BDWVLC0W", "ocr": "9NMNVVN8QCGR", "transcribe": "9NR1QRKDP043"}
    for app, sid in ids.items():
        page = read(f"docs/{app}/index.html")
        url = f"https://apps.microsoft.com/detail/{sid}"
        if url not in page:
            fail(rule, f"หน้า docs/{app}/ ไม่มีลิงก์ Store {url}")
        else:
            box = re.search(r'<div class="btns" id="dl".*?</div>', page, re.S)
            if not box or url not in box.group(0):
                fail(rule, f"หน้า docs/{app}/: ไม่มีปุ่ม Store ในกล่องดาวน์โหลด")
        if url not in read("docs/index.html"):
            fail(rule, f"หน้าแรกไม่มีลิงก์ Store ของ {app}")


# ------------------------------------------------------------------ 3. ชื่อและคำที่ต้องใช้
USER_FACING = ("docs/*.html", "docs/**/*.html", "*.md", "**/*.md", "*.txt", "**/README_TH.txt",
               "app.py", "pdf_editor.py", "pdf_ops.py", "wordseg_tab.py", "transcribe/*.py", "merge/arunlab_merge/*.py")


def check_trademark():
    """ที่มา: "OpenThai" เป็นเครื่องหมายการค้าของ iApp Technology ต้องใช้ชื่อ Arunlab (เปลี่ยนชื่อทั้งชุดแล้ว)
    ยกเว้นบรรทัดที่ให้เครดิตโมเดลของ iApp"""
    rule = "เครื่องหมายการค้า"
    for f in tracked(*USER_FACING):
        if f.name in ("CHECKS.md",):
            continue
        for i, line in enumerate(f.read_text(encoding="utf-8", errors="ignore").splitlines(), 1):
            if re.search(r"OpenThai\s*(Merge|OCR|ถอดเสียง|จับคู่ข้อมูล)", line) and not re.search(
                    r"iApp|โมเดล|model|openthai\.ai|huggingface|OpenThaiMerge|เดิมชื่อ|formerly", line, re.I):
                fail(rule, f"{f.relative_to(ROOT)}:{i} ใช้ชื่อ OpenThai เป็นชื่อโปรแกรม: {line.strip()[:90]}")


def check_terms():
    """ที่มา: ในงานนี้ใช้คำว่า "เลขเฉพาะ" (ไม่ใช้ "เลขบัตรประชาชน")"""
    rule = "คำที่ใช้"
    for f in tracked(*USER_FACING):
        for i, line in enumerate(f.read_text(encoding="utf-8", errors="ignore").splitlines(), 1):
            if "บัตรประชาชน" in line and "term-ok" not in line:
                fail(rule, f"{f.relative_to(ROOT)}:{i} ใช้คำว่า บัตรประชาชน — ให้ใช้ เลขเฉพาะ")


# ------------------------------------------------------------------ 4. ข้อมูลส่วนบุคคลห้ามเข้า repo
def _thai_id_ok(d: str) -> bool:
    return (11 - sum(int(x) * (13 - i) for i, x in enumerate(d[:12])) % 11) % 10 == int(d[12])


# ค่าสมมติที่ตั้งใจใส่ในชุดทดสอบ — เพิ่มได้เมื่อแน่ใจว่าไม่ใช่ข้อมูลจริง
SYNTHETIC_ID = re.compile(r"^110010000\d{4}$")  # เลขเฉพาะสมมติของชุดทดสอบ Merge (1100100001011 ...)
PERSONAL_ALLOW = {"0812345678"}  # เบอร์ตัวอย่างที่ใช้กันทั่วไป


def check_personal_data():
    """ที่มา: ห้ามมีข้อมูลจริงใน repo สาธารณะ — เคยใส่เบอร์พร้อมเพย์ไว้หน้าเว็บแล้วต้องเอาออก
    และอีเมลต้องประกอบใน JavaScript ไม่ให้บอตเก็บได้"""
    rule = "ข้อมูลส่วนบุคคล"
    text_ext = {".py", ".md", ".txt", ".html", ".js", ".json", ".yml", ".yaml", ".csv", ".iss", ".spec", ".ps1",
                ".sh", ".bat", ".toml", ".cfg", ".ini"}
    for f in tracked():
        if f.suffix.lower() not in text_ext:
            continue
        rel = str(f.relative_to(ROOT))
        text = f.read_text(encoding="utf-8", errors="ignore")
        for m in re.finditer(r"(?<![\d.])(\d[\d -]{11,16}\d)(?![\d.])", text):
            d = re.sub(r"\D", "", m.group(1))
            if len(d) == 13 and d[0] != "0" and _thai_id_ok(d) and d not in PERSONAL_ALLOW \
                    and not SYNTHETIC_ID.match(d):
                line = text.count("\n", 0, m.start()) + 1
                fail(rule, f"{rel}:{line} มีเลข 13 หลักที่หลักตรวจสอบถูกต้อง ({d[:3]}…{d[-2:]}) — "
                           "ถ้าเป็นข้อมูลสมมติให้สร้างในโค้ดทดสอบแทน หรือเพิ่มใน PERSONAL_ALLOW")
        for m in re.finditer(r"(?<!\d)0[689]\d[- ]?\d{3}[- ]?\d{4}(?!\d)", text):
            if re.sub(r"\D", "", m.group(0)) in PERSONAL_ALLOW:
                continue
            line = text.count("\n", 0, m.start()) + 1
            fail(rule, f"{rel}:{line} มีเบอร์มือถือ {m.group(0)[:3]}… — ห้ามใส่เบอร์จริงใน repo")
        if f.suffix == ".html" and re.search(r"[\w.+-]+@gmail\.com", text):
            fail(rule, f"{rel} มีอีเมลเต็มในหน้าเว็บ — ประกอบอีเมลใน JavaScript แทน")


# ------------------------------------------------------------------ 5. ข้อมูลแฝงในไฟล์ต้องสะอาด
ALLOWED_AUTHOR = {"", "Arthit Fischer"}


def check_office_metadata():
    """ที่มา: ไฟล์ Word/Excel/PDF ที่ส่งออกต้องไม่มีข้อมูลแฝง (Title, Company, Last saved by ...) ยกเว้นผู้เขียน = Arthit Fischer"""
    rule = "ข้อมูลแฝงในไฟล์"
    for f in tracked("*.docx", "*.xlsx", "*.pptx", "**/*.docx", "**/*.xlsx", "**/*.pptx"):
        try:
            z = zipfile.ZipFile(f)
        except zipfile.BadZipFile:
            continue
        for part in ("docProps/core.xml", "docProps/app.xml"):
            if part not in z.namelist():
                continue
            x = z.read(part).decode("utf-8", "ignore")
            for tag in ("dc:title", "dc:subject", "cp:keywords", "dc:description", "cp:lastModifiedBy", "Company",
                        "Manager", "cp:category"):
                m = re.search(rf"<{tag}[^>]*>([^<]+)</{tag}>", x)
                if m and m.group(1).strip():
                    fail(rule, f"{f.relative_to(ROOT)} {part} มี {tag} = {m.group(1).strip()[:40]}")
            m = re.search(r"<dc:creator[^>]*>([^<]*)</dc:creator>", x)
            if m and m.group(1).strip() not in ALLOWED_AUTHOR:
                fail(rule, f"{f.relative_to(ROOT)} ผู้สร้าง = {m.group(1).strip()[:40]} (ให้ว่างหรือ Arthit Fischer)")
    for f in tracked("*.pdf", "**/*.pdf"):
        data = f.read_bytes()
        for key in (b"/Author", b"/Title", b"/Subject", b"/Keywords"):
            m = re.search(re.escape(key) + rb"\s*\(([^)]*)\)", data)
            if m and m.group(1).strip() and m.group(1).strip() != b"Arthit Fischer":
                fail(rule, f"{f.relative_to(ROOT)} มี {key.decode()} ใน PDF")


def check_image_metadata():
    """ที่มา: รูป QR พร้อมเพย์ต้องลบข้อมูลแฝง (EXIF / ข้อความใน PNG) ก่อนขึ้นเว็บ — ใช้กับทุกรูปที่ขึ้นเว็บ"""
    rule = "ข้อมูลแฝงในรูป"
    try:
        from PIL import Image
    except ImportError:
        fail(rule, "ไม่มี Pillow (pip install pillow)")
        return
    for f in tracked("docs/*.png", "docs/**/*.png", "docs/**/*.jpg", "docs/**/*.jpeg", "store/**/*.png",
                     "manual/images/*", "transcribe/docs/images/*", "merge/docs/images/*"):
        if f.suffix.lower() not in (".png", ".jpg", ".jpeg"):
            continue
        im = Image.open(f)
        exif = im.getexif()
        bad = [k for k in im.info if k.lower() in ("exif", "xmp", "comment", "author", "description", "copyright",
                                                    "creation time", "software", "xml:com.adobe.xmp")]
        if len(exif) or bad:
            fail(rule, f"{f.relative_to(ROOT)} มีข้อมูลแฝง {bad or 'EXIF'} — บันทึกใหม่โดยไม่ใส่ metadata")


def check_store_screenshots():
    """ที่มา: Microsoft Store แนะนำภาพ 1366×768 ขึ้นไป ชนิด PNG — ภาพเดิมขนาด 1180×760 ต้องเติมขอบก่อน"""
    rule = "ภาพหน้า Store"
    from PIL import Image
    for f in tracked("store/**/*.png"):
        w, h = Image.open(f).size
        if w < 1366 or h < 768:
            fail(rule, f"{f.relative_to(ROOT)} ขนาด {w}×{h} เล็กกว่า 1366×768")


# ------------------------------------------------------------------ 6. โค้ดและ CI
def check_python():
    """ที่มา: เคยมีตัวแปรที่ไม่ได้ประกาศ/พิมพ์ผิด หลุดไปถึงตอน build — ตรวจเฉพาะข้อผิดพลาดที่ทำให้โปรแกรมพัง"""
    rule = "Python"
    files = [str(f) for f in tracked("*.py", "**/*.py") if "bench/" not in str(f)]
    r = subprocess.run([sys.executable, "-m", "pyflakes", *files], capture_output=True, text=True)
    if "No module named pyflakes" in r.stderr:
        fail(rule, "ไม่มี pyflakes (pip install pyflakes)")
        return
    for line in r.stdout.splitlines():
        if re.search(r"undefined name|invalid syntax|SyntaxError|unexpected indent|redefinition of unused .* from line",
                     line) and "redefinition" not in line:
            fail(rule, line.replace(str(ROOT) + "/", ""))


def check_windows_console_output():
    """ที่มา: tools/make_msix.py พิมพ์ข้อความภาษาไทยบน Windows CI แล้วพัง (console เป็น cp1252)
    สคริปต์ที่ CI รันบน Windows ต้อง print เป็น ASCII เท่านั้น"""
    rule = "ข้อความบน Windows CI"
    for f in ("tools/make_msix.py", "merge/make_msix.py", "tools/size_report.py"):
        p = ROOT / f
        if not p.exists():
            continue
        for i, line in enumerate(p.read_text(encoding="utf-8").splitlines(), 1):
            code = line.split("#", 1)[0]
            if "print(" in code and re.search(r"[^\x00-\x7f]", code):
                fail(rule, f"{f}:{i} print ข้อความที่ไม่ใช่ ASCII: {line.strip()[:80]}")


def check_workflows():
    """ที่มา: แก้ workflow แล้ว YAML พัง CI ไม่รันเลย; ขั้นตอนทดสอบ MSIX ต้องอยู่ครบทุกโปรแกรม"""
    rule = "GitHub Actions"
    try:
        import yaml
    except ImportError:
        fail(rule, "ไม่มี pyyaml (pip install pyyaml)")
        return
    for f in tracked(".github/workflows/*.yml"):
        try:
            yaml.safe_load(f.read_text(encoding="utf-8"))
        except yaml.YAMLError as e:
            fail(rule, f"{f.relative_to(ROOT)} YAML ไม่ถูกต้อง: {str(e)[:120]}")
    for wf in ("build.yml", "build-transcribe.yml", "build-merge.yml"):
        t = read(f".github/workflows/{wf}")
        for must in ("selftest", "msix", "Add-AppxPackage"):
            if must.lower() not in t.lower():
                fail(rule, f"{wf} ไม่มีขั้นตอน {must} (ทดสอบตัวที่ build / ติดตั้ง MSIX จริง)")


def check_msix_identity():
    """ที่มา: ชื่อ Identity ใน MSIX ต้องตรงกับ Partner Center ทุกตัวอักษร ไม่งั้น Store ไม่รับไฟล์"""
    rule = "MSIX Identity"
    want = {"tools/make_msix.py": ["arthit.f.ArunlabOCR", "arthit.f.ArunlabTranscribe"],
            "merge/make_msix.py": ["arthit.f.OpenThaiMerge"]}
    for f, names in want.items():
        t = read(f)
        for n in names:
            if n not in t:
                fail(rule, f"{f} ไม่มี Identity {n}")
        if "CN=CA435B1F-1987-4413-8F57-38C5118F8BB5" not in t:
            fail(rule, f"{f} Publisher ไม่ตรงกับบัญชีผู้พัฒนา")
    # สร้าง manifest จริงจากสคริปต์ แล้วตรวจว่าเป็น XML ถูกต้อง เลขรุ่น 4 ส่วน และมี runFullTrust
    import importlib.util
    import xml.etree.ElementTree as ET
    ns = "{http://schemas.microsoft.com/appx/manifest/foundation/windows10}"
    built = []
    for f in want:
        spec = importlib.util.spec_from_file_location(f"_msix_{len(built)}", ROOT / f)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        if hasattr(mod, "APPS"):
            built += [(f"{f}:{k}", mod.manifest(a, mod.version(a["version_file"]))) for k, a in mod.APPS.items()]
        else:
            built.append((f, mod.manifest(mod.version())))
    for name, xml in built:
        try:
            root = ET.fromstring(xml.encode("utf-8"))
        except ET.ParseError as e:
            fail(rule, f"{name} manifest ไม่ใช่ XML ที่ถูกต้อง: {e}")
            continue
        ver = root.find(f"{ns}Identity").get("Version", "")
        if not re.fullmatch(r"\d+\.\d+\.\d+\.0", ver):
            fail(rule, f"{name} Version = {ver} (Store ต้องการ 4 ส่วน และส่วนสุดท้ายเป็น 0)")
        if "runFullTrust" not in xml:
            fail(rule, f"{name} ไม่มี runFullTrust")


def check_msix_payload_filter():
    """ที่มา: MakeAppx error 0x8007007b เพราะมีไฟล์ชื่อ [Content_Types].xml ในเนื้อแพ็กเกจ (มาจาก python-docx)
    สคริปต์ต้องลบไฟล์นี้ก่อนแพ็กทุกครั้ง"""
    rule = "MSIX payload"
    for f in ("tools/make_msix.py",):
        t = read(f)
        if "Content_Types" not in t or "rglob" not in t:
            fail(rule, f"{f} ไม่ลบไฟล์ [Content_Types].xml ออกจากเนื้อแพ็กเกจแล้ว — MakeAppx จะพัง")


CHECKS = [check_versions, check_site_in_sync, check_site_links, check_store_links, check_trademark, check_terms,
          check_personal_data, check_office_metadata, check_image_metadata, check_store_screenshots, check_python,
          check_windows_console_output, check_workflows, check_msix_identity, check_msix_payload_filter]


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    for c in CHECKS:
        before = len(PROBLEMS)
        try:
            c()
        except Exception as e:  # noqa: BLE001  กฎข้อหนึ่งพังต้องไม่ทำให้ข้ออื่นไม่ถูกตรวจ
            fail(c.__name__, f"ตรวจไม่ได้: {type(e).__name__}: {e}")
        n = len(PROBLEMS) - before
        print(f"{'OK  ' if not n else 'FAIL'} {c.__name__} {'' if not n else f'({n})'}")
    if PROBLEMS:
        print(f"\nพบ {len(PROBLEMS)} ปัญหา:")
        for p in PROBLEMS:
            print(" -", p)
        return 1
    print("\nผ่านทุกข้อ")
    return 0


if __name__ == "__main__":
    sys.exit(main())
