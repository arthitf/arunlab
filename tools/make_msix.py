"""ทำแพ็กเกจ MSIX สำหรับส่ง Microsoft Store ของ Arunlab OCR / Arunlab ถอดเสียง (รันบน Windows หลัง build)

    python tools/make_msix.py ocr          (ที่โฟลเดอร์บนสุดของ repo)
    python tools/make_msix.py transcribe

ไฟล์ที่ได้: dist/<ชื่อ>_<รุ่น>.0_x64.msix ในโฟลเดอร์ของโปรแกรมนั้น (ยังไม่ลงลายเซ็น — Store ลงลายเซ็นให้หลังผ่านการตรวจ)
ค่า IDENTITY ต้องตรงกับหน้า Product identity ใน Partner Center ทุกตัวอักษร
(Arunlab Merge ใช้ merge/make_msix.py ของตัวเอง)
"""
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
PUBLISHER = "CN=CA435B1F-1987-4413-8F57-38C5118F8BB5"   # บัญชีผู้พัฒนา arthit.f (เหมือน Arunlab Merge)
PUBLISHER_DISPLAY = "arthit.f"

APPS = {
    "ocr": dict(
        folder=ROOT, exe="ArunlabOCR", version_file=ROOT / "app.py",
        identity=os.environ.get("MSIX_IDENTITY", "arthit.f.ArunlabOCR"),
        display="Arunlab OCR", alias="arunlabocr.exe", icon=ROOT / "app_icon.png",
        desc="แปลง PDF และรูปสแกนเป็นข้อความภาษาไทย ทำงานออฟไลน์ ข้อมูลไม่ออกจากเครื่อง"),
    "transcribe": dict(
        folder=ROOT / "transcribe", exe="ArunlabTranscribe", version_file=ROOT / "transcribe" / "app.py",
        identity=os.environ.get("MSIX_IDENTITY", "arthit.f.ArunlabTranscribe"),
        display="Arunlab Transcribe", alias="arunlabtranscribe.exe",
        icon=ROOT / "transcribe" / "assets" / "app_icon.png",
        desc="ถอดเสียงภาษาไทยจากไฟล์เสียงและวิดีโอ ทำงานออฟไลน์ ข้อมูลไม่ออกจากเครื่อง"),
}

ASSETS = {  # ชื่อไฟล์: (กว้าง, สูง)
    "StoreLogo.png": (50, 50),
    "Square44x44Logo.png": (44, 44),
    "Square44x44Logo.targetsize-256_altform-unplated.png": (256, 256),
    "Square150x150Logo.png": (150, 150),
    "Wide310x150Logo.png": (310, 150),
}


def version(path: Path) -> str:
    v = re.search(r'VERSION\s*=\s*"([\d.]+)"', path.read_text(encoding="utf-8"))[1]
    return ".".join((v.split(".") + ["0", "0", "0"])[:3]) + ".0"   # Store ต้องการเลขตัวที่ 4 = 0


def manifest(a: dict, ver: str) -> str:
    d, desc = escape(a["display"]), escape(a["desc"], {'"': "&quot;"})
    app_id = a["exe"]
    return f"""<?xml version="1.0" encoding="utf-8"?>
<Package xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10"
         xmlns:uap="http://schemas.microsoft.com/appx/manifest/uap/windows10"
         xmlns:uap3="http://schemas.microsoft.com/appx/manifest/uap/windows10/3"
         xmlns:desktop="http://schemas.microsoft.com/appx/manifest/desktop/windows10"
         xmlns:rescap="http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities"
         IgnorableNamespaces="uap uap3 desktop rescap">
  <Identity Name="{a['identity']}" Publisher="{PUBLISHER}" Version="{ver}" ProcessorArchitecture="x64" />
  <Properties>
    <DisplayName>{d}</DisplayName>
    <PublisherDisplayName>{PUBLISHER_DISPLAY}</PublisherDisplayName>
    <Logo>Assets\\StoreLogo.png</Logo>
  </Properties>
  <Dependencies>
    <TargetDeviceFamily Name="Windows.Desktop" MinVersion="10.0.17763.0" MaxVersionTested="10.0.26100.0" />
  </Dependencies>
  <Resources>
    <Resource Language="th-TH" />
    <Resource Language="en-US" />
  </Resources>
  <Applications>
    <Application Id="{app_id}" Executable="{a['exe']}.exe" EntryPoint="Windows.FullTrustApplication">
      <uap:VisualElements DisplayName="{d}" Description="{desc}" BackgroundColor="transparent"
                          Square150x150Logo="Assets\\Square150x150Logo.png" Square44x44Logo="Assets\\Square44x44Logo.png">
        <uap:DefaultTile Wide310x150Logo="Assets\\Wide310x150Logo.png" />
      </uap:VisualElements>
      <Extensions>
        <uap3:Extension Category="windows.appExecutionAlias" Executable="{a['exe']}.exe"
                        EntryPoint="Windows.FullTrustApplication">
          <uap3:AppExecutionAlias>
            <desktop:ExecutionAlias Alias="{a['alias']}" />
          </uap3:AppExecutionAlias>
        </uap3:Extension>
      </Extensions>
    </Application>
  </Applications>
  <Capabilities>
    <rescap:Capability Name="runFullTrust" />
  </Capabilities>
</Package>
"""


def make_assets(icon: Path, dest: Path) -> None:
    from PIL import Image
    src = Image.open(icon).convert("RGBA")
    dest.mkdir(parents=True, exist_ok=True)
    for name, (w, h) in ASSETS.items():
        side = min(w, h) if w == h else int(h * 0.8)
        ic = src.copy()
        ic.thumbnail((side, side), Image.LANCZOS)
        canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        canvas.paste(ic, ((w - ic.width) // 2, (h - ic.height) // 2), ic)
        canvas.save(dest / name)


def sdk_tool(name: str) -> str:
    found = shutil.which(name)
    if found:
        return found
    base = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Windows Kits" / "10" / "bin"
    cands = sorted(base.glob(f"10.*/x64/{name}"), key=lambda p: [int(x) for x in p.parent.parent.name.split(".")])
    if not cands:
        raise SystemExit(f"ไม่พบ {name} (ต้องมี Windows 10/11 SDK)")
    return str(cands[-1])


def main(key: str, manifest_only: bool = False) -> int:
    a = APPS[key]
    dist = a["folder"] / "dist"
    src, stage = dist / a["exe"], dist / "msix_stage"
    ver = version(a["version_file"])
    if manifest_only:
        print(manifest(a, ver))
        return 0
    if not (src / f"{a['exe']}.exe").exists():
        raise SystemExit(f"ยังไม่มี {src / (a['exe'] + '.exe')} — build ก่อน")
    if stage.exists():
        shutil.rmtree(stage)
    shutil.copytree(src, stage)
    # MakeAppx ไม่รับไฟล์ชื่อ [Content_Types].xml ในเนื้อแพ็กเกจ (ชื่อสงวนของไฟล์แพ็กเกจเอง, 0x8007007b)
    # มีแค่ในโฟลเดอร์ต้นแบบ docx/templates/default-docx-template ของ python-docx ที่โปรแกรมไม่ใช้
    # (python-docx ใช้ default.docx) — ชุดทดสอบหลังติดตั้ง MSIX ยืนยันว่ายังส่งออก Word ได้
    for f in sorted(stage.rglob("[[]Content_Types[]].xml")):
        d = f.parent if f.parent.name == "default-docx-template" else f
        print("removed from MSIX (reserved name):", ascii(str(d.relative_to(stage))))
        shutil.rmtree(d) if d.is_dir() else d.unlink()
    make_assets(a["icon"], stage / "Assets")
    (stage / "AppxManifest.xml").write_text(manifest(a, ver), encoding="utf-8")
    makepri, makeappx = sdk_tool("makepri.exe"), sdk_tool("makeappx.exe")
    cfg = dist / "priconfig.xml"
    subprocess.run([makepri, "createconfig", "/cf", str(cfg), "/dq", "th-TH_en-US", "/pv", "10.0.0", "/o"], check=True)
    subprocess.run([makepri, "new", "/pr", str(stage), "/cf", str(cfg), "/mn", str(stage / "AppxManifest.xml"),
                    "/of", str(stage / "resources.pri"), "/o"], check=True)
    out = dist / f"{a['exe']}_{ver}_x64.msix"
    subprocess.run([makeappx, "pack", "/d", str(stage), "/p", str(out), "/o"], check=True)
    shutil.rmtree(stage, ignore_errors=True)
    print(f"MSIX: {ascii(str(out))} ({out.stat().st_size / 1e6:.1f} MB)")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[1] not in APPS:
        raise SystemExit("ใช้: python tools/make_msix.py ocr|transcribe [--manifest]")
    sys.exit(main(sys.argv[1], "--manifest" in sys.argv))
