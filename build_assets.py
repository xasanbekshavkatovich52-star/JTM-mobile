# -*- coding: utf-8 -*-
"""JTM.py dan normativlar_bundle.py yaratadi (APK uchun)."""
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SOURCES = [
    ROOT.parent / "JTM.py",
    Path(r"c:\Users\user\Desktop\JTM.py"),
]

def main():
    src = None
    for p in SOURCES:
        if p.exists():
            src = p
            break
    if not src:
        raise FileNotFoundError("JTM.py topilmadi. Desktop ga JTM.py qo'ying.")

    text = src.read_text(encoding="utf-8")
    start = text.index("NORMATIVLAR = {")
    end = text.index("\nclass UstyurtAppV47")
    block = text[start:end].strip()

    out = ROOT / "normativlar_bundle.py"
    out.write_text("# -*- coding: utf-8 -*-\n# Avtomatik yaratilgan — qo'lda tahrirlamang\n" + block + "\n", encoding="utf-8")
    print(f"Yozildi: {out} ({out.stat().st_size} bayt)")

if __name__ == "__main__":
    main()
