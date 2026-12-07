# -*- coding: utf-8 -*-
"""Design Diversity 템플릿이 부르는 글꼴 이름이 이 PC(Windows GDI)에 있는지 본다.
remap_typefaces.py의 DEFAULT_MAP을 적용한 뒤의 이름으로 판정한다.
쓰는 법: python scripts/check_template_fonts.py"""
import collections, re, subprocess, sys, zipfile
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
from remap_typefaces import DEFAULT_MAP

def installed():
    """GDI EnumFontFamiliesExW: 사용자 계정 설치 글꼴까지 PowerPoint가 보는 이름 그대로."""
    import ctypes
    from ctypes import wintypes
    class LOGFONTW(ctypes.Structure):
        _fields_ = [("lfHeight", wintypes.LONG), ("lfWidth", wintypes.LONG), ("lfEscapement", wintypes.LONG), ("lfOrientation", wintypes.LONG),
                    ("lfWeight", wintypes.LONG), ("lfItalic", wintypes.BYTE), ("lfUnderline", wintypes.BYTE), ("lfStrikeOut", wintypes.BYTE),
                    ("lfCharSet", wintypes.BYTE), ("lfOutPrecision", wintypes.BYTE), ("lfClipPrecision", wintypes.BYTE), ("lfQuality", wintypes.BYTE),
                    ("lfPitchAndFamily", wintypes.BYTE), ("lfFaceName", wintypes.WCHAR * 32)]
    names = set()
    PROC = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.POINTER(LOGFONTW), ctypes.c_void_p, wintypes.DWORD, wintypes.LPARAM)
    def cb(lf, tm, ft, lp): names.add(lf.contents.lfFaceName.lower()); return 1
    hdc = ctypes.windll.user32.GetDC(0); lf = LOGFONTW(); lf.lfCharSet = 1  # DEFAULT_CHARSET
    ctypes.windll.gdi32.EnumFontFamiliesExW(hdc, ctypes.byref(lf), PROC(cb), 0, 0); ctypes.windll.user32.ReleaseDC(0, hdc)
    return {n.lstrip("@") for n in names}

def template_fonts(f):
    names = set(); z = zipfile.ZipFile(f)
    for n in z.namelist():
        if n.endswith(".xml"):
            names |= set(re.findall(r'typeface="([^"]+)"', z.read(n).decode("utf-8", "ignore")))
    return {x for x in names if x and not x.startswith("+")}

if __name__ == "__main__":
    inst = installed(); miss = collections.defaultdict(set); remapped = collections.defaultdict(set)
    for f in sorted((ROOT / "assets" / "design-library" / "design-diversity").glob("*/template.pptx")):
        for nm in template_fonts(f):
            if nm in DEFAULT_MAP: remapped[f.parent.name].add(nm); nm = DEFAULT_MAP[nm]
            if nm.lower() not in inst: miss[nm].add(f.parent.name)
    print("이름 바꿔 렌더할 팩", len(remapped), sorted(remapped))
    allp = len(list((ROOT / "assets" / "design-library" / "design-diversity").glob("*/template.pptx")))
    for k, v in sorted(miss.items()):
        if len(v) == allp: continue  # 테마의 다른 문자권 기본 목록(Angsana New 등)은 글자에 안 쓰임
        print("없음:", k, "|", len(v), "팩 |", ", ".join(sorted(v)))
    print("없는 글꼴 이름", len(miss))
