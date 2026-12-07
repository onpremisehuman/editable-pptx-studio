# -*- coding: utf-8 -*-
"""디자인 라이브러리 미리보기 갤러리.
Design Diversity 60팩 template.pptx를 PowerPoint로 렌더해 팩마다 예시 장을 뽑고,
assets/design-library/gallery.html 한 장에서 묶음별로 고를 수 있게 만든다.
쓰는 법: python scripts/build_design_gallery.py [--pages 1,3,6,10] [--force]
미리보기 그림은 원작(Design Diversity contributors, MIT) 템플릿을 렌더한 것이다. 로컬 전용(.gitignore)."""
import argparse, html, re, sys, time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
IDX = ROOT / "references" / "design-library" / "design-diversity" / "INDEX.md"
TPL = ROOT / "assets" / "design-library" / "design-diversity"
OUT = ROOT / "assets" / "design-library" / "gallery"
sys.stdout.reconfigure(encoding="utf-8")
REMAP_PACKS = {"ppt-hand-drawn-sketch", "ppt-editorial-magazine", "ppt-unikorea-peace-coexistence", "ppt-luxury-editorial-serif", "ppt-soft-pastel-system-deck"}

def parse_index():
    group, packs = "기타", []
    for ln in IDX.read_text(encoding="utf-8").splitlines():
        m = re.match(r"^#{3,4}\s+(.+)", ln)
        if m: group = m.group(1).strip(); continue
        m = re.match(r"^\| \[(.+?)\]\((.+?)/DESIGN\.md\) \| `(.+?)` \| (.+?) \| (.+?) \| (\d+) \| \[보기\]\((.+?)\) \|", ln)
        if m:
            packs.append(dict(group=group, name=m.group(1), slug=m.group(3), use=m.group(4), axes=m.group(5), n=int(m.group(6)), url=m.group(7)))
    return packs

def render(packs, pages, force):
    import win32com.client
    app = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        for i, p in enumerate(packs, 1):
            d = OUT / p["slug"]; d.mkdir(parents=True, exist_ok=True)
            want = [k for k in pages if k <= p["n"]]
            if not force and all((d / f"{k:02d}.jpg").exists() for k in want):
                p["shots"] = want; continue
            f = TPL / p["slug"] / "template.pptx"
            if not f.exists(): print("템플릿 없음", p["slug"]); p["shots"] = []; continue
            if p["slug"] in REMAP_PACKS:  # 원작자 파이프라인이 바꾼 글꼴 이름 → 공식 이름 사본으로 렌더(원본은 그대로)
                import subprocess, tempfile
                w = Path(tempfile.gettempdir()) / "design_gallery_work" / f"{p['slug']}.pptx"; w.parent.mkdir(parents=True, exist_ok=True)
                subprocess.run([sys.executable, str(ROOT / "scripts" / "remap_typefaces.py"), str(f), str(w)], check=True, capture_output=True)
                f = w
            t = time.time(); pres = app.Presentations.Open(str(f), ReadOnly=True, Untitled=False, WithWindow=False)
            try:
                got = []
                for k in want:
                    if k <= pres.Slides.Count:
                        pres.Slides(k).Export(str(d / f"{k:02d}.jpg"), "JPG", 960, 540); got.append(k)
                p["shots"] = got
            finally:
                pres.Close()
            print(f"{i}/{len(packs)} {p['slug']} {len(got)}장 {time.time() - t:.1f}s", flush=True)
    finally:
        app.Quit()

def page(packs):
    e = html.escape
    groups = []
    for p in packs:
        if p["group"] not in groups: groups.append(p["group"])
    nav = "".join(f'<a href="#g{i}">{e(g)}</a>' for i, g in enumerate(groups))
    body = ""
    for gi, g in enumerate(groups):
        cards = ""
        for p in [q for q in packs if q["group"] == g]:
            th = "".join(f'<img loading="lazy" src="gallery/{p["slug"]}/{k:02d}.jpg" alt="">' for k in p.get("shots", []))
            cards += f'''<article id="{e(p["slug"])}"><div class="th">{th}</div>
<div class="meta"><h3>{e(p["name"])}</h3><p class="use">{e(p["use"])}</p><p class="ax">{e(p["axes"])} · {p["n"]}장</p>
<p class="ln"><code>{e(p["slug"])}</code> <a href="../../references/design-library/design-diversity/{p["slug"]}/DESIGN.md">명세</a> <a href="design-diversity/{p["slug"]}/template.pptx">템플릿</a> <a href="{e(p["url"])}">원본</a></p></div></article>'''
        body += f'<section id="g{gi}"><h2>{e(g)}</h2><div class="grid">{cards}</div></section>'
    return f'''<!doctype html><html lang="ko"><meta charset="utf-8"><title>디자인 라이브러리 · 예시 갤러리</title>
<style>
body{{margin:0;font-family:"Pretendard","Malgun Gothic",sans-serif;background:#F4F7FC;color:#1B2740}}
header{{position:sticky;top:0;z-index:5;background:#3770BF;color:#fff;padding:18px 32px}}
header h1{{margin:0 0 8px;font-size:26px}} header p{{margin:0 0 10px;font-size:15px;opacity:.9}}
nav a{{display:inline-block;margin:0 6px 6px 0;padding:6px 14px;border-radius:999px;background:#CEF26D;color:#1B2740;text-decoration:none;font-weight:700;font-size:15px}}
section{{padding:10px 32px 30px}} h2{{font-size:24px;border-left:8px solid #3770BF;padding-left:12px}}
.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(560px,1fr));gap:22px}}
article{{background:#fff;border-radius:16px;overflow:hidden;box-shadow:0 4px 18px #1b274014}}
.th{{display:grid;grid-template-columns:1fr 1fr;gap:3px;background:#dfe5ef}} .th img{{width:100%;display:block;aspect-ratio:16/9;object-fit:cover;cursor:zoom-in}}
.meta{{padding:14px 18px}} h3{{margin:0 0 4px;font-size:20px}} .use{{margin:0;font-size:16px}} .ax{{margin:4px 0;font-size:14px;color:#55627A}}
.ln{{margin:6px 0 0;font-size:14px}} .ln a{{margin-left:8px;color:#3770BF;font-weight:700}} code{{background:#EEF2F8;padding:2px 6px;border-radius:6px}}
#zoom{{position:fixed;inset:0;background:#000c;display:none;align-items:center;justify-content:center;z-index:9}} #zoom img{{max-width:94vw;max-height:94vh}}
</style>
<header><h1>디자인 라이브러리 · 예시 갤러리 ({len(packs)}팩)</h1>
<p>원작: Design Diversity contributors (github.com/epoko77-ai/design-diversity, MIT). 미리보기는 각 팩 template.pptx를 PowerPoint로 렌더한 것. 그림을 누르면 크게.</p><nav>{nav}</nav></header>
{body}<div id="zoom" onclick="this.style.display='none'"><img></div>
<script>document.querySelectorAll('.th img').forEach(i=>i.onclick=()=>{{const z=document.getElementById('zoom');z.querySelector('img').src=i.src;z.style.display='flex'}})</script></html>'''

if __name__ == "__main__":
    ap = argparse.ArgumentParser(); ap.add_argument("--pages", default="1,3,6,10"); ap.add_argument("--force", action="store_true"); a = ap.parse_args()
    packs = parse_index(); print("팩", len(packs))
    render(packs, [int(x) for x in a.pages.split(",")], a.force)
    (ROOT / "assets" / "design-library" / "gallery.html").write_text(page(packs), encoding="utf-8"); print("저장 gallery.html")
