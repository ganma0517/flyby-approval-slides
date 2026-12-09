#!/usr/bin/env python3
"""Convert the LCW flyby deck (.pptx) to a single self-contained HTML deck.

The deck is built programmatically (rect / line / ellipse / textbox only, no
tables, no groups, no rotation), so every shape can be re-emitted as absolutely
positioned HTML + per-shape SVG overlays at the original EMU geometry. Vector
figures stored as EMF cannot be decoded here; they are replaced by crops
rendered from the matching page of the companion PDF (see --fig-dir).

Usage:
    python3 src/pptx_to_html.py out/LCW_20261116.pptx out/LCW_20261116.html \
        --fig-dir _scratch/figs --title "Rally or Accountability?"
"""

from __future__ import annotations

import argparse
import base64
import html
import mimetypes
import os
import re
import zipfile
from xml.etree import ElementTree as ET

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"a": A, "p": P, "r": R}

EMU_PER_PT = 12700.0
PX_PER_PT = 4.0 / 3.0          # 960 pt slide width rendered as 1280 px
REF_PX = 1280.0                # reference slide width for cqw units


def q(tag: str) -> str:
    pre, local = tag.split(":")
    return "{%s}%s" % (NS[pre], local)


def pt_to_cqw(pt: float) -> float:
    """Point size -> container-query width units of the slide box."""
    return pt * PX_PER_PT / REF_PX * 100.0


def emu_to_cqw(emu: float) -> float:
    return pt_to_cqw(emu / EMU_PER_PT)


def fmt(v: float, nd: int = 4) -> str:
    s = f"{v:.{nd}f}".rstrip("0").rstrip(".")
    return s or "0"


class Deck:
    def __init__(self, path: str, fig_dir: str | None):
        self.zf = zipfile.ZipFile(path)
        self.fig_dir = fig_dir
        self.media_cache: dict[str, str] = {}
        pres = ET.fromstring(self.zf.read("ppt/presentation.xml"))
        sz = pres.find("p:sldSz", NS)
        self.cx = int(sz.get("cx"))
        self.cy = int(sz.get("cy"))
        rels = self._rels("ppt/presentation.xml")
        self.slides = [
            "ppt/" + rels[s.get(q("r:id"))].lstrip("/").replace("../", "")
            for s in pres.find("p:sldIdLst", NS)
        ]

    # ---------- package helpers ----------
    def _rels(self, part: str) -> dict[str, str]:
        d, base = os.path.split(part)
        rels_path = f"{d}/_rels/{base}.rels"
        out: dict[str, str] = {}
        if rels_path not in self.zf.namelist():
            return out
        for rel in ET.fromstring(self.zf.read(rels_path)):
            out[rel.get("Id")] = rel.get("Target")
        return out

    def _data_uri(self, zip_path: str) -> str:
        if zip_path in self.media_cache:
            return self.media_cache[zip_path]
        blob = self.zf.read(zip_path)
        mime = mimetypes.guess_type(zip_path)[0] or "application/octet-stream"
        uri = "data:%s;base64,%s" % (mime, base64.b64encode(blob).decode())
        self.media_cache[zip_path] = uri
        return uri

    def _fig_uri(self, slide_no: int) -> str | None:
        if not self.fig_dir:
            return None
        path = os.path.join(self.fig_dir, f"fig{slide_no}.png")
        if not os.path.exists(path):
            return None
        if path in self.media_cache:
            return self.media_cache[path]
        with open(path, "rb") as fh:
            uri = "data:image/png;base64," + base64.b64encode(fh.read()).decode()
        self.media_cache[path] = uri
        return uri

    # ---------- drawing helpers ----------
    @staticmethod
    def _color(el) -> str | None:
        if el is None:
            return None
        srgb = el.find(".//a:srgbClr", NS)
        if srgb is None:
            return None
        alpha = srgb.find("a:alpha", NS)
        hexv = srgb.get("val")
        if alpha is not None:
            a = int(alpha.get("val")) / 100000.0
            r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
            return f"rgba({r},{g},{b},{fmt(a, 3)})"
        return "#" + hexv

    @staticmethod
    def _xfrm(sp):
        x = sp.find(".//a:xfrm", NS)
        if x is None:
            return None
        off, ext = x.find("a:off", NS), x.find("a:ext", NS)
        if off is None or ext is None:
            return None
        return (
            int(off.get("x")), int(off.get("y")),
            int(ext.get("cx")), int(ext.get("cy")),
            x.get("flipH") == "1", x.get("flipV") == "1",
        )

    def _box_style(self, geo) -> str:
        x, y, cx, cy, *_ = geo
        return (
            f"left:{fmt(x / self.cx * 100)}%;top:{fmt(y / self.cy * 100)}%;"
            f"width:{fmt(cx / self.cx * 100)}%;height:{fmt(cy / self.cy * 100)}%"
        )

    # ---------- text ----------
    def _text_html(self, tx) -> str:
        body = tx.find("a:bodyPr", NS)
        paras: list[str] = []
        for p in tx.findall("a:p", NS):
            ppr = p.find("a:pPr", NS)
            css = []
            algn = ppr.get("algn") if ppr is not None else None
            css.append("text-align:" + {"ctr": "center", "r": "right", "just": "justify"}.get(algn, "left"))
            lnspc = p.find("a:pPr/a:lnSpc/a:spcPct", NS)
            if lnspc is not None:
                css.append(f"line-height:{fmt(int(lnspc.get('val')) / 100000.0, 3)}")
            spcbef = p.find("a:pPr/a:spcBef/a:spcPts", NS)
            if spcbef is not None:
                css.append(f"margin-top:{fmt(pt_to_cqw(int(spcbef.get('val')) / 100.0))}cqw")
            marl = ppr.get("marL") if ppr is not None else None
            if marl and int(marl):
                css.append(f"padding-left:{fmt(emu_to_cqw(int(marl)))}cqw")
            runs: list[str] = []
            for node in p:
                if node.tag == q("a:br"):
                    runs.append("<br>")
                    continue
                if node.tag != q("a:r"):
                    continue
                rpr = node.find("a:rPr", NS)
                t = node.find("a:t", NS)
                txt = html.escape(t.text or "") if t is not None else ""
                rcss = []
                if rpr is not None:
                    if rpr.get("sz"):
                        rcss.append(f"font-size:{fmt(pt_to_cqw(int(rpr.get('sz')) / 100.0))}cqw")
                    if rpr.get("b") == "1":
                        rcss.append("font-weight:700")
                    if rpr.get("i") == "1":
                        rcss.append("font-style:italic")
                    if rpr.get("u") not in (None, "none"):
                        rcss.append("text-decoration:underline")
                    if rpr.get("spc"):
                        rcss.append(f"letter-spacing:{fmt(pt_to_cqw(int(rpr.get('spc')) / 100.0))}cqw")
                    col = self._color(rpr.find("a:solidFill", NS))
                    if col:
                        rcss.append("color:" + col)
                runs.append(f'<span style="{";".join(rcss)}">{txt}</span>' if rcss else txt)
            if not runs:
                runs.append("<br>")
            paras.append(f'<p style="{";".join(css)}">{"".join(runs)}</p>')
        if not paras:
            return ""
        anchor = (body.get("anchor") if body is not None else None) or "t"
        just = {"t": "flex-start", "ctr": "center", "b": "flex-end"}.get(anchor, "flex-start")
        ins = {}
        for key, attr, dflt in (("left", "lIns", 91440), ("right", "rIns", 91440),
                                ("top", "tIns", 45720), ("bottom", "bIns", 45720)):
            v = body.get(attr) if body is not None else None
            ins[key] = int(v) if v is not None else dflt
        pad = ";".join(
            f"padding-{k}:{fmt(emu_to_cqw(v))}cqw" for k, v in ins.items() if v
        )
        style = f"justify-content:{just}" + (";" + pad if pad else "")
        return f'<div class="tx" style="{style}">{"".join(paras)}</div>'

    # ---------- shapes ----------
    def _svg_layer(self, inner: str) -> str:
        return (
            f'<svg class="ov" viewBox="0 0 {self.cx} {self.cy}" '
            f'preserveAspectRatio="none">{inner}</svg>'
        )

    def _line(self, sp, geo, idx: int) -> str:
        x, y, cx, cy, fh, fv = geo
        x1, x2 = (x + cx, x) if fh else (x, x + cx)
        y1, y2 = (y + cy, y) if fv else (y, y + cy)
        ln = sp.find(".//a:ln", NS)
        w = int(ln.get("w")) if (ln is not None and ln.get("w")) else 9525
        col = self._color(ln.find("a:solidFill", NS)) if ln is not None else None
        if ln is not None and ln.find("a:noFill", NS) is not None:
            return ""
        col = col or "#282828"
        dash = ln.find("a:prstDash", NS) if ln is not None else None
        extra = ""
        if dash is not None and dash.get("val") in ("dash", "sysDash", "lgDash"):
            extra += f' stroke-dasharray="{w * 3},{w * 2}"'
        marker = ""
        if ln is not None and ln.find("a:tailEnd", NS) is not None:
            mid = f"ar{idx}"
            marker = (
                f'<defs><marker id="{mid}" markerWidth="4" markerHeight="4" refX="3.2" refY="2" '
                f'orient="auto" markerUnits="strokeWidth">'
                f'<path d="M0,0 L4,2 L0,4 z" fill="{col}"/></marker></defs>'
            )
            extra += f' marker-end="url(#{mid})"'
        return self._svg_layer(
            marker + f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{col}" '
            f'stroke-width="{max(w, 6350)}" stroke-linecap="butt"{extra}/>'
        )

    def _ellipse(self, sp, geo) -> str:
        x, y, cx, cy, *_ = geo
        fill = self._color(sp.find("p:spPr/a:solidFill", NS)) or "none"
        ln = sp.find("p:spPr/a:ln", NS)
        stroke = self._color(ln.find("a:solidFill", NS)) if ln is not None else None
        sw = int(ln.get("w")) if (ln is not None and ln.get("w")) else 0
        extra = f' stroke="{stroke}" stroke-width="{sw}"' if stroke and sw else ""
        return self._svg_layer(
            f'<ellipse cx="{x + cx / 2}" cy="{y + cy / 2}" rx="{cx / 2}" ry="{cy / 2}" '
            f'fill="{fill}"{extra}/>'
        )

    def _rect(self, sp, geo) -> str:
        css = [self._box_style(geo)]
        fill = self._color(sp.find("p:spPr/a:solidFill", NS))
        if fill:
            css.append("background:" + fill)
        ln = sp.find("p:spPr/a:ln", NS)
        if ln is not None and ln.find("a:noFill", NS) is None:
            col = self._color(ln.find("a:solidFill", NS))
            w = int(ln.get("w") or 0)
            if col and w:
                css.append(f"border:{fmt(emu_to_cqw(w))}cqw solid {col}")
        rnd = sp.find(".//a:prstGeom[@prst='roundRect']", NS)
        if rnd is not None:
            css.append("border-radius:1.2cqw")
        tx = sp.find("p:txBody", NS)
        inner = self._text_html(tx) if tx is not None else ""
        return f'<div class="sh" style="{";".join(css)}">{inner}</div>'

    @staticmethod
    def _panel_for(geo, panels):
        """Smallest filled rect on the slide that the picture sits in, if any."""
        x, y, cx, cy, *_ = geo
        mx, my = x + cx / 2, y + cy / 2
        fits = [p for p in panels
                if p[0] <= mx <= p[0] + p[2] and p[1] <= my <= p[1] + p[3]]
        return min(fits, key=lambda p: p[2] * p[3]) if fits else None

    def _pic(self, pic, rels, slide_no: int, panels) -> str:
        geo = self._xfrm(pic)
        if geo is None:
            return ""
        blip = pic.find(".//a:blip", NS)
        rid = blip.get(q("r:embed")) if blip is not None else None
        target = rels.get(rid, "") if rid else ""
        zip_path = "ppt/" + target.replace("../", "")
        if zip_path.lower().endswith(".emf"):
            uri = self._fig_uri(slide_no)
            if uri is None:
                return (f'<div class="sh missing" style="{self._box_style(geo)}">'
                        f'[vector figure not converted: {html.escape(os.path.basename(target))}]</div>')
        else:
            uri = self._data_uri(zip_path)
        x, y, cx, cy, *_ = geo
        panel = self._panel_for(geo, panels)
        if panel:
            px, py, pcx, pcy = panel[:4]
            cl = (max(x, px), max(y, py), min(x + cx, px + pcx), min(y + cy, py + pcy))
            if (cl[0], cl[1], cl[2], cl[3]) != (x, y, x + cx, y + cy) and cl[2] > cl[0] and cl[3] > cl[1]:
                # crop (not shrink): clipping window at the intersection, image kept
                # at its original box and offset inside it.
                box = (cl[0], cl[1], cl[2] - cl[0], cl[3] - cl[1])
                inner = (
                    f"position:absolute;"
                    f"left:{fmt((x - cl[0]) / (cl[2] - cl[0]) * 100)}%;"
                    f"top:{fmt((y - cl[1]) / (cl[3] - cl[1]) * 100)}%;"
                    f"width:{fmt(cx / (cl[2] - cl[0]) * 100)}%;"
                    f"height:{fmt(cy / (cl[3] - cl[1]) * 100)}%"
                )
                return (f'<div class="sh" style="{self._box_style(box)};overflow:hidden">'
                        f'<img src="{uri}" alt="" style="{inner}"></div>')
        return (f'<div class="sh" style="{self._box_style(geo)}">'
                f'<img src="{uri}" alt=""></div>')

    # ---------- slide / notes ----------
    def slide_html(self, idx: int) -> str:
        part = self.slides[idx]
        rels = self._rels(part)
        root = ET.fromstring(self.zf.read(part))
        tree = root.find("p:cSld/p:spTree", NS)
        out: list[str] = []
        panels: list[tuple] = []
        for n, node in enumerate(tree):
            if node.tag == q("p:sp"):
                geo = self._xfrm(node)
                if geo is None:
                    continue
                prst = node.find(".//a:prstGeom", NS)
                kind = prst.get("prst") if prst is not None else "rect"
                if (kind == "rect" and node.find("p:spPr/a:solidFill", NS) is not None
                        and geo[2] > self.cx * 0.3 and geo[3] > self.cy * 0.3):
                    panels.append(geo)
                if kind == "line":
                    out.append(self._line(node, geo, n + idx * 1000))
                elif kind == "ellipse":
                    out.append(self._ellipse(node, geo))
                    tx = node.find("p:txBody", NS)
                    if tx is not None and node.findall(".//a:t", NS):
                        out.append(f'<div class="sh" style="{self._box_style(geo)}">'
                                   f'{self._text_html(tx)}</div>')
                else:
                    out.append(self._rect(node, geo))
            elif node.tag == q("p:cxnSp"):
                geo = self._xfrm(node)
                if geo is not None:
                    out.append(self._line(node, geo, n + idx * 1000))
            elif node.tag == q("p:pic"):
                out.append(self._pic(node, rels, idx + 1, panels))
        return "".join(out)

    def title_of(self, idx: int) -> str:
        root = ET.fromstring(self.zf.read(self.slides[idx]))
        for sp in root.iter(q("p:sp")):
            txt = "".join(t.text or "" for t in sp.findall(".//a:t", NS)).strip()
            if txt and not re.fullmatch(r"\d+\s*/\s*\d+", txt):
                return txt
        return f"Slide {idx + 1}"


CSS = """
:root{--ink:#13476C;--muted:#5a6b78;--line:#D9DEE3;--bg:#eef1f4;--panel:#fff}
:root:not([data-theme="light"]) {}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:#282828;
 font-family:Arial,"Helvetica Neue","PingFang TC","Heiti TC",sans-serif}
header{position:sticky;top:0;z-index:20;display:flex;gap:.75rem;align-items:center;
 padding:.55rem .9rem;background:var(--ink);color:#fff;font-size:.86rem}
header b{font-weight:700;letter-spacing:.02em}
header .sp{flex:1}
header button,header select{font:inherit;color:#fff;background:rgba(255,255,255,.14);
 border:1px solid rgba(255,255,255,.3);border-radius:4px;padding:.22rem .6rem;cursor:pointer}
header button:hover{background:rgba(255,255,255,.26)}
header select option{color:#111}
main{max-width:min(1280px,calc((100vh - 7.5rem) * 16 / 9));margin:0 auto;padding:.8rem .9rem 3rem}
.stage{position:relative;width:100%;aspect-ratio:16/9;background:#fff;
 border:1px solid var(--line);box-shadow:0 2px 14px rgba(19,71,108,.12);
 container-type:inline-size;overflow:hidden}
.slide{position:absolute;inset:0;display:none}
.slide.on{display:block}
.sh{position:absolute;display:flex;flex-direction:column}
.sh>.tx{display:flex;flex-direction:column;width:100%;height:100%}
.sh p{margin:0;font-size:1.4cqw;line-height:1.25}
.sh img{width:100%;height:100%;object-fit:contain}
.missing{align-items:center;justify-content:center;color:#b00;font-size:1.4cqw;
 border:1px dashed #b00;text-align:center}
svg.ov{position:absolute;inset:0;width:100%;height:100%;overflow:visible}
.bar{display:flex;align-items:center;gap:.6rem;margin:.7rem 0 0;font-size:.85rem;color:var(--muted)}
.bar .sp{flex:1}
.hint{font-size:.78rem;color:var(--muted);margin-top:.8rem}
@media print{
 header,.bar,.hint{display:none}
 body{background:#fff}
 main{max-width:none;padding:0}
 .stage{page-break-after:always;border:0;box-shadow:none;width:100%}
 .slide{display:block;position:relative;page-break-after:always}
 .deck-print .stage{aspect-ratio:16/9}
}
"""

JS = """
const slides=[...document.querySelectorAll('.slide')];
const sel=document.getElementById('jump');
let i=0;
function show(n){
  i=Math.max(0,Math.min(slides.length-1,n));
  slides.forEach((s,k)=>s.classList.toggle('on',k===i));
  document.getElementById('pos').textContent=(i+1)+' / '+slides.length;
  sel.value=i;
  history.replaceState(null,'','#'+(i+1));
}
document.addEventListener('keydown',e=>{
  if(e.target.tagName==='SELECT')return;
  if(e.key==='ArrowRight'||e.key==='PageDown'||e.key===' ')  {show(i+1);e.preventDefault();}
  if(e.key==='ArrowLeft' ||e.key==='PageUp')  {show(i-1);e.preventDefault();}
  if(e.key==='Home'){show(0);}
  if(e.key==='End'){show(slides.length-1);}
});
document.getElementById('prev').onclick=()=>show(i-1);
document.getElementById('next').onclick=()=>show(i+1);
sel.onchange=()=>show(+sel.value);
show(parseInt(location.hash.slice(1)||'1',10)-1);
"""


def build(pptx: str, out_path: str, fig_dir: str | None, title: str) -> None:
    deck = Deck(pptx, fig_dir)
    stages, options = [], []
    for idx in range(len(deck.slides)):
        stages.append(f'<section class="slide" id="s{idx + 1}">{deck.slide_html(idx)}</section>')
        options.append(f'<option value="{idx}">{idx + 1}. {html.escape(deck.title_of(idx))}</option>')
    doc = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<style>{CSS}</style>
</head>
<body>
<header>
  <b>{html.escape(title)}</b>
  <span class="sp"></span>
  <select id="jump" title="跳頁">{''.join(options)}</select>
  <button id="prev">&larr;</button>
  <span id="pos">1 / {len(deck.slides)}</span>
  <button id="next">&rarr;</button>
</header>
<main>
  <div class="stage">{''.join(stages)}</div>
  <p class="hint">鍵盤：← → 換頁、Home/End 跳首末頁；列印可輸出全部投影片。</p>
</main>
<script>{JS}</script>
</body>
</html>
"""
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write(doc)
    size = os.path.getsize(out_path) / 1024 / 1024
    print(f"wrote {out_path}  ({len(deck.slides)} slides, {size:.2f} MB)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("out")
    ap.add_argument("--fig-dir", default=None,
                    help="directory holding fig<N>.png replacements for EMF pictures")
    ap.add_argument("--title", default="Presentation")
    args = ap.parse_args()
    build(args.pptx, args.out, args.fig_dir, args.title)
