import io, os, re
from typing import Any, Dict, List, Optional
from fastapi import FastAPI, Header, HTTPException
from fastapi.responses import Response
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Emu, Inches, Pt
from pydantic import BaseModel

app = FastAPI(title="Country PPTX generator")
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
CHART_TYPES = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE}

class Request(BaseModel):
    country: str
    deck: Dict[str, Any]

def _open_presentation():
    path = os.environ.get("TEMPLATE_PATH", "template.pptx")
    if os.path.exists(path):
        prs = Presentation(path)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    lst = prs.slides._sldIdLst
    for s in list(lst):
        prs.part.drop_rel(s.rId)
        lst.remove(s)
    return prs

def _layout(prs, env, default):
    idx = int(os.environ.get(env, default))
    return prs.slide_layouts[min(idx, len(prs.slide_layouts) - 1)]

def _set_title(slide, text):
    if slide.shapes.title is not None:
        slide.shapes.title.text = text or ""

def _box(prs):
    return (Emu(int(prs.slide_width * 0.06)), Emu(int(prs.slide_height * 0.24)),
            Emu(int(prs.slide_width * 0.88)), Emu(int(prs.slide_height * 0.64)))

def _num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(re.sub(r"[^0-9.\-]", "", str(v)))
    except ValueError:
        return 0.0

def title_slide(prs, deck, country):
    s = prs.slides.add_slide(_layout(prs, "LAYOUT_TITLE", 0))
    _set_title(s, deck.get("title") or country)
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 1:
            ph.text = deck.get("subtitle") or ""

def summary_slide(prs, deck):
    s = prs.slides.add_slide(_layout(prs, "LAYOUT_TITLE_ONLY", 5))
    _set_title(s, "Executive summary")
    left, top, width, height = _box(prs)
    tf = s.shapes.add_textbox(left, top, width, Emu(int(height * 0.4))).text_frame
    tf.word_wrap = True
    tf.text = deck.get("executive_summary") or ""
    tf.paragraphs[0].font.size = Pt(20)
    kpis = (deck.get("kpis") or [])[:4]
    if kpis:
        gap = Emu(int(width * 0.02))
        cw = Emu(int((width - gap * (len(kpis) - 1)) / len(kpis)))
        for i, k in enumerate(kpis):
            shp = s.shapes.add_textbox(Emu(left + i * (cw + gap)), Emu(top + int(height * 0.5)), cw, Emu(int(height * 0.4)))
            shp.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
            f = shp.text_frame
            f.word_wrap = True
            f.text = str(k.get("value", ""))
            f.paragraphs[0].font.size = Pt(32)
            f.paragraphs[0].font.bold = True
            p = f.add_paragraph()
            p.text = str(k.get("label", ""))
            p.font.size = Pt(14)

def insights_slide(prs, deck):
    items = deck.get("key_insights") or []
    if not items:
        return
    s = prs.slides.add_slide(_layout(prs, "LAYOUT_CONTENT", 1))
    _set_title(s, "Key insights")
    body = next((p for p in s.placeholders if p.placeholder_format.idx == 1), None)
    if body is None:
        body = s.shapes.add_textbox(*_box(prs))
    tf = body.text_frame
    tf.word_wrap = True
    for i, t in enumerate(items):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.text = str(t)
        para.font.size = Pt(20)

def table_slide(prs, deck):
    t = deck.get("table") or {}
    cols, rows = t.get("columns") or [], (t.get("rows") or [])[:12]
    if not cols or not rows:
        return
    s = prs.slides.add_slide(_layout(prs, "LAYOUT_TITLE_ONLY", 5))
    _set_title(s, t.get("title") or "Data")
    left, top, width, height = _box(prs)
    rh = min(Emu(int(height / (len(rows) + 1))), Inches(0.5))
    table = s.shapes.add_table(len(rows) + 1, len(cols), left, top, width, Emu(rh * (len(rows) + 1))).table
    for c, n in enumerate(cols):
        table.cell(0, c).text = str(n)
    for r, row in enumerate(rows, start=1):
        for c in range(len(cols)):
            table.cell(r, c).text = str(row[c]) if c < len(row) else ""
    for r in range(len(rows) + 1):
        for c in range(len(cols)):
            for para in table.cell(r, c).text_frame.paragraphs:
                para.font.size = Pt(14)

def chart_slide(prs, spec):
    cats = [str(c) for c in (spec.get("categories") or [])]
    series = spec.get("series") or []
    if not cats or not series:
        return
    ctype = CHART_TYPES.get(str(spec.get("type", "bar")).lower(), XL_CHART_TYPE.COLUMN_CLUSTERED)
    data = CategoryChartData()
    data.categories = cats
    for ser in series:
        vals = [_num(v) for v in (ser.get("values") or [])][: len(cats)]
        vals += [0.0] * (len(cats) - len(vals))
        data.add_series(str(ser.get("name", "Series")), vals)
        if ctype == XL_CHART_TYPE.PIE:
            break
    s = prs.slides.add_slide(_layout(prs, "LAYOUT_TITLE_ONLY", 5))
    _set_title(s, spec.get("title") or "Chart")
    left, top, width, height = _box(prs)
    chart = s.shapes.add_chart(ctype, left, top, width, height, data).chart
    chart.has_legend = len(series) > 1 or ctype == XL_CHART_TYPE.PIE
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False

@app.get("/health")
def health():
    return {"ok": True}

@app.post("/generate")
def generate(req: Request, x_api_key: Optional[str] = Header(default=None)):
    expected = os.environ.get("API_KEY")
    if not expected or x_api_key != expected:
        raise HTTPException(status_code=401, detail="invalid api key")
    deck = req.deck or {}
    prs = _open_presentation()
    title_slide(prs, deck, req.country)
    summary_slide(prs, deck)
    insights_slide(prs, deck)
    table_slide(prs, deck)
    for spec in (deck.get("charts") or [])[:3]:
        chart_slide(prs, spec)
    if deck.get("speaker_notes"):
        prs.slides[0].notes_slide.notes_text_frame.text = str(deck["speaker_notes"])
    buf = io.BytesIO()
    prs.save(buf)
    safe = re.sub(r'[\\/:*?"<>|]+', "_", req.country).strip() or "country"
    return Response(content=buf.getvalue(), media_type=PPTX_MIME,
                    headers={"Content-Disposition": f'attachment; filename="{safe}.pptx"'})
