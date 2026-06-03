import os, fitz
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from docx import Document

DL = r"C:\Users\raeda\Downloads"
OUT = r"C:\Users\raeda\Downloads\FRA_StudyBook"
NOTES = os.path.join(OUT, "notes")
SLIDES = os.path.join(OUT, "slides")
os.makedirs(NOTES, exist_ok=True)
os.makedirs(SLIDES, exist_ok=True)

PPTX = {
    "portfolio_risk_return": "AF4012– Portfolio Risk and Return.pptx",
    "operational_risk": "Week 02 Operational, Technology, and Systemic Risks in Fintech.pptx",
    "intro_derivatives": "Week 06 Intro to Derivatives.pptx",
    "futures_hedging": "Week 07 Futures & Risk Hedging.pptx",
    "forward_futures_pricing": "Week 08- Determination of Forward and Futures Prices.pptx",
    "options": "Week 09 Options.pptx",
    "pcp_strategies": "Week 10 PCP and Strategies.pptx",
    "options_questions": "Week 11 Options Questions.pptx",
    "bsm_greeks": "Week 12 BSM and Greeks.pptx",
    "swaps": "Week 13 Swaps.pptx",
}
DOCX = {
    "intro_derivatives_doc": "Week 6 and 7 Intro to Derivatives.docx",
    "practice_sessional2": "Practice Questions for Sessional II.docx",
}
PDF = {
    "formula_sheet": "Formula Sheet Derivatives.pdf",
}


def shape_text(shape):
    out = []
    if shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            t = "".join(r.text for r in p.runs) or p.text
            if t.strip():
                out.append(("  " * (p.level or 0)) + t.strip())
    if shape.has_table:
        for row in shape.table.rows:
            out.append(" | ".join(c.text.strip() for c in row.cells))
    return out


summary = []

for slug, fn in PPTX.items():
    path = os.path.join(DL, fn)
    if not os.path.exists(path):
        summary.append((slug, "MISSING", fn)); continue
    prs = Presentation(path)
    imgdir = os.path.join(SLIDES, slug); os.makedirs(imgdir, exist_ok=True)
    lines = [f"# {fn}", f"slug={slug} slides={len(prs.slides)}", ""]
    chars = 0; ic = 0
    for i, slide in enumerate(prs.slides, 1):
        lines.append(f"\n===== SLIDE {i} =====")
        for shape in slide.shapes:
            for t in shape_text(shape):
                lines.append(t); chars += len(t)
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    img = shape.image; ic += 1
                    fn_img = f"s{i:02d}_img{ic}.{img.ext}"
                    if len(img.blob) > 9000:  # skip tiny logos/bullets
                        with open(os.path.join(imgdir, fn_img), "wb") as f:
                            f.write(img.blob)
                except Exception:
                    pass
        if slide.has_notes_slide:
            nt = slide.notes_slide.notes_text_frame.text.strip()
            if nt:
                lines.append("[NOTES] " + nt)
    with open(os.path.join(NOTES, f"pptx_{slug}.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    summary.append((slug, len(prs.slides), f"{chars} chars", f"{ic} imgs>9KB"))

for slug, fn in DOCX.items():
    path = os.path.join(DL, fn)
    if not os.path.exists(path):
        summary.append((slug, "MISSING", fn)); continue
    doc = Document(path)
    lines = [f"# {fn}", f"slug={slug}", ""]
    for p in doc.paragraphs:
        if p.text.strip():
            pre = "## " if p.style and p.style.name.startswith("Heading") else ""
            lines.append(pre + p.text.strip())
    for ti, tbl in enumerate(doc.tables, 1):
        lines.append(f"\n[TABLE {ti}]")
        for row in tbl.rows:
            lines.append(" | ".join(c.text.strip() for c in row.cells))
    with open(os.path.join(NOTES, f"docx_{slug}.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    summary.append((slug, "docx", f"{sum(len(p.text) for p in doc.paragraphs)} chars"))

for slug, fn in PDF.items():
    path = os.path.join(DL, fn)
    if not os.path.exists(path):
        summary.append((slug, "MISSING", fn)); continue
    doc = fitz.open(path)
    deck = os.path.join(SLIDES, slug); os.makedirs(deck, exist_ok=True)
    lines = [f"# {fn}", f"slug={slug} pages={len(doc)}", ""]
    for i in range(len(doc)):
        page = doc[i]
        lines.append(f"\n===== PAGE {i+1} =====")
        lines.append(page.get_text("text").strip())
        page.get_pixmap(matrix=fitz.Matrix(2, 2)).save(os.path.join(deck, f"page_{i+1:02d}.png"))
    with open(os.path.join(NOTES, f"pdf_{slug}.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    summary.append((slug, f"{len(doc)} pages", "pdf+png"))
    doc.close()

for s in summary:
    print(s)
print("DONE")
