import os, re

ROOT = r"C:\Users\raeda\Downloads\FRA_StudyBook"
DECKS_DIR = os.path.join(ROOT, "decks")


def read(p):
    with open(os.path.join(ROOT, p), encoding="utf-8") as f:
        return f.read()


order = [
    "sections/section_risk-return.html",
    "sections/section_oprisk.html",
    "sections/section_forwards.html",
    "sections/section_options.html",
    "sections/section_bsm.html",
    "sections/section_swaps.html",
    "sections/section_formularef.html",
]

parts = [read("front.html")]
for o in order:
    parts.append(read(o))

# Full slide gallery: every slide of every deck, rendered from the PPTX via LibreOffice.
decks = [
    ("portfolio_risk_return", "Week 1: Portfolio Risk and Return"),
    ("operational_risk", "Week 2: Operational Risk"),
    ("intro_derivatives", "Week 6: Intro to Derivatives"),
    ("futures_hedging", "Week 7: Futures and Risk Hedging"),
    ("forward_futures_pricing", "Week 8: Forward and Futures Prices"),
    ("options", "Week 9: Options"),
    ("pcp_strategies", "Week 10: PCP and Strategies"),
    ("options_questions", "Week 11: Options Questions"),
    ("bsm_greeks", "Week 12: BSM and Greeks"),
    ("swaps", "Week 13: Swaps"),
]

g = ['<section id="gallery">',
     '<h2>Slide gallery <span class="badge new">every slide, all weeks</span></h2>',
     '<div class="callout">Every slide of every lecture deck, rendered straight from the PowerPoint files and grouped by week. Click any slide to open it full size in a new tab.</div>']
total = 0
for slug, title in decks:
    d = os.path.join(DECKS_DIR, slug)
    if not os.path.isdir(d):
        continue
    imgs = sorted(f for f in os.listdir(d) if f.lower().endswith(".png"))
    if not imgs:
        continue
    total += len(imgs)
    g.append(f'<div class="gallery-deck"><h3>{title} '
             f'<span class="deck-count">{len(imgs)} slides</span></h3>'
             f'<div class="gallery-grid">')
    for im in imgs:
        rel = f"decks/{slug}/{im}"
        m = re.match(r"slide_(\d+)", im)
        cap = f"Slide {int(m.group(1))}" if m else im.rsplit(".", 1)[0]
        g.append(f'<a href="{rel}" target="_blank"><img loading="lazy" src="{rel}" '
                 f'alt="{title} {cap}"><div class="cap">{cap}</div></a>')
    g.append('</div></div>')
g.append('</section>')
parts.append("\n".join(g))

parts.append(read("back.html"))

out = os.path.join(ROOT, "index.html")
with open(out, "w", encoding="utf-8") as f:
    f.write("\n".join(parts))

print(f"Built index.html: {os.path.getsize(out):,} bytes, {total} slides in gallery")
