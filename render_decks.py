import os, subprocess, fitz

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
DL = r"C:\Users\raeda\Downloads"
ROOT = r"C:\Users\raeda\Downloads\FRA_StudyBook"
PDFDIR = os.path.join(ROOT, "_pdf")
DECKS = os.path.join(ROOT, "decks")
PROFILE = "file:///" + os.path.join(ROOT, "_lo_profile").replace("\\", "/")
os.makedirs(PDFDIR, exist_ok=True)
os.makedirs(DECKS, exist_ok=True)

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

srcs = [os.path.join(DL, fn) for fn in PPTX.values() if os.path.exists(os.path.join(DL, fn))]
print(f"Converting {len(srcs)} decks to PDF via LibreOffice...")
r = subprocess.run([SOFFICE, "--headless", "-env:UserInstallation=" + PROFILE,
                    "--convert-to", "pdf", "--outdir", PDFDIR] + srcs,
                   capture_output=True, text=True, timeout=600)
print("soffice done, rc=", r.returncode)

summary = []
for slug, fn in PPTX.items():
    base = os.path.splitext(fn)[0]
    pdf = os.path.join(PDFDIR, base + ".pdf")
    if not os.path.exists(pdf):
        summary.append((slug, "NO PDF"))
        continue
    out = os.path.join(DECKS, slug)
    os.makedirs(out, exist_ok=True)
    doc = fitz.open(pdf)
    for i in range(len(doc)):
        doc[i].get_pixmap(matrix=fitz.Matrix(2, 2)).save(os.path.join(out, f"slide_{i+1:02d}.png"))
    summary.append((slug, f"{len(doc)} slides"))
    doc.close()

for s in summary:
    print(s)
print("DONE")
