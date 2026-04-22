import os, json, re, tempfile
from flask import Flask, request, jsonify, render_template, send_file
import requests as http_requests

app = Flask(__name__)

# ── Helpers ───────────────────────────────────────────────────────────────────

def call_gemini(api_key, prompt):
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={api_key}"
    resp = http_requests.post(url, json={"contents": [{"parts": [{"text": prompt}]}]}, timeout=60)
    resp.raise_for_status()
    return resp.json()["candidates"][0]["content"]["parts"][0]["text"]

def extract_docx(path):
    from docx import Document
    doc = Document(path)
    return "\n".join(p.text for p in doc.paragraphs if p.text.strip())

def extract_gdoc(url):
    match = re.search(r"/d/([a-zA-Z0-9_-]+)", url)
    if not match:
        raise ValueError("Invalid Google Doc URL")
    export = f"https://docs.google.com/document/d/{match.group(1)}/export?format=txt"
    r = http_requests.get(export, timeout=20)
    r.raise_for_status()
    return r.text

def build_pdf(output_path, subject, study_guide, flashcards):
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                     HRFlowable, PageBreak, Table, TableStyle)
    import datetime

    doc = SimpleDocTemplate(output_path, pagesize=letter,
                            rightMargin=72, leftMargin=72,
                            topMargin=72, bottomMargin=72)
    styles = getSampleStyleSheet()
    story = []

    # Styles
    cover_title = ParagraphStyle("CT", parent=styles["Title"], fontSize=28,
                                  spaceAfter=12, alignment=TA_CENTER,
                                  textColor=colors.HexColor("#2563EB"))
    cover_sub   = ParagraphStyle("CS", parent=styles["Normal"], fontSize=13,
                                  spaceAfter=6, alignment=TA_CENTER,
                                  textColor=colors.HexColor("#64748B"))
    h1   = ParagraphStyle("H1", parent=styles["Heading1"], fontSize=15,
                           textColor=colors.HexColor("#1E40AF"), spaceBefore=12, spaceAfter=5)
    body = ParagraphStyle("Body", parent=styles["Normal"], fontSize=11, leading=16, spaceAfter=5)
    blt  = ParagraphStyle("Blt",  parent=styles["Normal"], fontSize=11, leading=16,
                           leftIndent=16, spaceAfter=3)
    card_q = ParagraphStyle("CQ", parent=styles["Normal"], fontSize=11, leading=15,
                              textColor=colors.HexColor("#1E40AF"), fontName="Helvetica-Bold")
    card_a = ParagraphStyle("CA", parent=styles["Normal"], fontSize=11, leading=15,
                              textColor=colors.HexColor("#374151"))

    # Cover
    story += [
        Spacer(1, 1.8*inch),
        Paragraph(subject or "Study Guide", cover_title),
        Paragraph("Study Guide &amp; Flashcards", cover_sub),
        Paragraph(datetime.date.today().strftime("%B %d, %Y"), cover_sub),
        Paragraph(f"{len(flashcards)} flashcards", cover_sub),
        PageBreak(),
    ]

    # Study guide
    story.append(Paragraph("Study Guide", h1))
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#2563EB")))
    story.append(Spacer(1, 0.1*inch))

    for line in study_guide.split("\n"):
        line = line.strip()
        if not line:
            story.append(Spacer(1, 0.05*inch))
        elif re.match(r"^#{1,2}\s", line) or re.match(r"^\*\*[^*]+\*\*:?\s*$", line):
            txt = re.sub(r"^#+\s*", "", line).replace("**", "")
            story.append(Paragraph(txt, h1))
            story.append(HRFlowable(width="100%", thickness=0.5,
                                     color=colors.HexColor("#BFDBFE")))
        elif re.match(r"^[-•*]\s", line):
            txt = "• " + re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", line[2:])
            story.append(Paragraph(txt, blt))
        else:
            txt = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", line)
            story.append(Paragraph(txt, body))

    story.append(PageBreak())

    # Flashcards
    story.append(Paragraph("Flashcards", h1))
    story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#2563EB")))
    story.append(Spacer(1, 0.1*inch))

    for i, card in enumerate(flashcards):
        if i > 0 and i % 2 == 0:
            story.append(PageBreak())
        t = Table(
            [[Paragraph(f"<b>Q{i+1}:</b> {card['question']}", card_q)],
             [Paragraph("<font color='#9CA3AF'>─────────────────────────────</font>", card_a)],
             [Paragraph(f"<b>A:</b> {card['answer']}", card_a)]],
            colWidths=[6.5*inch]
        )
        t.setStyle(TableStyle([
            ("BOX",        (0,0), (-1,-1), 1,   colors.HexColor("#BFDBFE")),
            ("BACKGROUND", (0,0), (-1, 0), colors.HexColor("#EFF6FF")),
            ("BACKGROUND", (0,2), (-1,-1), colors.white),
            ("TOPPADDING",    (0,0), (-1,-1), 8),
            ("BOTTOMPADDING", (0,0), (-1,-1), 8),
            ("LEFTPADDING",   (0,0), (-1,-1), 12),
            ("RIGHTPADDING",  (0,0), (-1,-1), 12),
        ]))
        story.append(t)
        story.append(Spacer(1, 0.15*inch))

    doc.build(story)

# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/generate", methods=["POST"])
def generate():
    api_key = os.environ.get("GEMINI_API_KEY", "")
    if not api_key:
        return jsonify({"error": "GEMINI_API_KEY is not set on the server."}), 500

    subject        = request.form.get("subject", "").strip()
    flashcard_count = int(request.form.get("flashcard_count", 20))
    google_doc_url  = request.form.get("google_doc_url", "").strip()
    text = ""

    try:
        if "doc_file" in request.files and request.files["doc_file"].filename:
            f = request.files["doc_file"]
            with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
                f.save(tmp.name)
                text = extract_docx(tmp.name)
        elif google_doc_url:
            text = extract_gdoc(google_doc_url)
        else:
            text = request.form.get("paste_text", "").strip()

        if len(text.strip()) < 30:
            return jsonify({"error": "Document is too short or empty."}), 400

        truncated = text[:12000]

        guide = call_gemini(api_key, f"""You are an expert study guide creator.
Given the following text, produce a structured study guide with sections:
## Overview, ## Key Concepts, ## Important Definitions, ## Key Takeaways

Text: \"\"\"{truncated}\"\"\"
""")

        raw_cards = call_gemini(api_key, f"""Produce exactly {flashcard_count} flashcard pairs as JSON array.
Format: [{{"question":"...","answer":"..."}}]
Output ONLY valid JSON, no markdown.
Text: \"\"\"{truncated}\"\"\"
""")
        raw_cards = raw_cards.strip().replace("```json","").replace("```","")
        flashcards = json.loads(raw_cards)

        out = tempfile.mktemp(suffix=".pdf")
        build_pdf(out, subject or "Study Guide", guide, flashcards)

        filename = (subject or "study_guide").replace(" ", "_") + ".pdf"
        return send_file(out, as_attachment=True, download_name=filename,
                         mimetype="application/pdf")

    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── Run ───────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
