import os
import io
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from anthropic import Anthropic
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = FastAPI()
client = Anthropic()

SYSTEM_PROMPT = """You are a professional marketing content writer specializing in fintech and bond markets.
You write for Investor Tools, a company that builds best-in-class bond trading software for institutional investors,
asset managers, and fixed-income desks.

Investor Tools' platform features:
- Real-time bond pricing and yield analytics
- Multi-venue execution and order routing
- Portfolio risk management and duration analysis
- Regulatory compliance reporting (MiFID II, Dodd-Frank)
- Straight-through processing (STP) and API connectivity
- Customizable dashboards and alerts

Your blogs are informative, authoritative, and subtly position Investor Tools as the market leader.
Write in a professional but accessible tone. Always include:
1. A compelling title (H1)
2. An engaging intro paragraph
3. 3-4 sections with H2 subheadings
4. A conclusion with a soft call-to-action mentioning Investor Tools
5. Each section should be 2-3 paragraphs

Format the output in clean Markdown."""

class GenerateRequest(BaseModel):
    keywords: list[str]

class ExportRequest(BaseModel):
    title: str
    content: str


@app.get("/", response_class=HTMLResponse)
async def serve_frontend():
    with open("static/index.html") as f:
        return f.read()


@app.post("/generate")
async def generate_blog(req: GenerateRequest):
    if not req.keywords:
        raise HTTPException(status_code=400, detail="At least one keyword required")

    keywords_str = ", ".join(req.keywords)
    user_prompt = f"""Write an informative marketing blog post for Investor Tools about the following topics/keywords: {keywords_str}

The blog should naturally incorporate these themes while educating readers about bond trading and positioning Investor Tools as the solution."""

    def stream_response():
        with client.messages.stream(
            model="claude-opus-4-6",
            max_tokens=2000,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_prompt}],
        ) as stream:
            for text in stream.text_stream:
                yield text

    return StreamingResponse(stream_response(), media_type="text/plain")


@app.post("/export")
async def export_docx(req: ExportRequest):
    doc = Document()

    # Styles
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    lines = req.content.strip().split("\n")

    for line in lines:
        line = line.strip()
        if not line:
            doc.add_paragraph("")
            continue

        if line.startswith("# "):
            p = doc.add_heading(line[2:], level=1)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.runs[0]
            run.font.color.rgb = RGBColor(0x1A, 0x3A, 0x6B)
        elif line.startswith("## "):
            p = doc.add_heading(line[3:], level=2)
            run = p.runs[0]
            run.font.color.rgb = RGBColor(0x2E, 0x6D, 0xA4)
        elif line.startswith("### "):
            doc.add_heading(line[4:], level=3)
        elif line.startswith("**") and line.endswith("**"):
            p = doc.add_paragraph()
            run = p.add_run(line.strip("*"))
            run.bold = True
        else:
            # Strip inline markdown bold/italic for clean export
            clean = line.replace("**", "").replace("*", "")
            doc.add_paragraph(clean)

    # Footer
    section = doc.sections[0]
    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.text = "© Investor Tools — investortools.com"
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    safe_title = req.title[:50].replace(" ", "_").replace("/", "-") or "blog_post"
    filename = f"{safe_title}.docx"

    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


app.mount("/static", StaticFiles(directory="static"), name="static")
