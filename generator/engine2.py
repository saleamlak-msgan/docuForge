"""
DocuForge — Document Generator Engine
Reads the company template, uses Gemini to generate/restructure content,
and outputs a properly formatted Word document.
Images are placed at their exact relative positions from the original draft.
"""

import os
import json
import re
import zipfile
import tempfile
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from google import genai

load_dotenv()

BASE_DIR      = Path(__file__).parent.parent
TEMPLATE_PATH = BASE_DIR / "templates" / "company_template.docx"
OUTPUT_DIR    = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

client = genai.Client(api_key=os.getenv("GOOGLE_API_KEY"))


# ── Step 1: Parse draft into structured blocks ─────────────────────────────────

def parse_draft(path: Path) -> list:
    """
    Parse a Word document into an ordered list of blocks:
      {"type": "text", "text": "..."}
      {"type": "image", "bytes": b"...", "content_type": "image/png", "filename": "..."}

    This preserves the exact order of text and images as they appear.
    """
    doc = Document(str(path))

    # Build rId → image bytes map
    image_data = {}
    with zipfile.ZipFile(str(path), "r") as z:
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                img_ref  = rel.target_ref
                full_zip = f"word/{img_ref}"
                if full_zip in z.namelist():
                    ext = img_ref.rsplit(".", 1)[-1].lower()
                    image_data[rel.rId] = {
                        "bytes":        z.read(full_zip),
                        "content_type": f"image/{ext}",
                        "filename":     img_ref.split("/")[-1],
                    }

    blocks = []
    for para in doc.paragraphs:
        xml  = para._element.xml
        rids = list(dict.fromkeys(re.findall(r'r:embed="(rId\d+)"', xml)))

        if rids:
            # image paragraph
            for rid in rids:
                if rid in image_data:
                    blocks.append({"type": "image", **image_data[rid]})
        elif para.text.strip():
            blocks.append({"type": "text", "text": para.text.strip()})

    print(f"[DocuForge] Parsed {len(blocks)} blocks "
          f"({sum(1 for b in blocks if b['type']=='image')} images, "
          f"{sum(1 for b in blocks if b['type']=='text')} text)")
    return blocks


def blocks_to_text(blocks: list) -> str:
    """Convert blocks to plain text for AI, marking image positions."""
    lines = []
    img_n = 0
    for b in blocks:
        if b["type"] == "text":
            lines.append(b["text"])
        else:
            img_n += 1
            lines.append(f"[IMAGE_{img_n}]")
    return "\n\n".join(lines)


def read_docx_text(path: Path) -> str:
    """Simple text extraction (used for topic mode / non-image drafts)."""
    doc = Document(str(path))
    parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
            if row_text:
                parts.append(row_text)
    return "\n\n".join(parts)


# ── Step 2: AI content generation ─────────────────────────────────────────────

GENERATION_PROMPT = """You are a professional business document writer.

Your task is to generate a structured report inserted into a company document template.

COMPANY TEMPLATE STRUCTURE:
- Header: "GENERATED REPORT" with document number MMCY/IMS/F/046
- Title area: Report title and date
- Approval table: Prepared By / Approved By
- Body: The main report content (this is what you generate)
- Footer: "AMPLIFY YOUR TEAM. ACHIEVE MORE." | Internal Use Only

USER INPUT TYPE: {input_type}
USER INPUT:
{user_input}

IMPORTANT: The input may contain [IMAGE_1], [IMAGE_2], etc. markers showing where screenshots
appear in the original document. You MUST include these exact markers at the same relative
position in your section content so images are placed correctly in the output.

Generate a professional report with this JSON structure (respond ONLY with valid JSON, no markdown):
{{
  "title": "The report title (concise, professional)",
  "date": "The date (use today if not specified: {today})",
  "prepared_by": "Author name if mentioned, otherwise 'DocuForge AI'",
  "approved_by": "Approver name if mentioned, otherwise leave empty",
  "sections": [
    {{
      "heading": "Section heading",
      "content": "Section body. Include [IMAGE_N] markers where screenshots belong."
    }}
  ],
  "summary": "A one-paragraph executive summary (no image markers here)"
}}

Rules:
- DRAFT input: restructure and improve content, keep all facts, preserve [IMAGE_N] positions
- TOPIC input: generate comprehensive professional content (no image markers needed)
- Formal business language, at least 3 sections, 2-4 sentences per section minimum
"""

def generate_content(user_input: str, input_type: str) -> dict:
    """Use Gemini to generate structured report content."""
    today = datetime.now().strftime("%B %d, %Y")
    prompt = GENERATION_PROMPT.format(
        input_type=input_type,
        user_input=user_input,
        today=today,
    )
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
    )
    raw = response.text.strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
    return json.loads(raw.strip())


# ── Step 3: Fill the template ──────────────────────────────────────────────────

def _set_cell_text(cell, text: str, bold: bool = False, font_size: int = 11):
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ""
    para = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
    run = para.add_run(text)
    run.bold = bold
    run.font.size = Pt(font_size)


def _add_heading(doc: Document, text: str):
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = h.add_run(text)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)


def _add_body(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    run.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(8)


def _insert_image(doc: Document, img_bytes: bytes, content_type: str, fig_num: int):
    """Insert a single image centered with a caption."""
    suffix = "." + content_type.split("/")[-1]
    with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
        tmp.write(img_bytes)
        tmp_path = tmp.name
    try:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(tmp_path, width=Inches(5.5))
    except Exception as e:
        print(f"[DocuForge] Could not insert image {fig_num}: {e}")
        doc.add_paragraph(f"[Image {fig_num} could not be rendered]")
    finally:
        os.unlink(tmp_path)

    cap = doc.add_paragraph(f"Figure {fig_num}")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].italic = True
    cap.runs[0].font.size = Pt(9)
    cap.runs[0].font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
    doc.add_paragraph()


def _render_section_content(doc: Document, content: str, image_map: dict, fig_counter: list):
    """
    Render section content, inserting images at [IMAGE_N] markers.
    fig_counter is a mutable list [n] so we can increment across calls.
    image_map is {1: {bytes, content_type}, 2: {...}, ...}
    """
    # Split content on image markers
    parts = re.split(r'(\[IMAGE_\d+\])', content)
    for part in parts:
        part = part.strip()
        if not part:
            continue
        match = re.match(r'\[IMAGE_(\d+)\]', part)
        if match:
            img_num = int(match.group(1))
            if img_num in image_map:
                fig_counter[0] += 1
                _insert_image(
                    doc,
                    image_map[img_num]["bytes"],
                    image_map[img_num]["content_type"],
                    fig_counter[0],
                )
            else:
                print(f"[DocuForge] Warning: IMAGE_{img_num} referenced but not found")
        else:
            _add_body(doc, part)


def fill_template(content: dict, image_map: dict = None, output_filename: str = None) -> Path:
    """
    Clone the company template and fill it with generated content.
    image_map: {1: {bytes, content_type}, 2: {...}} — keyed by IMAGE_N number
    """
    image_map = image_map or {}
    doc = Document(str(TEMPLATE_PATH))

    # ── Title and date ────────────────────────────────────────────────────────
    for para in doc.paragraphs:
        if "TITLE" in para.text:
            for run in para.runs:
                if "TITLE" in run.text:
                    run.text = run.text.replace("TITLE", content["title"])
        if "DATE" in para.text:
            for run in para.runs:
                if "DATE" in run.text:
                    run.text = run.text.replace("DATE", content["date"])

    # ── Approval table ────────────────────────────────────────────────────────
    for table in doc.tables:
        for row in table.rows:
            cells = row.cells
            if cells[0].text.strip() == "Prepared By":
                _set_cell_text(cells[1], content.get("prepared_by", ""))
                _set_cell_text(cells[3], content.get("date", ""))
            if cells[0].text.strip() == "Approved By":
                _set_cell_text(cells[1], content.get("approved_by", ""))

    # ── Body content ──────────────────────────────────────────────────────────
    doc.add_paragraph()
    fig_counter = [0]   # mutable so _render_section_content can increment

    # Executive summary (no images)
    if content.get("summary"):
        _add_heading(doc, "Executive Summary")
        _add_body(doc, content["summary"])
        doc.add_paragraph()

    # Sections with inline image placement
    for section in content.get("sections", []):
        _add_heading(doc, section["heading"])
        _render_section_content(doc, section["content"], image_map, fig_counter)

    # Warn if some images were never placed
    placed = fig_counter[0]
    total  = len(image_map)
    if placed < total:
        print(f"[DocuForge] {total - placed} image(s) not placed inline — appending at end")
        for n, img in image_map.items():
            if n > placed:
                fig_counter[0] += 1
                _insert_image(doc, img["bytes"], img["content_type"], fig_counter[0])

    # ── Save ──────────────────────────────────────────────────────────────────
    if not output_filename:
        safe_title = content["title"].replace(" ", "_")[:40]
        timestamp  = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"DocuForge_{safe_title}_{timestamp}.docx"

    output_path = OUTPUT_DIR / output_filename
    doc.save(str(output_path))
    print(f"[DocuForge] Document saved: {output_path}")
    return output_path


# ── Public interface ───────────────────────────────────────────────────────────

def generate_document(
    user_input: str,
    input_type: str = "topic",
    output_filename: str = None,
    draft_path: Path = None,
) -> Path:
    """
    Full pipeline: input → AI → filled template → .docx

    For draft mode with a .docx file, pass draft_path so images are
    extracted and placed at their original positions.
    """
    # Parse draft into blocks (text + images in order)
    image_map   = {}
    ai_input    = user_input

    if draft_path and draft_path.suffix.lower() == ".docx":
        blocks  = parse_draft(draft_path)
        ai_input = blocks_to_text(blocks)   # text with [IMAGE_N] markers

        # Build image_map {1: {bytes, content_type}, ...}
        img_n = 0
        for b in blocks:
            if b["type"] == "image":
                img_n += 1
                image_map[img_n] = {
                    "bytes":        b["bytes"],
                    "content_type": b["content_type"],
                }

    print(f"[DocuForge] Generating content via Gemini ({input_type})...")
    content = generate_content(ai_input, input_type)
    print(f"[DocuForge] Title: {content['title']}")
    print(f"[DocuForge] Sections: {len(content.get('sections', []))}")
    print(f"[DocuForge] Images to place: {len(image_map)}")

    print("[DocuForge] Filling template...")
    output_path = fill_template(content, image_map=image_map, output_filename=output_filename)

    return output_path


# ── CLI test ───────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    topic = " ".join(sys.argv[1:]) if len(sys.argv) > 1 else \
        "Q1 2025 IT Infrastructure Performance Review for MMCY Technology"
    print(f"\nDocuForge — generating: '{topic}'\n")
    output = generate_document(topic, input_type="topic")
    print(f"\nDone! Output: {output}")