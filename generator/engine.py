"""
DocuForge — Document Generator Engine v5
Pure XML clone — 100% formatting fidelity.
AI used ONLY for metadata extraction (title, date, author).
"""

import os, json, re, zipfile, copy
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv
from lxml import etree

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from google import genai

load_dotenv()

BASE_DIR      = Path(__file__).parent.parent
TEMPLATE_PATH = BASE_DIR / "templates" / "company_template.docx"
OUTPUT_DIR    = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

client = genai.Client(api_key=os.getenv("GOOGLE_API_KEY"))

IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
R_EMBED   = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
R_LINK    = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}link"
CT_MAP    = {"png":"image/png","jpg":"image/jpeg","jpeg":"image/jpeg",
             "gif":"image/gif","bmp":"image/bmp","tiff":"image/tiff",
             "wmf":"image/x-wmf","emf":"image/x-emf"}


# ── Images ─────────────────────────────────────────────────────────────────────

def build_rid_map(draft_path: Path, dst_doc: Document) -> dict:
    """Register all images from draft into dst_doc. Returns {src_rId: new_rId}."""
    rid_map  = {}
    src_doc  = Document(str(draft_path))
    dst_part = dst_doc.part
    with zipfile.ZipFile(str(draft_path), "r") as z:
        for src_rid, rel in src_doc.part.rels.items():
            if "image" not in rel.reltype:
                continue
            img_ref  = rel.target_ref
            full_zip = f"word/{img_ref}"
            if full_zip not in z.namelist():
                continue
            ext       = img_ref.rsplit(".", 1)[-1].lower()
            img_bytes = z.read(full_zip)
            ct        = CT_MAP.get(ext, f"image/{ext}")
            try:
                img_uri  = PackURI(f"/word/media/df_{src_rid}.{ext}")
                img_part = Part(img_uri, ct, img_bytes, dst_part.package)
                new_rid  = dst_part.relate_to(img_part, IMAGE_REL)
                rid_map[src_rid] = new_rid
            except Exception as e:
                print(f"[DocuForge] Image reg error {src_rid}: {e}")
    print(f"[DocuForge] {len(rid_map)} image(s) registered")
    return rid_map


def fix_rids_inplace(element, rid_map: dict):
    """Fix r:embed / r:link rId attributes in-place via lxml traversal."""
    for elem in element.iter():
        for attr in [R_EMBED, R_LINK]:
            val = elem.get(attr)
            if val and val in rid_map:
                elem.set(attr, rid_map[val])


# ── Numbering ──────────────────────────────────────────────────────────────────

def copy_numbering(src_doc: Document, dst_doc: Document):
    """Replace dst numbering part with src's so lists render correctly."""
    src_part = src_doc.part
    dst_part = dst_doc.part
    if not hasattr(src_part, "numbering_part") or src_part.numbering_part is None:
        print("[DocuForge] No numbering in source — skipping")
        return
    try:
        src_nb_xml = etree.tostring(
            src_part.numbering_part._element,
            xml_declaration=True, encoding="UTF-8", standalone=True,
        )
        rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
        for rel_id, rel in list(dst_part.rels.items()):
            if rel.reltype == rel_type:
                del dst_part.rels[rel_id]
                break
        new_nb = Part(PackURI("/word/numbering.xml"),
                      "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                      src_nb_xml, dst_part.package)
        dst_part.relate_to(new_nb, rel_type)
        print(f"[DocuForge] Numbering replaced: {len(list(src_part.numbering_part._element))} defs")
    except Exception as e:
        print(f"[DocuForge] Numbering error: {e}")


# ── Metadata ───────────────────────────────────────────────────────────────────

METADATA_PROMPT = """Extract document metadata from this text.
Return ONLY valid JSON, no markdown:
{{
  "title": "document title or best guess",
  "date": "date found or '{today}'",
  "prepared_by": "author if found, else 'DocuForge AI'",
  "approved_by": ""
}}
Text:
{text}"""

def extract_metadata(text: str) -> dict:
    today = datetime.now().strftime("%B %d, %Y")
    try:
        r = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=METADATA_PROMPT.format(text=text[:2000], today=today),
        )
        raw = r.text.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1]
            if raw.startswith("json"): raw = raw[4:]
        return json.loads(raw.strip())
    except Exception as e:
        print(f"[DocuForge] Metadata error: {e}")
        return {"title": "Generated Report", "date": today,
                "prepared_by": "DocuForge AI", "approved_by": ""}


# ── Template header fill ───────────────────────────────────────────────────────

def _fill_template_meta(doc: Document, metadata: dict, signature_path: Path = None):
    for para in doc.paragraphs:
        for run in para.runs:
            if "TITLE" in run.text:
                run.text = run.text.replace("TITLE", metadata.get("title", ""))
            if "DATE" in run.text:
                run.text = run.text.replace("DATE", metadata.get("date", ""))
    for table in doc.tables:
        for row in table.rows:
            cells = row.cells
            if cells[0].text.strip() == "Prepared By":
                # Fill name
                for p in cells[1].paragraphs:
                    for r in p.runs: r.text = ""
                cells[1].paragraphs[0].add_run(metadata.get("prepared_by", ""))
                # Fill date
                for p in cells[3].paragraphs:
                    for r in p.runs: r.text = ""
                cells[3].paragraphs[0].add_run(metadata.get("date", ""))
                # Insert signature image into Signature cell (index 2)
                if signature_path and Path(signature_path).exists():
                    sig_cell = cells[2]
                    for p in sig_cell.paragraphs:
                        for r in p.runs: r.text = ""
                    sig_para = sig_cell.paragraphs[0] if sig_cell.paragraphs else sig_cell.add_paragraph()
                    sig_para.alignment = 1  # center
                    try:
                        run = sig_para.add_run()
                        run.add_picture(str(signature_path), width=Inches(1.2))
                    except Exception as e:
                        print(f"[DocuForge] Signature insert error: {e}")
            if cells[0].text.strip() == "Approved By":
                for p in cells[1].paragraphs:
                    for r in p.runs: r.text = ""
                cells[1].paragraphs[0].add_run(metadata.get("approved_by", ""))


# ── Public API ─────────────────────────────────────────────────────────────────

def generate_document(
    user_input: str,
    input_type: str = "topic",
    output_filename: str = None,
    draft_path: Path = None,
    prepared_by: str = "DocuForge AI",
    approved_by: str = "",
    signature_path: Path = None,
) -> Path:
    if draft_path and draft_path.suffix.lower() == ".docx" and input_type == "draft":
        return _generate_from_draft(
            draft_path, output_filename, prepared_by, approved_by, signature_path
        )
    return _generate_from_topic(
        user_input, output_filename, prepared_by, approved_by, signature_path
    )


# ── Draft mode ─────────────────────────────────────────────────────────────────

def _generate_from_draft(
    draft_path: Path,
    output_filename: str = None,
    prepared_by: str = "DocuForge AI",
    approved_by: str = "",
    signature_path: Path = None,
) -> Path:
    """
    Pure XML clone: copies every body element from draft into company template.
    Bold, italic, underline, color, font, lists, tables, images — all preserved.
    AI touches ONLY the 3-field metadata (title, date, author).
    """
    print(f"[DocuForge] Loading draft: {draft_path.name}")
    src_doc = Document(str(draft_path))

    # Step 1 — extract metadata only
    plain = "\n".join(p.text for p in src_doc.paragraphs if p.text.strip())
    print("[DocuForge] Extracting metadata...")
    metadata = extract_metadata(plain)
    print(f"[DocuForge] Title: {metadata['title']}")

    # Step 2 — override AI metadata with real user values
    metadata["prepared_by"] = prepared_by
    metadata["approved_by"] = approved_by

    # Step 3 — load template and fill header
    dst_doc = Document(str(TEMPLATE_PATH))
    _fill_template_meta(dst_doc, metadata, signature_path)

    # Step 4 — register images and build rId map
    rid_map = build_rid_map(draft_path, dst_doc)

    # Step 5 — copy numbering definitions
    copy_numbering(src_doc, dst_doc)

    # Step 6 — pure XML clone
    dst_doc.add_paragraph()
    src_body   = src_doc.element.body
    dst_body   = dst_doc.element.body
    dst_sectPr = dst_body.find(qn("w:sectPr"))
    elements   = [c for c in src_body if c.tag.split("}")[-1] != "sectPr"]
    print(f"[DocuForge] Pure XML clone — {len(elements)} elements...")

    for child in elements:
        cloned = copy.deepcopy(child)
        if rid_map:
            fix_rids_inplace(cloned, rid_map)
        if dst_sectPr is not None:
            dst_sectPr.addprevious(cloned)
        else:
            dst_body.append(cloned)

    # Step 7 — save
    if not output_filename:
        safe = re.sub(r"[^\w\s-]", "", metadata["title"]).replace(" ", "_")[:40]
        ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"DocuForge_{safe}_{ts}.docx"

    output_path = OUTPUT_DIR / output_filename
    dst_doc.save(str(output_path))
    print(f"[DocuForge] Saved: {output_path}")
    return output_path


# ── Topic mode ─────────────────────────────────────────────────────────────────

def _generate_from_topic(
    topic: str,
    output_filename: str = None,
    prepared_by: str = "DocuForge AI",
    approved_by: str = "",
    signature_path: Path = None,
) -> Path:
    """Generate a full report from a topic using AI."""
    TOPIC_PROMPT = """You are a professional business document writer.
Generate a structured report for the following topic.
Return ONLY valid JSON, no markdown:
{{
  "title": "concise professional title",
  "date": "{today}",
  "prepared_by": "DocuForge AI",
  "approved_by": "",
  "sections": [
    {{"heading": "Executive Summary", "content": "..."}},
    {{"heading": "Background", "content": "..."}},
    {{"heading": "Findings", "content": "..."}},
    {{"heading": "Recommendations", "content": "..."}}
  ]
}}
Topic: {topic}"""

    today = datetime.now().strftime("%B %d, %Y")
    r = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=TOPIC_PROMPT.format(topic=topic, today=today),
    )
    raw = r.text.strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"): raw = raw[4:]
    content = json.loads(raw.strip())

    # Override AI metadata with real user values
    content["prepared_by"] = prepared_by
    content["approved_by"] = approved_by

    dst_doc = Document(str(TEMPLATE_PATH))
    _fill_template_meta(dst_doc, content, signature_path)
    dst_doc.add_paragraph()

    for section in content.get("sections", []):
        h   = dst_doc.add_paragraph()
        run = h.add_run(section["heading"])
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
        p   = dst_doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = p.add_run(section["content"])
        run.font.size = Pt(11)
        p.paragraph_format.space_after = Pt(10)

    if not output_filename:
        safe = re.sub(r"[^\w\s-]", "", content["title"]).replace(" ", "_")[:40]
        ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"DocuForge_{safe}_{ts}.docx"

    output_path = OUTPUT_DIR / output_filename
    dst_doc.save(str(output_path))
    print(f"[DocuForge] Saved: {output_path}")
    return output_path


# ── Helpers ────────────────────────────────────────────────────────────────────

def read_docx_text(path: Path) -> str:
    doc = Document(str(path))
    return "\n\n".join(p.text.strip() for p in doc.paragraphs if p.text.strip())


# ── CLI ────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1].endswith(".docx"):
        out = generate_document("", input_type="draft", draft_path=Path(sys.argv[1]))
    else:
        topic = " ".join(sys.argv[1:]) or "Q1 2025 IT Infrastructure Performance Review"
        out = generate_document(topic, input_type="topic")
    print(f"\nDone! Output: {out}")