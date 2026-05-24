"""
DocuForge — FastAPI Layer with Microsoft Auth
"""

import sys, shutil, base64, re
from pathlib import Path
from typing import Optional
from io import BytesIO

from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from dotenv import load_dotenv
from PIL import Image

sys.path.append(str(Path(__file__).parent.parent))
from generator.engine import generate_document, read_docx_text
from api.auth import get_current_user

load_dotenv()

app = FastAPI(
    title="DocuForge API",
    description="AI-powered document generation with Microsoft auth",
    version="2.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://localhost:3000"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

UPLOAD_DIR    = Path("uploads")
OUTPUT_DIR    = Path("outputs")
SIGNATURE_DIR = Path("signatures")
for d in [UPLOAD_DIR, OUTPUT_DIR, SIGNATURE_DIR]:
    d.mkdir(exist_ok=True)


# ── Models ─────────────────────────────────────────────────────────────────────

class TopicRequest(BaseModel):
    topic: str
    approved_by: Optional[str] = ""
    signature_b64: Optional[str] = None   # base64 PNG from canvas
    filename: Optional[str] = None

class GenerateResponse(BaseModel):
    message: str
    filename: str
    download_url: str

class UserResponse(BaseModel):
    name: str
    email: str


# ── Auth endpoints ─────────────────────────────────────────────────────────────

@app.get("/auth/me", response_model=UserResponse, tags=["Auth"])
def get_me(user: dict = Depends(get_current_user)):
    """Return the logged-in user's profile."""
    return {"name": user["name"], "email": user["email"]}


# ── System ─────────────────────────────────────────────────────────────────────

@app.get("/health", tags=["System"])
def health():
    return {"status": "ok", "version": "2.0.0"}


# ── Signature helper ───────────────────────────────────────────────────────────

def _save_signature(b64_data: str, user_id: str) -> Path:
    """Decode base64 PNG signature and save to disk."""
    # Strip data URI prefix if present
    if "," in b64_data:
        b64_data = b64_data.split(",", 1)[1]
    img_bytes = base64.b64decode(b64_data)
    sig_path  = SIGNATURE_DIR / f"{user_id}_signature.png"
    with open(sig_path, "wb") as f:
        f.write(img_bytes)
    return sig_path


# ── Generate endpoints ─────────────────────────────────────────────────────────

@app.post("/generate/topic", response_model=GenerateResponse, tags=["Generate"])
async def generate_from_topic(
    body: TopicRequest,
    user: dict = Depends(get_current_user),
):
    """Generate a report from a topic. User name auto-fills Prepared By."""
    if not body.topic.strip():
        raise HTTPException(status_code=400, detail="Topic cannot be empty.")

    # Save signature if provided
    sig_path = None
    if body.signature_b64:
        sig_path = _save_signature(body.signature_b64, user["user_id"])

    try:
        output_path = generate_document(
            user_input=body.topic,
            input_type="topic",
            output_filename=body.filename,
            prepared_by=user["name"],
            approved_by=body.approved_by or "",
            signature_path=sig_path,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Generation failed: {str(e)}")

    return {
        "message": "Document generated successfully.",
        "filename": output_path.name,
        "download_url": f"/download/{output_path.name}",
    }


@app.post("/generate/draft", response_model=GenerateResponse, tags=["Generate"])
async def generate_from_draft(
    file: UploadFile = File(...),
    approved_by: Optional[str] = Form(""),
    signature_b64: Optional[str] = Form(None),
    filename: Optional[str] = Form(None),
    user: dict = Depends(get_current_user),
):
    """Upload a draft. User name auto-fills Prepared By."""
    if not file.filename.endswith((".docx", ".txt", ".md")):
        raise HTTPException(status_code=400, detail="Upload a .docx, .txt, or .md file.")

    draft_path = UPLOAD_DIR / file.filename
    with draft_path.open("wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        draft_text = read_docx_text(draft_path) if file.filename.endswith(".docx") \
                     else draft_path.read_text(encoding="utf-8")
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Could not read file: {str(e)}")

    # Save signature if provided
    sig_path = None
    if signature_b64:
        sig_path = _save_signature(signature_b64, user["user_id"])

    try:
        output_path = generate_document(
            user_input=draft_text,
            input_type="draft",
            output_filename=filename,
            draft_path=draft_path,
            prepared_by=user["name"],
            approved_by=approved_by or "",
            signature_path=sig_path,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Generation failed: {str(e)}")

    return {
        "message": "Document generated from draft successfully.",
        "filename": output_path.name,
        "download_url": f"/download/{output_path.name}",
    }


@app.get("/download/{filename}", tags=["Files"])
async def download_file(filename: str):
    file_path = OUTPUT_DIR / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found.")
    return FileResponse(
        path=str(file_path),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/files", tags=["Files"])
async def list_files(user: dict = Depends(get_current_user)):
    files = [f.name for f in OUTPUT_DIR.glob("*.docx")]
    return {"files": sorted(files, reverse=True)}