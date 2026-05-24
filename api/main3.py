"""
DocuForge Enterprise API
========================

Purpose:
- Upload a DOCX
- Preserve ALL formatting
- Inject into company template
- Return transformed document

NO AI CONTENT GENERATION
"""

import sys
import shutil

from pathlib import Path
from typing import Optional

from fastapi import (
    FastAPI,
    UploadFile,
    File,
    Form,
    HTTPException
)

from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from pydantic import BaseModel

# =============================================================================
# IMPORT ENGINE
# =============================================================================

sys.path.append(
    str(Path(__file__).parent.parent)
)

from generator.engine import migrate_document

# =============================================================================
# APP
# =============================================================================

app = FastAPI(
    title="DocuForge Enterprise API",
    description="Enterprise DOCX migration engine",
    version="2.0.0",
)

# =============================================================================
# CORS
# =============================================================================

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# =============================================================================
# DIRECTORIES
# =============================================================================

UPLOAD_DIR = Path("uploads")
OUTPUT_DIR = Path("outputs")

UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# =============================================================================
# MODELS
# =============================================================================

class GenerateResponse(BaseModel):

    message: str
    filename: str
    download_url: str

# =============================================================================
# HEALTH
# =============================================================================

@app.get("/health", tags=["System"])
def health():

    return {
        "status": "ok",
        "version": "2.0.0"
    }

# =============================================================================
# MIGRATE DOCUMENT
# =============================================================================

@app.post(
    "/migrate",
    response_model=GenerateResponse,
    tags=["Migration"]
)

async def migrate_docx(
    file: UploadFile = File(...),
    filename: Optional[str] = Form(None),
    normalize: bool = Form(False),
):

    """
    Upload a DOCX file and migrate it
    into the company template while preserving:
    - formatting
    - styles
    - colors
    - images
    - tables
    - lists
    """

    # ==============================================================
    # VALIDATION
    # ==============================================================

    if not file.filename.endswith(".docx"):

        raise HTTPException(
            status_code=400,
            detail="Only .docx files are supported."
        )

    # ==============================================================
    # SAVE UPLOAD
    # ==============================================================

    draft_path = UPLOAD_DIR / file.filename

    try:

        with draft_path.open("wb") as f:

            shutil.copyfileobj(
                file.file,
                f
            )

    except Exception as e:

        raise HTTPException(
            status_code=500,
            detail=f"Could not save upload: {str(e)}"
        )

    # ==============================================================
    # MIGRATE
    # ==============================================================

    try:

        output_path = migrate_document(
            source_path=draft_path,
            output_filename=filename,
            normalize=normalize,
        )

    except Exception as e:

        raise HTTPException(
            status_code=500,
            detail=f"Migration failed: {str(e)}"
        )

    # ==============================================================
    # RESPONSE
    # ==============================================================

    return {
        "message": (
            "Document migrated successfully."
        ),
        "filename": output_path.name,
        "download_url": (
            f"/download/{output_path.name}"
        ),
    }

# =============================================================================
# DOWNLOAD
# =============================================================================

@app.get(
    "/download/{filename}",
    tags=["Files"]
)

async def download_file(filename: str):

    file_path = OUTPUT_DIR / filename

    if not file_path.exists():

        raise HTTPException(
            status_code=404,
            detail="File not found."
        )

    return FileResponse(
        path=str(file_path),
        filename=filename,
        media_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
    )

# =============================================================================
# LIST FILES
# =============================================================================

@app.get(
    "/files",
    tags=["Files"]
)

async def list_files():

    files = [
        f.name
        for f in OUTPUT_DIR.glob("*.docx")
    ]

    return {
        "files": sorted(
            files,
            reverse=True
        )
    }