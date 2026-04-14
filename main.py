import os
import re
from pathlib import Path
from datetime import datetime, timedelta

from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from dotenv import load_dotenv

from agent import parse_content
from slide_builder import generate_deck

load_dotenv()

app = FastAPI(title="IEEE UTD Meeting Deck Generator")

OUTPUTS_DIR = Path("outputs")
OUTPUTS_DIR.mkdir(exist_ok=True)

app.mount("/assets", StaticFiles(directory="assets"), name="assets")


class GenerateRequest(BaseModel):
    content: str
    optional_slides: list[str] = []
    custom_slide_description: str = ""


@app.get("/", response_class=HTMLResponse)
async def index():
    template_path = Path("templates/index.html")
    if not template_path.exists():
        raise HTTPException(status_code=500, detail="UI template not found.")
    return template_path.read_text(encoding="utf-8")


@app.post("/generate")
async def generate(req: GenerateRequest):
    if not req.content.strip():
        raise HTTPException(status_code=400, detail="Meeting content cannot be empty.")

    _cleanup_old_files()

    # Parse content with Claude
    try:
        slide_data = parse_content(
            req.content,
            req.optional_slides,
            req.custom_slide_description,
        )
    except ValueError as e:
        raise HTTPException(status_code=500, detail=str(e))
    except RuntimeError as e:
        raise HTTPException(status_code=500, detail=str(e))

    # Build filename from extracted meeting date
    filename = _build_filename(slide_data.get("meeting_date", ""))
    output_path = OUTPUTS_DIR / filename

    # Generate the .pptx
    try:
        prs = generate_deck(slide_data, req.optional_slides)
        prs.save(str(output_path))
    except FileNotFoundError as e:
        raise HTTPException(status_code=500, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to generate deck: {e}")

    return {"download_url": f"/download/{filename}", "filename": filename}


@app.get("/download/{filename}")
async def download(filename: str):
    # Prevent directory traversal
    if re.search(r"[/\\]|\.\.", filename):
        raise HTTPException(status_code=400, detail="Invalid filename.")

    path = OUTPUTS_DIR / filename
    if not path.exists():
        raise HTTPException(status_code=404, detail="File not found.")

    return FileResponse(
        path=str(path),
        media_type=(
            "application/vnd.openxmlformats-officedocument"
            ".presentationml.presentation"
        ),
        filename=filename,
    )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _build_filename(meeting_date: str) -> str:
    """Build output filename from extracted meeting date (MM/DD) or today."""
    date_str = None
    if meeting_date and meeting_date != "MM/DD":
        try:
            m, d = meeting_date.split("/")
            year = datetime.now().year
            date_str = f"{year}{int(m):02d}{int(d):02d}"
        except Exception:
            pass
    if not date_str:
        date_str = datetime.now().strftime("%Y%m%d")
    return f"ieeeutd_initiatives_meeting_{date_str}.pptx"


def _cleanup_old_files():
    """Delete .pptx files in outputs/ that are older than 1 hour."""
    cutoff = datetime.now() - timedelta(hours=1)
    for f in OUTPUTS_DIR.glob("*.pptx"):
        try:
            if datetime.fromtimestamp(f.stat().st_mtime) < cutoff:
                f.unlink(missing_ok=True)
        except OSError:
            pass
