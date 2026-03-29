from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
import os
import uuid

from logic import generate_research_paper  # ✅ SAME FOLDER IMPORT
from ai_service import preprocess_paper_data

app = FastAPI()

# ---------------- CORS ----------------
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # later restrict to frontend domain
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ---------------- IN-MEMORY STORE ----------------
PAPERS = {}

# ---------------- REQUEST MODEL ----------------
class GeneratePaperRequest(BaseModel):
    model: str
    format: str
    title: str
    authors: str
    abstract: str
    introduction: str = ""
    related_work: str = ""
    methodology: str = ""
    implementation: str = ""
    results: str = ""
    conclusion: str = ""
    acknowledgment: str = ""
    references: str = ""
    appendix: str = ""

# ---------------- HEALTH ----------------
@app.get("/")
def health():
    return {"status": "API running"}

# ---------------- GENERATE PAPER ----------------
@app.post("/api/generate-paper")
def generate_paper(payload: GeneratePaperRequest):

    try:
        data_dict = payload.dict()
        # Preprocess with Gemini API for summaries
        data_dict = preprocess_paper_data(data_dict)
        
        file_path = generate_research_paper(data_dict)

        paper_id = str(uuid.uuid4())
        PAPERS[paper_id] = {
            "id": paper_id,
            "title": payload.title,
            "file_path": file_path,
            "filename": os.path.basename(file_path),
            "format": payload.format
        }

        return {
            "success": True,
            "paper_id": paper_id
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ---------------- GET PAPER META ----------------
@app.get("/api/papers/{paper_id}")
def get_paper(paper_id: str):

    paper = PAPERS.get(paper_id)
    if not paper:
        raise HTTPException(status_code=404, detail="Paper not found")

    return {
        "title": paper["title"],
        "filename": paper["filename"],
        "file_url": f"/api/papers/{paper_id}/download",
        "format": paper["format"]
    }

# ---------------- DOWNLOAD ----------------
@app.get("/api/papers/{paper_id}/download")
def download_paper(paper_id: str):

    paper = PAPERS.get(paper_id)
    if not paper:
        raise HTTPException(status_code=404, detail="Paper not found")

    return FileResponse(
        paper["file_path"],
        filename=paper["filename"],
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
