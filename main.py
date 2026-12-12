"""
FastAPI backend for the Karakalpak Morphological Analyzer.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from analyzer import KarakalpakAnalyzer

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

app = FastAPI(
    title="Qaraqalpaqsha Morfologiyalıq Analizator",
    description="Rule-based morphological analyzer for the Karakalpak language.",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

analyzer = KarakalpakAnalyzer(BASE_DIR / "data" / "dictionary.json")


class AnalyzeRequest(BaseModel):
    text: str = Field(..., min_length=1, max_length=2000)


class SuffixItem(BaseModel):
    text: str
    tag: str


class WordAnalysis(BaseModel):
    original: str
    root: str
    pos: str
    suffixes: list[SuffixItem]
    definition: str
    found_in_dict: bool


class AnalyzeResponse(BaseModel):
    text: str
    count: int
    results: list[WordAnalysis]


if STATIC_DIR.is_dir():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/", include_in_schema=False)
async def serve_index() -> FileResponse:
    return FileResponse(STATIC_DIR / "index.html")


@app.post("/api/analyze", response_model=AnalyzeResponse)
async def analyze_text(payload: AnalyzeRequest) -> dict[str, Any]:
    results = analyzer.analyze_text(payload.text)
    return {
        "text": payload.text,
        "count": len(results),
        "results": results,
    }


@app.get("/api/stats")
async def get_stats() -> dict[str, Any]:
    return analyzer.get_stats()
