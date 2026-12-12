"""
Hugging Face Spaces (Gradio SDK) entry point.

Runs the FastAPI application from `main.py` on 0.0.0.0:7860 so that
`static/index.html` is served directly at `/` alongside `/api/analyze`
and `/api/stats`.
"""

from __future__ import annotations

import os
import uvicorn

from main import app

if __name__ == "__main__":
    port = int(os.environ.get("PORT", os.environ.get("GRADIO_SERVER_PORT", "7860")))
    uvicorn.run(app, host="0.0.0.0", port=port)
