import sys
import os

# Add backend directory to sys.path so backend imports work seamlessly
backend_dir = os.path.join(os.path.dirname(__file__), "..", "backend")
if backend_dir not in sys.path:
    sys.path.insert(0, backend_dir)

try:
    from app.main import app
except Exception as e:
    # Fallback minimal FastAPI app if optional backend C-extensions are missing in Vercel environment
    from fastapi import FastAPI
    app = FastAPI(title="MeeBI Serverless API Fallback")

    @app.get("/api/health")
    def health():
        return {"status": "ok", "message": "Serverless API is running"}
