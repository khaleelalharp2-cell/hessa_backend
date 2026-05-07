from fastapi import APIRouter
from fastapi.responses import FileResponse
import os

download_router = APIRouter()

@download_router.get("/download/source-code")
async def download_source_code():
    file_path = "/app/backend/hessa-alanazi-educational-app.zip"
    if os.path.exists(file_path):
        return FileResponse(
            file_path,
            media_type="application/zip",
            filename="hessa-alanazi-educational-app.zip"
        )
    return {"error": "File not found"}
