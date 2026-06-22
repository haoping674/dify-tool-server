from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.api.csv import router as csv_router
from app.api.excel import router as excel_router
from app.core.config import settings

app = FastAPI(
    title=settings.app_name,
    description="A FastAPI-based Tool Server for Dify workflows and agents to manage Excel workbooks and CSV files.",
    version="0.2.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(excel_router, prefix=settings.api_prefix)
app.include_router(csv_router, prefix=settings.api_prefix)


@app.get("/health")
def health_check():
    return {"status": "ok", "service": settings.app_name}
