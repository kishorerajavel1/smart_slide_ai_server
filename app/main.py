from collections.abc import AsyncGenerator
from contextlib import asynccontextmanager
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.config import settings
from app.routes import presentation
from app.deps import cleanup_managers, init_managers


@asynccontextmanager
async def lifespan(app: FastAPI) -> AsyncGenerator[None, None]:
    try:
        await init_managers(app)
        print("Managers initialized successfully")
        yield
    finally:
        await cleanup_managers(app)
        print("Managers cleaned up successfully")

app = FastAPI(
    title=settings.app_name,
    version=settings.app_version,
    debug=settings.debug,
    lifespan=lifespan,
)

# Allow local dev frontends to call the API
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173", "*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(
    presentation.router,
    prefix="/api/v1/presentation",
    tags=["presentation"],
    responses={404: {"description": "Not found"}},
)


@app.get("/")
async def root():
    return {"message": "Hello World", "app": settings.app_name}


@app.get("/health")
async def health_check():
    return {"status": "healthy", "version": settings.app_version}
