from fastapi import FastAPI

from app.managers.db import DBManager
from app.config import settings


def create_db_manager() -> DBManager:
    """Create a new database manager instance"""
    return DBManager(
        supabase_url=settings.SUPABASE_URL,
        supabase_key=settings.SUPABASE_SERVICE_ROLE_KEY,
    )


async def init_managers(app: FastAPI):
    """Initialize all managers"""
    app.state.db_manager = create_db_manager()


async def cleanup_managers(app: FastAPI):
    """Cleanup all managers"""
    app.state.db_manager = None
