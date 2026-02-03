# Smart Slide Server

FastAPI backend that turns a business PDF + sample PPTX into an AI-generated slide spec, persists results to Supabase (table + storage), and can build/download PPTX files that match the rendered preview.

## Stack
- FastAPI with lifespan-managed Supabase client (`app.state.db_manager.client`)
- Gemini (via `langchain-google-genai`) for spec generation
- python-pptx for PPTX export
- Supabase table `presentations` and storage bucket `presentations`

## Setup
1) Install deps (use repo venv or system Python 3.11+):
```bash
pip install -r requirements.txt
```
2) Configure env (`smart_slide_server/.env`):
```
APP_NAME=...
APP_VERSION=...
DEBUG=True
HOST=0.0.0.0
PORT=8000

GEMINI_API_KEY=...
DATABASE_URL=postgresql://...
SUPABASE_URL=https://<project>.supabase.co
SUPABASE_ANON_KEY=...
SUPABASE_SERVICE_ROLE_KEY=...
```
3) Create DB objects (table + index). Run:
```bash
python - <<'PY'
import psycopg2, os
from pathlib import Path
from dotenv import load_dotenv
load_dotenv("smart_slide_server/.env")
sql = Path("smart_slide_server/app/db/schema.sql").read_text()
conn = psycopg2.connect(os.environ["DATABASE_URL"])
conn.autocommit = True
cur = conn.cursor()
cur.execute(sql)
cur.close(); conn.close()
print("Schema applied.")
PY
```
Bucket creation is handled automatically on first `/generate/store` call (service key required).

4) Run server:
```bash
uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```

## Key Endpoints
- `POST /api/v1/presentation/generate`  
  Generate slide spec (returns base64 media).
- `POST /api/v1/presentation/generate/store`  
  Generate spec, upload media to Supabase storage, rewrite media URLs, and persist the spec to `presentations` table.
- `POST /api/v1/presentation/download`  
  Build a PPTX from a supplied `spec` (supports data URLs or Supabase public URLs) and stream it back.
- `GET /health` – health check.

## Internals
- `app/services/generator_agent.py` – base spec generation.
- `app/services/generator_agent_v2.py` – storage-aware generation using the shared Supabase client.
- `app/services/supabase_storage.py` – uploads media and inserts records via supabase-py (uses `app.state.db_manager.client`).
- `app/services/pptx_exporter.py` – converts a spec to PPTX (images from URLs or base64).
- `app/routes/presentation.py` – HTTP endpoints.

## Notes
- Supabase bucket/table names: `presentations` (both). Ensure the service role key is used so storage and inserts succeed.
- The download endpoint expects the full spec JSON in the POST body (`{ "spec": { ... } }`).
