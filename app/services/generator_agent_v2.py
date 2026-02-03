"""
Storage-aware variant of generator_agent.
It reuses the existing generator to build the spec, then:
1) uploads media data URLs into Supabase storage,
2) rewrites media entries to point to the stored URLs,
3) persists the final spec (with URLs) into Postgres via Supabase REST.
"""

import uuid
from pathlib import Path
from typing import Any, Dict

from supabase import Client

from app.services.generator_agent import generate_spec_from_pdf_and_pptx
from app.services.supabase_storage import SupabaseConfigError, SupabaseStorageClient

BUCKET_NAME = "presentations"
TABLE_NAME = "presentations"


def _rewrite_media_with_urls(spec: Dict[str, Any], storage: SupabaseStorageClient, run_id: str) -> Dict[str, Any]:
    media = spec.get("media", []) or []
    rewritten = []
    for entry in media:
        data_url = entry.get("data_url")
        media_id = entry.get("id") or str(uuid.uuid4())
        url = None

        if data_url:
            url = storage.upload_data_url(
                BUCKET_NAME, run_id, media_id, data_url)

        # Keep the entry but prefer URL; drop base64 to reduce payload
        new_entry = {**entry}
        if url:
            new_entry["url"] = url
        new_entry.pop("data_url", None)
        rewritten.append(new_entry)

    spec["media"] = rewritten
    return spec


def generate_spec_with_storage(pdf_path: Path, pptx_path: Path, supabase_client: Client) -> Dict[str, Any]:
    """
    Generate a spec, upload media to storage, and persist the result.
    Returns {"run_id": str, "spec": spec_with_urls}.
    """
    if supabase_client is None:
        raise SupabaseConfigError("Supabase client is not available.")

    storage = SupabaseStorageClient(supabase_client)
    storage.ensure_bucket(BUCKET_NAME, public=True)

    spec = generate_spec_from_pdf_and_pptx(pdf_path, pptx_path)
    print("Success::", spec.keys())
    run_id = str(uuid.uuid4())

    spec_with_urls = _rewrite_media_with_urls(spec, storage, run_id)

    # Persist successful generations
    record = {
        "id": run_id,
        "spec": spec_with_urls,
        "slide_count": len(spec_with_urls.get("slides", []) or []),
        "bucket": BUCKET_NAME,
        "asset_prefix": run_id,
    }
    storage.insert_presentation_record(TABLE_NAME, record)

    return {"run_id": run_id, "spec": spec_with_urls}
