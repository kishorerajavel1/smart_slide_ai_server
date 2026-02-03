import base64
import uuid
from typing import Any, Dict, Optional

from supabase import Client


class SupabaseConfigError(RuntimeError):
    """Raised when required Supabase configuration is missing."""


def _parse_data_url(data_url: str) -> Optional[Dict[str, Any]]:
    """
    Extract content type and bytes from a data URL.
    Returns None if parsing fails.
    """
    if not data_url or not data_url.startswith("data:"):
        return None
    try:
        header, b64_data = data_url.split(",", 1)
        content_type = header.split(";")[0].replace("data:", "", 1) or "application/octet-stream"
        payload = base64.b64decode(b64_data)
        return {"content_type": content_type, "bytes": payload}
    except Exception:
        return None


class SupabaseStorageClient:
    """
    Thin wrapper around supabase-py for storage + table writes using an injected client.
    """

    def __init__(self, client: Client):
        if client is None:
            raise SupabaseConfigError("Supabase client is not available.")
        self.client = client

    def ensure_bucket(self, bucket: str, public: bool = True) -> None:
        """
        Create the bucket if it doesn't exist. Ignores conflicts.
        """
        try:
            buckets = self.client.storage.list_buckets()
            bucket_list = buckets if isinstance(buckets, list) else buckets.get("data") if isinstance(buckets, dict) else []
            def bucket_name(item):
                if isinstance(item, dict):
                    return item.get("name")
                return getattr(item, "name", None)
            if any(bucket_name(b) == bucket for b in bucket_list):
                return
        except Exception:
            # If listing fails, attempt creation anyway
            pass
        try:
            self.client.storage.create_bucket(bucket, {"public": public})
        except Exception:
            # bucket may already exist; ignore conflicts
            return

    def upload_data_url(self, bucket: str, prefix: str, media_id: str, data_url: str) -> Optional[str]:
        """
        Upload a data URL blob to Supabase storage and return the public URL.
        """
        parsed = _parse_data_url(data_url)
        if not parsed:
            return None

        path = f"{prefix}/{media_id or uuid.uuid4()}"
        storage = self.client.storage.from_(bucket)
        storage.upload(
            path,
            parsed["bytes"],
            file_options={
                "content-type": parsed["content_type"],
                "upsert": "true",  # use string to avoid bool header issues
            },
        )
        public_url = storage.get_public_url(path)
        if isinstance(public_url, dict):
            return public_url.get("publicUrl") or public_url.get("public_url")
        return public_url

    def insert_presentation_record(self, table: str, record: Dict[str, Any]) -> Dict[str, Any]:
        """
        Persist a presentation record via supabase-py.
        """
        resp = self.client.table(table).insert(record).execute()
        data = getattr(resp, "data", None) or getattr(resp, "json", lambda: None)()
        if isinstance(data, list) and data:
            return data[0]
        if isinstance(data, dict):
            return data
        return record
