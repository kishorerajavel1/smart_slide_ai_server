import tempfile
from pathlib import Path
import io

from fastapi import APIRouter, Body, File, HTTPException, UploadFile, Request
from fastapi.responses import StreamingResponse

from app.services.generator_agent import generate_spec_from_pdf_and_pptx
from app.services.generator_agent_v2 import generate_spec_with_storage
from app.services.supabase_storage import SupabaseConfigError
from app.services.pptx_exporter import build_pptx_from_spec

router = APIRouter()


@router.post("/generate")
async def generate(
    business_pdf: UploadFile = File(...), sample_deck: UploadFile = File(...)
):
    """
    Generate a slide spec using business PDF + sample PPTX design via LangChain agent.
    """
    try:
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as pdf_tmp, tempfile.NamedTemporaryFile(
            suffix=".pptx", delete=False
        ) as pptx_tmp:
            pdf_tmp.write(await business_pdf.read())
            pdf_tmp.flush()
            pptx_tmp.write(await sample_deck.read())
            pptx_tmp.flush()

            spec = generate_spec_from_pdf_and_pptx(
                Path(pdf_tmp.name), Path(pptx_tmp.name))
            return {"spec": spec}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@router.post("/generate/store")
async def generate_and_store(
    request: Request,
    business_pdf: UploadFile = File(...),
    sample_deck: UploadFile = File(...)
):
    """
    Generate a slide spec and persist the successful result (spec + media URLs) to Supabase.
    """
    try:
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as pdf_tmp, tempfile.NamedTemporaryFile(
            suffix=".pptx", delete=False
        ) as pptx_tmp:
            pdf_tmp.write(await business_pdf.read())
            pdf_tmp.flush()
            pptx_tmp.write(await sample_deck.read())
            pptx_tmp.flush()

            supabase_client = getattr(
                getattr(request.app.state, "db_manager", None), "client", None
            )
            if supabase_client is None:
                raise HTTPException(status_code=500, detail="Supabase client not initialized")

            result = generate_spec_with_storage(
                Path(pdf_tmp.name), Path(pptx_tmp.name), supabase_client)
            return result
    except SupabaseConfigError as exc:
        raise HTTPException(status_code=500, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@router.post("/download")
async def download_pptx(payload: dict = Body(...)):
    """
    Build a PPTX from a spec (supports data URLs or media URLs) and stream it back.
    """
    spec = payload.get("spec")
    if not spec:
        raise HTTPException(status_code=400, detail="Missing spec")
    try:
        pptx_bytes = build_pptx_from_spec(spec)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to build PPTX: {exc}")

    return StreamingResponse(
        io.BytesIO(pptx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": 'attachment; filename="presentation.pptx"'},
    )
