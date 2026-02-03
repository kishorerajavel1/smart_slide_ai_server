import json
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Union

from langchain.messages import SystemMessage, HumanMessage
from langchain_google_genai import ChatGoogleGenerativeAI

from app.services.pdf_loader import load_pdf_text
from app.services.pptx_parser import parse_pptx_design
from app.config import settings
from app.prompts.generate_spec_prompt import build_prompt


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _strip_media_data_urls(design_spec: Dict[str, Any]) -> Dict[str, Any]:
    """Remove base-64 blobs before sending to the LLM (shrinks prompt ~90 %)."""
    stripped = deepcopy(design_spec)
    for media in stripped.get("media", []):
        if isinstance(media, dict):
            media.pop("data_url", None)
    return stripped


def _reapply_media_data_urls(spec: Dict[str, Any], source: Dict[str, Any]) -> Dict[str, Any]:
    """Glue the original data_url blobs back onto the LLM-generated media list."""
    if not isinstance(spec, dict):
        return spec
    data_urls = {
        m.get("id"): m.get("data_url")
        for m in source.get("media", [])
        if isinstance(m, dict) and m.get("data_url")
    }
    for m in spec.get("media", []):
        if isinstance(m, dict) and m.get("id") in data_urls:
            m["data_url"] = data_urls[m["id"]]
    return spec


def _extract_json(raw: Union[str, Any]) -> str:
    """Pull JSON out of an AIMessage, stripping any accidental code fences."""
    text = raw.content if hasattr(raw, "content") else str(raw)

    # Strip ```json … ``` if the model added fences despite json mode
    fence = re.search(r"```(?:json)?\s*(\{.*\})\s*```", text, flags=re.S)
    if fence:
        return fence.group(1)

    # Otherwise take everything from the first { to the last }
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1:
        return text[start: end + 1]

    return text


# ---------------------------------------------------------------------------
# Validation  (lightweight — checks the shape the renderer actually needs)
# ---------------------------------------------------------------------------

def _validate_spec(parsed: Dict[str, Any], original: Dict[str, Any]) -> List[str]:
    """
    Return a list of warning strings.  Empty list = good to ship.
    Does NOT raise — callers decide whether to fall back.
    """
    warnings: List[str] = []

    if "slide_size" not in parsed:
        warnings.append("missing slide_size")
    if "media" not in parsed:
        warnings.append("missing media array")
    if "slides" not in parsed:
        warnings.append("missing slides array")
        return warnings                          # can't check further

    orig_slides = original.get("slides", [])
    new_slides = parsed.get("slides", [])

    if len(new_slides) != len(orig_slides):
        warnings.append(
            f"slide count mismatch: expected {len(orig_slides)}, got {len(new_slides)}"
        )

    for i, (orig_slide, new_slide) in enumerate(zip(orig_slides, new_slides)):
        orig_els = orig_slide.get("elements", [])
        new_els = new_slide.get("elements", [])

        if len(new_els) != len(orig_els):
            warnings.append(
                f"slide {i}: element count mismatch: expected {len(orig_els)}, got {len(new_els)}"
            )

        for j, (orig_el, new_el) in enumerate(zip(orig_els, new_els)):
            # position.pct is what the renderer uses — must exist
            pos = new_el.get("position", {})
            if "pct" not in pos:
                warnings.append(
                    f"slide {i}, element {j} ({new_el.get('name','')}): missing position.pct")
            if "emu" not in pos:
                warnings.append(
                    f"slide {i}, element {j} ({new_el.get('name','')}): missing position.emu")

            # frozen fields that must not have moved
            for frozen in ("name", "rotation", "type"):
                if new_el.get(frozen) != orig_el.get(frozen):
                    warnings.append(
                        f"slide {i}, element {j}: '{frozen}' changed "
                        f"from {orig_el.get(frozen)!r} to {new_el.get(frozen)!r}"
                    )

            # image elements must keep their media_id
            if orig_el.get("type") == "image" and new_el.get("media_id") != orig_el.get("media_id"):
                warnings.append(
                    f"slide {i}, element {j}: media_id changed on image element"
                )

    return warnings


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def generate_spec_from_pdf_and_pptx(pdf_path: Path, pptx_path: Path) -> Dict[str, Any]:
    # ── 1. Load inputs
    pdf_pages = load_pdf_text(pdf_path)
    business_text = "\n\n".join(pdf_pages)

    with open(pptx_path, "rb") as f:
        design_spec = parse_pptx_design(
            f, include_media_data=True)

    prompt_spec = _strip_media_data_urls(design_spec)   # keep prompt small

    # ── 2. Build model
    model = ChatGoogleGenerativeAI(
        model="gemini-2.5-flash",
        google_api_key=settings.GEMINI_API_KEY,
        temperature=0.3,
        convert_system_message_to_human=True,

        # generation_config={
        #     "response_mime_type": "application/json",   # ← JSON mode
        # },
    )

    # ── 3. Call model
    prompt = build_prompt(business_text, prompt_spec)

    response = model.invoke([
        SystemMessage(
            content="You produce slide specs as JSON. Output only valid JSON, nothing else."),
        HumanMessage(content=prompt),
    ])

    # ── 4. Parse
    try:
        raw_json = _extract_json(response)
        parsed = json.loads(raw_json)
    except (json.JSONDecodeError, Exception) as exc:
        print(f"[generate_spec] JSON parse failed: {exc}")
        return _fallback(design_spec, business_text)

    # ── 5. Validate
    warnings = _validate_spec(parsed, design_spec)
    if warnings:
        print("[generate_spec] Validation warnings:")
        for w in warnings:
            print(f"  ⚠  {w}")
        # Non-fatal warnings (e.g. a single frozen field drifted) — still
        # usable.  Fall back only if the structure is fundamentally broken.
        if any(kw in " ".join(warnings) for kw in ("missing slide", "missing media", "slide count")):
            print("[generate_spec] Falling back to original spec.")
            return _fallback(design_spec, business_text)

    # ── 6. Re-attach media blobs & return
    return _reapply_media_data_urls(parsed, design_spec)


# ---------------------------------------------------------------------------
# Fallback
# ---------------------------------------------------------------------------

def _fallback(design_spec: Dict[str, Any], business_text: str) -> Dict[str, Any]:
    """Last resort: stamp the first 200 chars of business text onto the original."""
    spec = deepcopy(design_spec)
    if spec.get("slides"):
        for el in spec["slides"][0].get("elements", []):
            if el.get("type") == "text" and el.get("text"):
                el["text"] = business_text[:200]
                if el.get("paragraphs"):
                    el["paragraphs"][0]["text"] = business_text[:200]
                    if el["paragraphs"][0].get("runs"):
                        el["paragraphs"][0]["runs"][0]["text"] = business_text[:200]
                break
    return spec
