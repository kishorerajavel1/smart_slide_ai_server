import base64
import io
from typing import Any, Dict, Iterable, Optional, Tuple

import httpx
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Pt


EMU_PER_INCH = 914400


def _parse_color(value: Optional[str]) -> Optional[RGBColor]:
    if not value or not isinstance(value, str):
        return None
    if value.startswith("#"):
        hexval = value.lstrip("#")
        if len(hexval) == 6:
            try:
                r = int(hexval[0:2], 16)
                g = int(hexval[2:4], 16)
                b = int(hexval[4:6], 16)
                return RGBColor(r, g, b)
            except Exception:
                return None
    if value.startswith("rgb"):
        import re

        nums = re.findall(r"\d+", value)
        if len(nums) >= 3:
            try:
                r, g, b = [max(0, min(255, int(n))) for n in nums[:3]]
                return RGBColor(r, g, b)
            except Exception:
                return None
    return None


def _to_emu(value: Optional[float], total: Optional[int] = None) -> Optional[Emu]:
    if value is None:
        return None
    if total is not None:
        try:
            return Emu(int(value * total))
        except Exception:
            return None
    try:
        return Emu(int(value))
    except Exception:
        return None


def _position_to_emu(pos: Dict[str, Any], slide_width: int, slide_height: int) -> Tuple[Emu, Emu, Emu, Emu]:
    pct = pos.get("pct") or {}
    emu = pos.get("emu") or {}

    def pick(axis: str, total: int, default: float = 0.0):
        if axis in pct and pct[axis] is not None:
            return _to_emu(pct[axis], total=total) or Emu(int(default * total))
        if axis in emu and emu[axis] is not None:
            return _to_emu(emu[axis]) or Emu(int(default * total))
        return Emu(int(default * total))

    x = pick("x", slide_width)
    y = pick("y", slide_height)
    w = pick("w", slide_width, default=0.25)
    h = pick("h", slide_height, default=0.25)
    return x, y, w, h


def _align(value: Optional[str]):
    if not value or not isinstance(value, str):
        return None
    if "CENTER" in value:
        return PP_ALIGN.CENTER
    if "RIGHT" in value:
        return PP_ALIGN.RIGHT
    if "JUSTIFY" in value or "DISTR" in value:
        return PP_ALIGN.JUSTIFY
    return PP_ALIGN.LEFT


def _media_lookup(media: Iterable[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    return {m.get("id"): m for m in media if isinstance(m, dict) and m.get("id")}


def _decode_data_url(data_url: str) -> Optional[bytes]:
    if not data_url.startswith("data:"):
        return None
    try:
        _, payload = data_url.split(",", 1)
        return base64.b64decode(payload)
    except Exception:
        return None


def _get_media_bytes(entry: Dict[str, Any]) -> Optional[bytes]:
    data_url = entry.get("data_url")
    url = entry.get("url")

    if data_url and isinstance(data_url, str):
        decoded = _decode_data_url(data_url)
        if decoded:
            return decoded

    if url and isinstance(url, str):
        try:
            resp = httpx.get(url, timeout=15)
            if resp.status_code == 200:
                return resp.content
        except Exception:
            return None

    return None


def _as_dict(value: Any) -> Dict[str, Any]:
    return value if isinstance(value, dict) else {}


def build_pptx_from_spec(spec: Dict[str, Any]) -> bytes:
    if not isinstance(spec, dict):
        raise ValueError("Spec must be a dictionary")

    prs = Presentation()
    slide_w = spec.get("slide_size", {}).get("width_emu")
    slide_h = spec.get("slide_size", {}).get("height_emu")
    if slide_w and slide_h:
        try:
            prs.slide_width = Emu(int(slide_w))
            prs.slide_height = Emu(int(slide_h))
        except Exception:
            pass

    media_map = _media_lookup(spec.get("media") or [])
    slides = spec.get("slides") or []

    for slide_spec in slides:
        if not isinstance(slide_spec, dict):
            continue
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

        background = _as_dict(slide_spec.get("background"))
        bg_media_id = background.get("media_id")
        bg_color = background.get("color")
        if bg_media_id and bg_media_id in media_map:
            blob = _get_media_bytes(media_map[bg_media_id])
            if blob:
                slide.shapes.add_picture(io.BytesIO(blob), Emu(0), Emu(0), width=prs.slide_width, height=prs.slide_height)
        elif bg_color:
            color = _parse_color(bg_color)
            if color:
                fill = slide.background.fill
                fill.solid()
                fill.fore_color.rgb = color

        for el in slide_spec.get("elements") or []:
            if not isinstance(el, dict):
                continue
            pos = _as_dict(el.get("position"))
            left, top, width, height = _position_to_emu(pos, prs.slide_width, prs.slide_height)
            rotation = el.get("rotation") or 0

            if el.get("type") == "image" and el.get("media_id") in media_map:
                blob = _get_media_bytes(media_map[el["media_id"]])
                if blob:
                    img = slide.shapes.add_picture(io.BytesIO(blob), left, top, width=width, height=height)
                    if rotation:
                        img.rotation = rotation
                continue

            # fill image (background for shapes)
            fill = _as_dict(el.get("fill"))
            fill_img = _as_dict(fill.get("image")).get("media_id")
            fill_blob = None
            if fill_img and fill_img in media_map:
                fill_blob = _get_media_bytes(media_map[fill_img])

            if el.get("type") == "text":
                if fill_blob:
                    # Place background image behind text box
                    slide.shapes.add_picture(io.BytesIO(fill_blob), left, top, width=width, height=height).rotation = rotation

                textbox = slide.shapes.add_textbox(left, top, width, height)
                tf = textbox.text_frame
                tf.clear()
                paragraphs = el.get("paragraphs") or [{"text": el.get("text"), "runs": [{"text": el.get("text")}] }]
                for p_idx, p in enumerate(paragraphs):
                    para = tf.add_paragraph() if p_idx > 0 else tf.paragraphs[0]
                    para.alignment = _align(p.get("alignment"))
                    runs = p.get("runs") or [{"text": p.get("text")}]
                    for r in runs:
                        if not r.get("text"):
                            continue
                        run = para.add_run()
                        run.text = r.get("text", "")
                        font = run.font
                        font.name = r.get("font", {}).get("name")
                        size_pt = r.get("font", {}).get("size_pt")
                        if size_pt:
                            try:
                                font.size = Pt(float(size_pt))
                            except Exception:
                                pass
                        font.bold = True if r.get("font", {}).get("bold") else False
                        font.italic = True if r.get("font", {}).get("italic") else False
                        color = _parse_color(_as_dict(r.get("font")).get("color") or fill.get("color"))
                        if color:
                            font.color.rgb = color
                if rotation:
                    textbox.rotation = rotation
                if not fill_blob:
                    fill_color = _parse_color(fill.get("color"))
                    if fill_color:
                        textbox.fill.solid()
                        textbox.fill.fore_color.rgb = fill_color
                continue

            # Fallback: rectangle with optional fill
            shape = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                left,
                top,
                width,
                height,
            )
            if rotation:
                shape.rotation = rotation
            if fill_blob:
                slide.shapes.add_picture(io.BytesIO(fill_blob), left, top, width=width, height=height).rotation = rotation
            else:
                fill_color = _parse_color(fill.get("color"))
                if fill_color:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = fill_color

    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
