import base64
import io
import os
import xml.etree.ElementTree as ET
from typing import Any, BinaryIO, Dict, List, Optional

from pptx import Presentation
from pptx.enum.dml import MSO_FILL, MSO_THEME_COLOR, MSO_COLOR_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE

# Helpers ---------------------------------------------------------------------


def _len_to_int(value) -> Optional[int]:
    try:
        return int(value) if value is not None else None
    except Exception:
        return None


def _ratio(value: Optional[int], total: Optional[int]) -> Optional[float]:
    if value is None or total in (None, 0):
        return None
    return round(value / total, 4)


def _theme_color_key(theme_color) -> Optional[str]:
    mapping = {
        MSO_THEME_COLOR.ACCENT_1: "accent1",
        MSO_THEME_COLOR.ACCENT_2: "accent2",
        MSO_THEME_COLOR.ACCENT_3: "accent3",
        MSO_THEME_COLOR.ACCENT_4: "accent4",
        MSO_THEME_COLOR.ACCENT_5: "accent5",
        MSO_THEME_COLOR.ACCENT_6: "accent6",
        MSO_THEME_COLOR.BACKGROUND_1: "lt1",
        MSO_THEME_COLOR.BACKGROUND_2: "lt2",
        MSO_THEME_COLOR.TEXT_1: "dk1",
        MSO_THEME_COLOR.TEXT_2: "dk2",
        MSO_THEME_COLOR.HYPERLINK: "hlink",
        MSO_THEME_COLOR.FOLLOWED_HYPERLINK: "folHlink",
    }
    return mapping.get(theme_color, None)


def _color_to_hex(color, theme_palette: Dict[str, str]) -> Optional[str]:
    if color is None:
        return None
    try:
        if getattr(color, "type", None) == MSO_COLOR_TYPE.RGB and color.rgb is not None:
            return f"#{color.rgb}"
    except Exception:
        pass
    try:
        theme_color = getattr(color, "theme_color", None)
        if theme_color is not None:
            key = _theme_color_key(theme_color)
            if key and key in theme_palette:
                return theme_palette[key]
            return f"theme:{theme_color}"
    except Exception:
        pass
    return None


def _register_media(source, registry: Dict[str, Dict[str, Any]], *, include_data: bool) -> Dict[str, Any]:
    filename = None
    if hasattr(source, "partname"):
        filename = os.path.basename(source.partname)
    elif hasattr(source, "filename"):
        filename = os.path.basename(source.filename)
    if filename is None:
        filename = f"media_{len(registry) + 1}"

    if filename in registry:
        return registry[filename]

    blob = getattr(source, "blob", None)
    data_url = None
    if include_data and blob is not None:
        b64 = base64.b64encode(blob).decode("ascii")
        content_type = getattr(source, "content_type",
                               None) or "application/octet-stream"
        data_url = f"data:{content_type};base64,{b64}"
    entry = {
        "id": filename,
        "filename": filename,
        "content_type": getattr(source, "content_type", None),
        "size_bytes": len(blob) if blob is not None else None,
        "data_url": data_url,
    }
    registry[filename] = entry
    return entry


def _load_theme_palette(prs: Presentation) -> Dict[str, str]:
    """
    Build a map of theme color keys -> hex strings from theme1.xml.
    """
    try:
        theme_rel = next(
            (rel for rel in prs.part.rels.values() if "theme" in rel.reltype), None
        )
        if theme_rel is None:
            return {}
        xml_bytes = theme_rel.target_part.blob
        root = ET.fromstring(xml_bytes)
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is None:
            return {}
        palette: Dict[str, str] = {}
        for child in list(scheme):
            name = child.tag.split("}")[-1]
            srgb = child.find("a:srgbClr", ns)
            sysc = child.find("a:sysClr", ns)
            val = None
            if srgb is not None:
                val = srgb.get("val")
            elif sysc is not None:
                val = sysc.get("lastClr")
            if val:
                palette[name] = f"#{val}"
        return palette
    except Exception:
        return {}


def _extract_blip_info(owner_element, part, media_registry, *, include_data: bool) -> Optional[Dict[str, Any]]:
    blips = owner_element.xpath(".//a:blip")
    if not blips:
        return None

    embed_rid = blips[0].get(
        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
    )
    if not embed_rid:
        return None

    try:
        target_part = part.related_part(embed_rid)
    except Exception:
        return None

    media_entry = _register_media(
        target_part, media_registry, include_data=include_data)
    return {
        "type": "image",
        "relationship_id": embed_rid,
        "media_id": media_entry["id"],
    }


def _extract_background(slide, media_registry, theme_palette: Dict[str, str], *, include_data: bool) -> Dict[str, Any]:
    fill = slide.background.fill
    info: Dict[str, Any] = {"type": "inherit"}

    if fill is None or fill.type is None:
        return info

    if fill.type == MSO_FILL.SOLID:
        info["type"] = "solid"
        info["color"] = _color_to_hex(fill.fore_color, theme_palette)
        if hasattr(fill.fore_color, "transparency"):
            info["transparency"] = fill.fore_color.transparency
        return info

    if fill.type == MSO_FILL.PICTURE:
        bg_xml = slide.background._element
        blip_info = _extract_blip_info(
            bg_xml, slide.part, media_registry, include_data=include_data)
        if blip_info:
            return blip_info
        info["type"] = "image"
        return info

    info["type"] = str(fill.type)
    return info


def _extract_text(shape, theme_palette: Dict[str, str]) -> Dict[str, Any]:
    paragraphs = []
    for paragraph in shape.text_frame.paragraphs:
        runs = []
        for run in paragraph.runs:
            font = run.font
            runs.append(
                {
                    "text": run.text,
                    "font": {
                        "name": font.name,
                        "size_pt": font.size.pt if font.size else None,
                        "bold": font.bold,
                        "italic": font.italic,
                        "color": _color_to_hex(font.color, theme_palette),
                    },
                }
            )
        paragraphs.append(
            {
                "text": paragraph.text,
                "alignment": str(paragraph.alignment) if paragraph.alignment else None,
                "runs": runs,
            }
        )

    return {
        "type": "text",
        "name": shape.name,
        "text": shape.text,
        "paragraphs": paragraphs,
    }


def _extract_image(shape, media_registry, *, include_data: bool) -> Dict[str, Any]:
    part = getattr(shape, "image", None)
    media_entry = None
    if part:
        media_entry = _register_media(
            part, media_registry, include_data=include_data)
    elif hasattr(shape, "fill") and shape.fill.type == MSO_FILL.PICTURE:
        blip_info = _extract_blip_info(
            shape._element, shape.part, media_registry, include_data=include_data)
        if blip_info:
            media_entry = media_registry.get(blip_info["media_id"])
    return {
        "type": "image",
        "name": shape.name,
        "media_id": media_entry["id"] if media_entry else None,
    }


def _shape_position(shape, slide_width: int, slide_height: int) -> Dict[str, Any]:
    left = _len_to_int(shape.left)
    top = _len_to_int(shape.top)
    width = _len_to_int(shape.width)
    height = _len_to_int(shape.height)

    return {
        "emu": {"x": left, "y": top, "w": width, "h": height},
        "pct": {
            "x": _ratio(left, slide_width),
            "y": _ratio(top, slide_height),
            "w": _ratio(width, slide_width),
            "h": _ratio(height, slide_height),
        },
    }


def _extract_shapes(slide, slide_width: int, slide_height: int, media_registry, theme_palette: Dict[str, str], *, include_data: bool) -> List[Dict[str, Any]]:
    elements: List[Dict[str, Any]] = []

    for shape in slide.shapes:
        fill = getattr(shape, "fill", None)
        fill_type = fill.type if fill else None
        fill_color = None
        if fill and fill_type == MSO_FILL.SOLID:
            fill_color = _color_to_hex(fill.fore_color, theme_palette)
        fill_image = None
        if fill and fill_type == MSO_FILL.PICTURE:
            blip_info = _extract_blip_info(
                shape._element, shape.part, media_registry, include_data=include_data)
            if blip_info:
                fill_image = {
                    "media_id": blip_info["media_id"],
                    "relationship_id": blip_info["relationship_id"],
                }

        element: Dict[str, Any] = {
            "name": shape.name,
            "rotation": getattr(shape, "rotation", None),
            "z_order": getattr(shape, "z_order", None),
            "position": _shape_position(shape, slide_width, slide_height),
            "fill": {
                "type": str(fill_type) if fill_type is not None else None,
                "color": fill_color,
                "image": fill_image,
            },
        }

        placeholder_type = None
        if hasattr(shape, "is_placeholder") and shape.is_placeholder:
            try:
                placeholder_type = str(shape.placeholder_format.type)
            except Exception:
                placeholder_type = "placeholder"
        if placeholder_type:
            element["placeholder_type"] = placeholder_type

        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            element.update(_extract_image(
                shape, media_registry, include_data=include_data))
        elif hasattr(shape, "has_text_frame") and shape.has_text_frame:
            element.update(_extract_text(shape, theme_palette))
        else:
            element.update(
                {
                    "type": "shape",
                    "geometry": str(shape.shape_type),
                }
            )
        elements.append(element)

    return elements


# Public API ------------------------------------------------------------------


def parse_pptx_design(file_like: BinaryIO, *, include_media_data: bool = False) -> Dict[str, Any]:
    """Parse PPTX and emit a design-context JSON-friendly dict."""
    data = file_like.read()
    file_like.seek(0)
    prs = Presentation(io.BytesIO(data))

    slide_width = _len_to_int(prs.slide_width)
    slide_height = _len_to_int(prs.slide_height)
    theme_palette = _load_theme_palette(prs)

    media_registry: Dict[str, Dict[str, Any]] = {}
    slides: List[Dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides):
        background = _extract_background(
            slide, media_registry, theme_palette, include_data=include_media_data)
        elements = _extract_shapes(
            slide,
            slide_width,
            slide_height,
            media_registry,
            theme_palette,
            include_data=include_media_data,
        )
        slides.append(
            {
                "index": idx,
                "layout": slide.slide_layout.name,
                "background": background,
                "elements": elements,
            }
        )

    design_context: Dict[str, Any] = {
        "slide_size": {"width_emu": slide_width, "height_emu": slide_height},
        "media": list(media_registry.values()),
        "slides": slides,
    }

    return design_context
