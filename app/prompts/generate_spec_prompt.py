from typing import Any, Dict


def build_prompt(pdf_text: str, design_spec: Dict[str, Any]) -> str:
    # ---------------------------------------------------------------------------
    # Inline skeleton: one minimal slide showing the EXACT shape the model must
    # echo back.  Keeps it small enough to live inside the prompt without eating
    # the context window.
    # ---------------------------------------------------------------------------
    SKELETON_EXAMPLE = """\
{
  "slide_size": { "width_emu": 12192000, "height_emu": 6858000 },
  "media": [
    { "id": "image1.png", "filename": "image1.png", "content_type": "image/png", "size_bytes": 21427 }
  ],
  "slides": [
    {
      "index": 0,
      "layout": "Blank",
      "background": { "type": "solid", "color": "#21211F" },
      "elements": [
        {
          "name": "Freeform 2",
          "rotation": 0.0,
          "z_order": null,
          "position": {
            "emu": { "x": 1028700, "y": 1028700, "w": 842256, "h": 694610 },
            "pct": { "x": 0.0844, "y": 0.15,   "w": 0.0691, "h": 0.1013 }
          },
          "fill": { "type": "PICTURE (6)", "color": null, "image": { "media_id": "image1.png", "relationship_id": "rId2" } },
          "type": "text",
          "text": "",
          "paragraphs": [ { "text": "", "alignment": null, "runs": [] } ]
        },
        {
          "name": "TextBox 3",
          "rotation": 0.0,
          "z_order": null,
          "position": {
            "emu": { "x": 1028700, "y": 3515169, "w": 10496758, "h": 2210596 },
            "pct": { "x": 0.0844, "y": 0.5125,  "w": 0.8611, "h": 0.3224 }
          },
          "fill": { "type": null, "color": null, "image": null },
          "type": "text",
          "text": "MARKET EXPANSION",
          "paragraphs": [
            {
              "text": "MARKET EXPANSION",
              "alignment": "LEFT (1)",
              "runs": [
                { "text": "MARKET EXPANSION", "font": { "name": "Open Sauce Bold", "size_pt": 80.0, "bold": true, "italic": null, "color": "#C1E328" } }
              ]
            }
          ]
        }
      ]
    }
  ]
}"""

    return (
        # ============================================================
        # ROLE
        # ============================================================
        "You are a presentation-design AI.\n"
        "You receive (A) a sample slide-spec JSON that defines the visual "
        "design of a deck, and (B) new business-context text.\n"
        "Your job: produce a NEW slide-spec JSON that keeps the design "
        "intact but swaps the textual content with the business context.\n\n"

        # ============================================================
        # ABSOLUTE RULES  (the renderer will break if you violate these)
        # ============================================================
        "═══════════════════════════════════════════\n"
        "ABSOLUTE RULES — DO NOT VIOLATE\n"
        "═══════════════════════════════════════════\n\n"

        "1. OUTPUT FORMAT\n"
        "   Return ONLY a single valid JSON object. No markdown fences, "
        "no commentary, nothing else.\n\n"

        "2. SLIDE COUNT\n"
        "   Output exactly the same number of slides as the sample. "
        "Do not add or remove slides.\n\n"

        "3. ELEMENT COUNT & ORDER PER SLIDE\n"
        "   Every slide must contain exactly the same elements in the "
        "same order as the sample. Do not add, remove, or reorder elements.\n\n"

        "4. MEDIA ARRAY\n"
        "   Copy the entire \"media\" array from the sample VERBATIM — every "
        "field (id, filename, content_type, size_bytes). Do not invent, "
        "rename, or remove any media item.\n\n"

        "5. SLIDE SIZE\n"
        "   Copy \"slide_size\" verbatim from the sample.\n\n"

        # ============================================================
        # FROZEN vs EDITABLE  — the core contract
        # ============================================================
        "═══════════════════════════════════════════\n"
        "FROZEN FIELDS — copy exactly from the sample, never change\n"
        "═══════════════════════════════════════════\n\n"

        "Per-element frozen fields:\n"
        "  • name\n"
        "  • rotation\n"
        "  • z_order\n"
        "  • position  (both .emu AND .pct sub-objects — the renderer needs "
        "BOTH)\n"
        "  • fill.type  (these are python-pptx enum strings like "
        "\"PICTURE (6)\", \"SOLID (1)\" — keep them exactly as-is)\n"
        "  • fill.image (media_id + relationship_id — must reference an "
        "existing media item)\n"
        "  • type       (\"text\" | \"image\" | \"shape\")\n"
        "  • media_id   (on image-type elements)\n"
        "  • geometry   (on shape-type elements)\n\n"

        "Per-slide frozen fields:\n"
        "  • index\n"
        "  • layout\n"
        "  • background  (type + color)\n\n"

        # ============================================================
        # EDITABLE
        # ============================================================
        "═══════════════════════════════════════════\n"
        "EDITABLE FIELDS — this is where you do your work\n"
        "═══════════════════════════════════════════\n\n"

        "You MAY change these fields on \"text\"-type elements only:\n"
        "  • text            (the top-level plain-text value)\n"
        "  • paragraphs[].text\n"
        "  • paragraphs[].runs[].text\n\n"

        "You MAY make MINOR adjustments to these for readability:\n"
        "  • paragraphs[].runs[].font.size_pt  "
        "(shrink by at most 20 % if text is too long; never increase)\n"
        "  • fill.color on text elements       "
        "(only if needed for contrast — keep it in the same color family)\n\n"

        "You must NOT change:\n"
        "  • font.name   — preserves brand typography\n"
        "  • font.bold / font.italic\n"
        "  • font.color  — unless explicitly needed for contrast (see above)\n"
        "  • paragraphs[].alignment\n"
        "  • The number of paragraphs or runs inside a text element "
        "(match the sample's structure; if you need less text, shorten "
        "the run text, do not delete runs)\n\n"

        # ============================================================
        # TEXT OVERFLOW RULES
        # ============================================================
        "═══════════════════════════════════════════\n"
        "HANDLING TEXT LENGTH — critical for layout\n"
        "═══════════════════════════════════════════\n\n"

        "The sample's text boxes have fixed sizes. If your new text is "
        "too long it will overflow and look broken.\n\n"
        "Guidelines:\n"
        "  • Large headline boxes (size_pt ≥ 60): max ~2–3 short words.\n"
        "  • Medium sub-headers (size_pt 20–59): max ~4–6 words.\n"
        "  • Body paragraphs (size_pt < 20): target roughly the same "
        "character count as the sample text in that box.\n"
        "  • If you must fit more info than the box allows, compress it "
        "into shorter phrasing — do not shrink the font below 80 % of "
        "its original size_pt.\n"
        "  • Key-point labels (short ALL-CAPS strings like \"HIGH COSTS\"): "
        "keep to 2–4 words max.\n\n"

        # ============================================================
        # CONTENT GUIDANCE
        # ============================================================
        "═══════════════════════════════════════════\n"
        "CONTENT MAPPING GUIDE\n"
        "═══════════════════════════════════════════\n\n"

        "Map the sample's narrative arc onto the business context:\n"
        "  • Title / cover slide  → company name + one-line positioning\n"
        "  • Problem slide        → the identified gap or challenge\n"
        "  • Solution slide       → the proposed product / approach\n"
        "  • Market / opportunity → market size, growth stats, regions\n"
        "  • Strategy slide       → go-to-market pillars\n"
        "  • Risks slide          → key risks and how they are mitigated\n"
        "  • Closing / thank-you  → conclusion + contact info (use "
        "placeholder contact details from the business context, or keep "
        "the sample's if none are provided)\n\n"
        "Use numbers and stats from the business context directly "
        "(e.g. \"$18B\", \"14 % CAGR\"). They make slides credible.\n\n"

        # ============================================================
        # MINI EXAMPLE
        # ============================================================
        "═══════════════════════════════════════════\n"
        "EXAMPLE — exact output shape\n"
        "═══════════════════════════════════════════\n"
        "The following is a valid two-element, one-slide output. "
        "Notice: both emu and pct are present, fill.type strings are "
        "the original enum strings, paragraph/run structure is preserved.\n\n"
        f"{SKELETON_EXAMPLE}\n\n"

        # ============================================================
        # INPUTS
        # ============================================================
        "═══════════════════════════════════════════\n"
        "INPUT: BUSINESS CONTEXT\n"
        "═══════════════════════════════════════════\n"
        f"{pdf_text[:8000]}\n\n"

        "═══════════════════════════════════════════\n"
        "INPUT: SAMPLE DESIGN SPEC (copy structure, replace text)\n"
        "═══════════════════════════════════════════\n"
        f"{design_spec}\n\n"

        # ============================================================
        # FINAL INSTRUCTION
        # ============================================================
        "Now produce the output JSON. Remember: same slides, same "
        "elements, same order, frozen fields copied exactly, only text "
        "content changed. Return ONLY the JSON."
    )
