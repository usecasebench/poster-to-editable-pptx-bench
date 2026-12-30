#!/usr/bin/env python3
"""Deterministic PPTX OOXML forensics and ground-truth text recall checker.

Inspects a .pptx deck directly through python-pptx + zipfile OOXML without any LLM calls:
  - Slide count, dimensions in inches, aspect ratio, and orientation (portrait vs landscape)
  - Embedded ppt/media/ asset inventory (detects single-image crop reuse vs freshly generated art)
  - Per-slide editable text shapes, tables, picture shapes, blipFill image-filled shapes
    (including negative <a:fillRect> crop offsets), decorative vector shapes, and groups
  - Flattened full-bleed raster slide detection
  - Exact editable-XML text recall against checkpoints-35.json (English + Malayalam breakdown)

Usage:
  python3 scripts/inspect_pptx_forensics.py <deck.pptx> data/checkpoints-35.json [out.json]
"""
import json
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from pptx import Presentation

NEG_FILLRECT_RE = re.compile(r'<[^>]*fillRect\b[^>]*=\s*"-\d+')


def norm(s: str) -> str:
    s = unicodedata.normalize("NFC", s or "")
    s = s.replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
    return " ".join(s.split()).strip().lower()


def inspect_zip_media(pptx_path: Path) -> dict:
    files = []
    with zipfile.ZipFile(pptx_path) as z:
        for info in z.infolist():
            if info.filename.startswith("ppt/media/") and not info.is_dir():
                files.append({
                    "name": Path(info.filename).name,
                    "bytes": info.file_size,
                })
    files.sort(key=lambda x: x["name"])
    return {
        "media_file_count": len(files),
        "media_total_bytes": sum(f["bytes"] for f in files),
        "media_files": files,
    }


def extract_slide_info(slide, slide_w: int, slide_h: int, idx: int) -> dict:
    texts = []
    text_shapes = 0
    picture_shapes = 0
    image_filled_shapes = 0
    negative_fillrect_crops = 0
    full_bleed_images = 0
    table_shapes = 0
    group_shapes = 0
    vector_shapes = 0
    fonts = set()

    def walk_shape(sh):
        nonlocal text_shapes, picture_shapes, image_filled_shapes, negative_fillrect_crops
        nonlocal full_bleed_images, table_shapes, group_shapes, vector_shapes
        stype = int(sh.shape_type) if sh.shape_type is not None else -1
        if stype == 6:  # GROUP
            group_shapes += 1
            for child in sh.shapes:
                walk_shape(child)
            return
        if stype == 13:  # PICTURE
            picture_shapes += 1
            area_ratio = (max(sh.width, 0) * max(sh.height, 0)) / max(slide_w * slide_h, 1)
            if area_ratio >= 0.70:
                full_bleed_images += 1
            return
        if sh.has_table:
            table_shapes += 1
            for row in sh.table.rows:
                for cell in row.cells:
                    t = cell.text.strip()
                    if t:
                        texts.append(t)
            return
        if sh.has_text_frame and sh.text_frame.text.strip():
            t = sh.text_frame.text.strip()
            text_shapes += 1
            texts.append(t)
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font and r.font.name:
                        fonts.add(r.font.name)
            return
        xml = sh._element.xml
        if "blipFill" in xml:
            image_filled_shapes += 1
            if NEG_FILLRECT_RE.search(xml):
                negative_fillrect_crops += 1
            area_ratio = (max(sh.width, 0) * max(sh.height, 0)) / max(slide_w * slide_h, 1)
            if area_ratio >= 0.70:
                full_bleed_images += 1
        else:
            vector_shapes += 1

    for sh in slide.shapes:
        walk_shape(sh)

    full_text = "\n".join(texts)
    malayalam_chars = sum(1 for ch in full_text if "\u0d00" <= ch <= "\u0d7f")
    is_flattened_image_slide = (full_bleed_images >= 1 and text_shapes <= 1 and len(full_text) < 25)
    return {
        "slide_number": idx,
        "editable_text_shapes": text_shapes,
        "table_shapes": table_shapes,
        "picture_shapes": picture_shapes,
        "image_filled_shapes": image_filled_shapes,
        "negative_fillrect_crops": negative_fillrect_crops,
        "full_bleed_images": full_bleed_images,
        "decorative_vector_shapes": vector_shapes,
        "group_shapes": group_shapes,
        "char_count": len(full_text),
        "malayalam_char_count": malayalam_chars,
        "fonts": sorted(fonts),
        "is_flattened_image_slide": is_flattened_image_slide,
        "extracted_text": full_text,
    }


def flatten_gt_checks(gt: dict) -> tuple[list[dict], int]:
    """Supports both flattened checkpoints-35.json ('checkpoints') and nested 'panels' schemas."""
    if isinstance(gt.get("checkpoints"), list):
        checks = []
        panels = set()
        for item in gt["checkpoints"]:
            pid = str(item.get("panel", "?"))
            panels.add(pid)
            checks.append({
                "panel": pid,
                "field": str(item.get("field", "")),
                "expected": str(item.get("expected", "")),
            })
        return checks, len(panels)

    checks = []
    panels = gt.get("panels", [])
    for p in panels:
        pid = str(p.get("id", "?"))
        for key in [
            "title_en", "stamp", "sticker", "note_card", "price_badge",
            "ml_headline", "ml_body", "bottom_ribbon", "starburst", "footer",
        ]:
            if p.get(key):
                checks.append({"panel": pid, "field": key, "expected": str(p[key])})
        for list_key in ["highlights", "steps", "menu_items", "schedule", "tickets"]:
            for item in p.get(list_key, []):
                checks.append({"panel": pid, "field": list_key, "expected": str(item)})
    return checks, len(panels)


def check_item_present(expected: str, deck_text_norm: str, deck_text_compact: str) -> bool:
    exp_n = norm(expected)
    if exp_n in deck_text_norm:
        return True
    parts = [p for p in re.split(r"\s{2,}", expected.strip()) if p]
    if len(parts) >= 2 and all(norm(part) in deck_text_norm for part in parts):
        return True
    exp_compact = re.sub(r"[\s·•]+", "", exp_n)
    if exp_compact and exp_compact in deck_text_compact:
        return True
    return False


def main() -> None:
    if len(sys.argv) < 3:
        print("Usage: inspect_pptx_forensics.py <deck.pptx> <checkpoints.json> [out.json]")
        sys.exit(2)
    pptx_path = Path(sys.argv[1])
    gt_path = Path(sys.argv[2])
    out_path = Path(sys.argv[3]) if len(sys.argv) > 3 else pptx_path.with_suffix(".forensics.json")

    prs = Presentation(str(pptx_path))
    gt = json.loads(gt_path.read_text(encoding="utf-8"))
    media = inspect_zip_media(pptx_path)

    w_emu, h_emu = int(prs.slide_width), int(prs.slide_height)
    w_in, h_in = round(w_emu / 914400, 2), round(h_emu / 914400, 2)
    ratio = round(w_emu / max(h_emu, 1), 3)
    orientation = "portrait" if h_emu > w_emu else ("square" if w_emu == h_emu else "landscape")

    slides = [extract_slide_info(s, w_emu, h_emu, i + 1) for i, s in enumerate(prs.slides)]
    all_deck_text_norm = norm("\n".join(s["extracted_text"] for s in slides))
    all_deck_text_compact = re.sub(r"[\s·•]+", "", all_deck_text_norm)

    checks, expected_slide_count = flatten_gt_checks(gt)
    matched = []
    missed = []
    for c in checks:
        hit = check_item_present(c["expected"], all_deck_text_norm, all_deck_text_compact)
        entry = {**c, "matched": hit}
        (matched if hit else missed).append(entry)

    ml_checks = [c for c in checks if any("\u0d00" <= ch <= "\u0d7f" for ch in c["expected"])]
    ml_hits = [m for m in matched if any("\u0d00" <= ch <= "\u0d7f" for ch in m["expected"])]
    en_checks = [c for c in checks if c not in ml_checks]
    en_hits = [m for m in matched if m not in ml_hits]

    report = {
        "pptx_file": pptx_path.name,
        "file_size_bytes": pptx_path.stat().st_size,
        "slide_count": len(slides),
        "expected_slide_count": expected_slide_count,
        "slide_count_exact_match": len(slides) == expected_slide_count,
        "dimensions_inches": {"width": w_in, "height": h_in, "w_over_h": ratio, "orientation": orientation},
        "is_portrait_9_16_approx": (orientation == "portrait" and 0.50 <= ratio <= 0.65),
        "media_inventory": media,
        "total_editable_text_shapes": sum(s["editable_text_shapes"] for s in slides),
        "total_table_shapes": sum(s["table_shapes"] for s in slides),
        "total_picture_shapes": sum(s["picture_shapes"] for s in slides),
        "total_image_filled_shapes": sum(s["image_filled_shapes"] for s in slides),
        "total_negative_fillrect_crops": sum(s["negative_fillrect_crops"] for s in slides),
        "total_decorative_vector_shapes": sum(s["decorative_vector_shapes"] for s in slides),
        "total_group_shapes": sum(s["group_shapes"] for s in slides),
        "total_malayalam_chars": sum(s["malayalam_char_count"] for s in slides),
        "flattened_image_slides": [s["slide_number"] for s in slides if s["is_flattened_image_slide"]],
        "editable_xml_text_recall": {
            "total_items": len(checks),
            "exact_matches": len(matched),
            "recall_pct": round(100.0 * len(matched) / max(len(checks), 1), 1),
            "english_items": len(en_checks),
            "english_matches": len(en_hits),
            "malayalam_items": len(ml_checks),
            "malayalam_matches": len(ml_hits),
            "matched_items": matched,
            "missed_items": missed,
        },
        "slides": slides,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({
        "file": pptx_path.name,
        "size_kb": round(report["file_size_bytes"] / 1024, 1),
        "slides": f"{report['slide_count']}/{expected_slide_count}",
        "orientation": orientation,
        "w_over_h": ratio,
        "media_files": media["media_file_count"],
        "text_shapes": report["total_editable_text_shapes"],
        "tables": report["total_table_shapes"],
        "pictures": report["total_picture_shapes"],
        "blipfill_shapes": report["total_image_filled_shapes"],
        "neg_fillrect_crops": report["total_negative_fillrect_crops"],
        "vector_shapes": report["total_decorative_vector_shapes"],
        "flattened_slides": report["flattened_image_slides"],
        "xml_recall": f"{len(matched)}/{len(checks)} ({report['editable_xml_text_recall']['recall_pct']}%)",
        "en_xml": f"{len(en_hits)}/{len(en_checks)}",
        "ml_xml": f"{len(ml_hits)}/{len(ml_checks)}",
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
