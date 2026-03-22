from pathlib import Path
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
GENERATED = ROOT / "output" / "LUTWIYO_提案資料テンプレート集_v1.pptx"
MIN_PT = 11
MAX_PT = 18
SECTION_TITLE_PT = 24
COVER_ALLOWED_PTS = {8, 10.5, 24}


def is_section_divider(slide) -> bool:
    for shape in slide.shapes:
        if not hasattr(shape, "fill"):
            continue
        if abs(shape.left) > 1000:
            continue
        if abs(shape.top) > 1000:
            continue
        if abs(shape.width - 1692554) > 20000:
            continue
        if abs(shape.height - 6858000) > 20000:
            continue
        try:
            if str(shape.fill.fore_color.rgb) == "CF001C":
                return True
        except Exception:
            pass
    return False


def is_cover_slide(slide) -> bool:
    for shape in slide.shapes:
        if getattr(shape, "shape_type", None) != 13:
            continue
        if abs(shape.left - 1460344) > 30000:
            continue
        if abs(shape.top - 1910439) > 30000:
            continue
        if abs(shape.width - 1583745) > 30000:
            continue
        if abs(shape.height - 1758734) > 30000:
            continue
        return True
    return False


def main() -> None:
    prs = Presentation(str(GENERATED))
    violations = []

    for slide_idx, slide in enumerate(prs.slides, start=1):
        is_divider = is_section_divider(slide)
        is_cover = is_cover_slide(slide)
        for shape in slide.shapes:
            if not hasattr(shape, "text_frame"):
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if not run.text.strip():
                        continue
                    size = run.font.size.pt if run.font.size else None
                    if size is None:
                        continue
                    if is_divider and size == SECTION_TITLE_PT:
                        continue
                    if is_cover and size in COVER_ALLOWED_PTS:
                        continue
                    if size < MIN_PT or size > MAX_PT:
                        violations.append((slide_idx, size, run.text.strip()))

    if violations:
        print("ERROR: font size violations found.")
        for slide_idx, size, text in violations:
            print(f"slide={slide_idx} size={size} text={text[:80]}")
        raise SystemExit(1)

    print(
        f"PASS: all explicit font sizes are within {MIN_PT}pt-{MAX_PT}pt, "
        f"except section divider titles at {SECTION_TITLE_PT}pt and cover-slide "
        f"elements in {sorted(COVER_ALLOWED_PTS)}pt."
    )


if __name__ == "__main__":
    main()
