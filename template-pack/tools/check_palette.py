from pathlib import Path

from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
GENERATED = ROOT / "output" / "LUTWIYO_提案資料テンプレート集_v1.pptx"
ALLOWED = {
    "000000",
    "003287",
    "0070C0",
    "101010",
    "2DA037",
    "6A6A6A",
    "9F9F9F",
    "CF001C",
    "D9D9D9",
    "E6000E",
    "E8E8E8",
    "EDF5EC",
    "EEF3FA",
    "F06400",
    "F4F4F4",
    "F7ECEC",
    "F7F7F7",
    "FAC800",
    "FFF8E2",
    "FFFFFF",
}


def collect_rgb(shape) -> set[str]:
    colors: set[str] = set()

    if hasattr(shape, "fill"):
        try:
            rgb = str(shape.fill.fore_color.rgb)
            if rgb != "None":
                colors.add(rgb)
        except Exception:
            pass

    if hasattr(shape, "line"):
        try:
            rgb = str(shape.line.color.rgb)
            if rgb != "None":
                colors.add(rgb)
        except Exception:
            pass

    if hasattr(shape, "text_frame"):
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                try:
                    rgb = str(run.font.color.rgb)
                    if rgb != "None":
                        colors.add(rgb)
                except Exception:
                    pass

    return colors


def main() -> None:
    prs = Presentation(str(GENERATED))
    used = set()
    for slide in prs.slides:
        for shape in slide.shapes:
            used.update(collect_rgb(shape))

    unexpected = sorted(used - ALLOWED)
    if unexpected:
        print("ERROR: palette check failed.")
        for color in unexpected:
            print(color)
        raise SystemExit(1)

    print("PASS: all explicit colors are within the LUTWIYO template palette.")


if __name__ == "__main__":
    main()
