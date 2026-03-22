from pathlib import Path
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT.parent / "sources" / "LUTWIYO_資料作成パワポ雛形.pptx"
GENERATED = ROOT / "output" / "LUTWIYO_提案資料テンプレート集_v1.pptx"


def emu_to_inches(value: int) -> float:
    return value / 914400


def main() -> None:
    source = Presentation(str(SOURCE))
    generated = Presentation(str(GENERATED))

    source_size = (source.slide_width, source.slide_height)
    generated_size = (generated.slide_width, generated.slide_height)

    print("source_slide_size_emu", source_size[0], source_size[1])
    print("generated_slide_size_emu", generated_size[0], generated_size[1])
    print(
        "source_slide_size_in",
        round(emu_to_inches(source_size[0]), 4),
        round(emu_to_inches(source_size[1]), 4),
    )
    print(
        "generated_slide_size_in",
        round(emu_to_inches(generated_size[0]), 4),
        round(emu_to_inches(generated_size[1]), 4),
    )

    if source_size != generated_size:
        raise SystemExit("ERROR: slide size mismatch between source and generated deck")

    print("PASS: generated deck matches the source deck slide size.")


if __name__ == "__main__":
    main()
