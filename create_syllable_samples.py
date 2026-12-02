"""Create exact-label Korean handwriting-style syllable samples from OFL fonts."""

from __future__ import annotations

import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_ROOT = PROJECT_ROOT / "data" / "input"
FONT_ROOT = PROJECT_ROOT / "assets" / "fonts"
FONTS = (
    FONT_ROOT / "NanumPenScript-Regular.ttf",
    FONT_ROOT / "NanumBrushScript-Regular.ttf",
    FONT_ROOT / "GowunBatang-Regular.ttf",
)
INITIAL_CONSONANTS = (
    "ㄱ", "ㄲ", "ㄴ", "ㄷ", "ㄸ", "ㄹ", "ㅁ", "ㅂ", "ㅃ", "ㅅ",
    "ㅆ", "ㅇ", "ㅈ", "ㅉ", "ㅊ", "ㅋ", "ㅌ", "ㅍ", "ㅎ",
)
VOWEL_INDICES = {
    "ㅑ": 2,
    "ㅓ": 4,
    "ㅕ": 6,
    "ㅗ": 8,
    "ㅛ": 12,
    "ㅢ": 19,
    "ㅜ": 13,
    "ㅐ": 1,
    "ㅔ": 5,
}


def compose_syllable(initial_index: int, vowel_index: int) -> str:
    return chr(0xAC00 + (initial_index * 21 + vowel_index) * 28)


def render_syllable(
    syllable: str,
    font_path: Path,
    width: int,
    height: int,
) -> Image.Image:
    """Render one glyph on white without altering its font-defined shape."""

    large_size = 160
    font = ImageFont.truetype(str(font_path), size=large_size)
    draft = Image.new("L", (large_size * 2, large_size * 2), "white")
    draw = ImageDraw.Draw(draft)
    bbox = draw.textbbox((0, 0), syllable, font=font, stroke_width=0)
    draw.text((-bbox[0] + 12, -bbox[1] + 12), syllable, fill="black", font=font)
    ink_box = draft.point(lambda pixel: 255 if pixel < 245 else 0).getbbox()
    if ink_box is None:
        raise ValueError(
            f"The selected font cannot render U+{ord(syllable):04X}: {font_path.name}"
        )

    glyph = draft.crop(ink_box)
    available_width = width - 6
    available_height = height - 6
    scale = min(available_width / glyph.width, available_height / glyph.height)
    glyph = glyph.resize(
        (max(1, round(glyph.width * scale)), max(1, round(glyph.height * scale))),
        Image.Resampling.LANCZOS,
    )
    canvas = Image.new("L", (width, height), "white")
    canvas.paste(glyph, ((width - glyph.width) // 2, (height - glyph.height) // 2))
    return canvas


def main() -> None:
    missing_fonts = [font for font in FONTS if not font.exists()]
    if missing_fonts:
        raise FileNotFoundError(f"Missing font files: {missing_fonts}")

    rng = random.Random(20261109)
    count = 0
    for initial_index, _ in enumerate(INITIAL_CONSONANTS):
        for vowel_index in VOWEL_INDICES.values():
            syllable = compose_syllable(initial_index, vowel_index)
            syllable_directory = OUTPUT_ROOT / syllable
            syllable_directory.mkdir(parents=True, exist_ok=True)

            for style_index, font_path in enumerate(FONTS, start=1):
                width = rng.randint(40, 60)
                height = rng.randint(40, 60)
                output_path = syllable_directory / f"{syllable}_style_{style_index:02d}.png"
                render_syllable(syllable, font_path, width, height).save(output_path)
                count += 1

    print(f"Created {count} syllable samples under {OUTPUT_ROOT}")


if __name__ == "__main__":
    main()
