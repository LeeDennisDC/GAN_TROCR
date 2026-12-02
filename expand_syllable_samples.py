"""Add ten distinct handwriting-font samples to every three-image syllable set."""

from __future__ import annotations

import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


PROJECT_ROOT = Path(__file__).resolve().parents[1]
INPUT_ROOT = PROJECT_ROOT / "data" / "input"
FONT_ROOT = PROJECT_ROOT / "assets" / "fonts"
FONTS = (
    FONT_ROOT / "Gaegu-Regular.ttf",
    FONT_ROOT / "Gugi-Regular.ttf",
    FONT_ROOT / "HiMelody-Regular.ttf",
    FONT_ROOT / "Dokdo-Regular.ttf",
    FONT_ROOT / "SingleDay-Regular.ttf",
    FONT_ROOT / "PoorStory-Regular.ttf",
    FONT_ROOT / "GamjaFlower-Regular.ttf",
    FONT_ROOT / "Jua-Regular.ttf",
    FONT_ROOT / "EastSeaDokdo-Regular.ttf",
    FONT_ROOT / "KirangHaerang-Regular.ttf",
)
FALLBACK_FONTS = (
    FONT_ROOT / "NanumPenScript-Regular.ttf",
    FONT_ROOT / "NanumBrushScript-Regular.ttf",
    FONT_ROOT / "GowunBatang-Regular.ttf",
)


def render(character: str, font_path: Path, width: int, height: int) -> Image.Image | None:
    """Render a font-defined glyph; no blur, rotation, or duplicate copying."""

    font = ImageFont.truetype(str(font_path), size=180)
    draft = Image.new("L", (400, 400), "white")
    draw = ImageDraw.Draw(draft)
    bbox = draw.textbbox((0, 0), character, font=font)
    draw.text((20 - bbox[0], 20 - bbox[1]), character, font=font, fill="black")
    ink_box = draft.point(lambda pixel: 255 if pixel < 245 else 0).getbbox()
    if ink_box is None:
        return None

    glyph = draft.crop(ink_box)
    scale = min((width - 6) / glyph.width, (height - 6) / glyph.height)
    glyph = glyph.resize(
        (max(1, round(glyph.width * scale)), max(1, round(glyph.height * scale))),
        Image.Resampling.LANCZOS,
    )
    canvas = Image.new("L", (width, height), "white")
    canvas.paste(glyph, ((width - glyph.width) // 2, (height - glyph.height) // 2))
    return canvas


def main() -> None:
    missing = [font.name for font in (*FONTS, *FALLBACK_FONTS) if not font.exists()]
    if missing:
        raise FileNotFoundError(f"Missing handwriting fonts: {', '.join(missing)}")

    rng = random.Random(20261111)
    targets = sorted(
        directory
        for directory in INPUT_ROOT.iterdir()
        if directory.is_dir()
        and len(list(directory.glob("*_style_*.png"))) in (3, 13)
    )
    if len(targets) != 171:
        raise RuntimeError(f"Expected 171 target labels, found {len(targets)}")

    created = 0
    for directory in targets:
        character = directory.name
        for offset, font_path in enumerate(FONTS, start=4):
            output = directory / f"{character}_style_{offset:02d}.png"
            width, height = rng.randint(40, 60), rng.randint(40, 60)
            image = render(character, font_path, width, height)
            if image is None:
                for fallback_font in FALLBACK_FONTS:
                    image = render(character, fallback_font, width, height)
                    if image is not None:
                        break
            if image is None:
                raise ValueError(f"Cannot render {character!r} with any installed font")
            image.save(output)
            created += 1

    print(f"Created {created} samples for {len(targets)} labels.")


if __name__ == "__main__":
    main()
