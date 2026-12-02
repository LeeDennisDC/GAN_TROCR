"""Create small OCR samples from generated handwritten source glyphs."""

from __future__ import annotations

import random
import argparse
from collections import defaultdict
from pathlib import Path

from PIL import Image, ImageEnhance, ImageOps


PROJECT_ROOT = Path(__file__).resolve().parents[1]
SOURCE_ROOT = PROJECT_ROOT / "data" / "source_samples"
OUTPUT_ROOT = PROJECT_ROOT / "data" / "input"


def crop_to_ink(image: Image.Image) -> Image.Image:
    grayscale = ImageOps.grayscale(image)
    ink_mask = grayscale.point(lambda pixel: 255 if pixel < 220 else 0)
    bounds = ink_mask.getbbox()
    if bounds is None:
        raise ValueError("No handwritten ink was found in the source image.")

    left, top, right, bottom = bounds
    padding = max(2, int(max(right - left, bottom - top) * 0.08))
    return image.crop(
        (
            max(0, left - padding),
            max(0, top - padding),
            min(image.width, right + padding),
            min(image.height, bottom + padding),
        )
    )


def create_variant(
    glyph: Image.Image,
    rng: random.Random,
    rough: bool = False,
    preserve_shape: bool = False,
) -> Image.Image:
    width = rng.randint(40, 60)
    height = rng.randint(40, 60)
    canvas = Image.new("RGB", (width, height), "white")

    maximum_glyph_width = max(1, width - 8)
    maximum_glyph_height = max(1, height - 8)
    scale = min(maximum_glyph_width / glyph.width, maximum_glyph_height / glyph.height)
    scale *= 0.90 if preserve_shape else rng.uniform(0.70 if rough else 0.84, 0.96)
    glyph_size = (
        max(1, round(glyph.width * scale)),
        max(1, round(glyph.height * scale)),
    )
    resized = glyph.resize(glyph_size, Image.Resampling.LANCZOS)
    if preserve_shape:
        x = (width - resized.width) // 2
        y = (height - resized.height) // 2
        canvas.paste(resized, (x, y))
        return canvas

    resized = ImageEnhance.Contrast(resized).enhance(
        rng.uniform(0.72 if rough else 0.9, 1.20 if rough else 1.15)
    )
    rotated = resized.rotate(
        rng.uniform(-9.0 if rough else -4.0, 9.0 if rough else 4.0),
        resample=Image.Resampling.BICUBIC,
        expand=True,
        fillcolor="white",
    )

    offset = 4 if rough else 2
    x = (width - rotated.width) // 2 + rng.randint(-offset, offset)
    y = (height - rotated.height) // 2 + rng.randint(-offset, offset)
    canvas.paste(rotated, (x, y))
    return canvas


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source-root", type=Path, default=SOURCE_ROOT)
    parser.add_argument("--output-root", type=Path, default=OUTPUT_ROOT)
    parser.add_argument("--start-index", type=int, default=1)
    parser.add_argument("--samples-per-character", type=int, default=10)
    parser.add_argument("--seed", type=int, default=4060)
    parser.add_argument("--rough", action="store_true")
    parser.add_argument("--one-per-source", action="store_true")
    parser.add_argument("--preserve-shape", action="store_true")
    args = parser.parse_args()

    rng = random.Random(args.seed)
    source_files = sorted(args.source_root.glob("*/*_source*.png"))
    if not source_files:
        raise FileNotFoundError(f"No source glyphs found under {args.source_root}")

    next_index = defaultdict(lambda: args.start_index)
    for source_path in source_files:
        character = source_path.parent.name
        glyph = crop_to_ink(Image.open(source_path).convert("RGB"))
        character_directory = args.output_root / character
        character_directory.mkdir(parents=True, exist_ok=True)

        if args.one_per_source:
            indexes = [next_index[character]]
            next_index[character] += 1
        else:
            indexes = range(
                args.start_index, args.start_index + args.samples_per_character
            )

        for index in indexes:
            output_path = character_directory / f"{character}_{index:02d}.png"
            create_variant(
                glyph,
                rng,
                rough=args.rough,
                preserve_shape=args.preserve_shape,
            ).save(output_path)

    created_count = len(source_files) if args.one_per_source else len(source_files) * args.samples_per_character
    print(
        f"Created {created_count} samples "
        f"in {args.output_root}"
    )


if __name__ == "__main__":
    main()
