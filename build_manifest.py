"""Build a KR-TROCR training manifest from character-labelled image folders."""

from __future__ import annotations

import argparse
import csv
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT_ROOT = PROJECT_ROOT / "data" / "input"
DEFAULT_OUTPUT_PATH = PROJECT_ROOT / "data" / "manifests" / "train.csv"
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png"}


def build_manifest(input_root: Path, output_path: Path) -> int:
    rows: list[dict[str, str]] = []

    for image_path in sorted(input_root.glob("*/*")):
        if not image_path.is_file() or image_path.suffix.lower() not in IMAGE_SUFFIXES:
            continue

        label = image_path.parent.name
        if len(label) != 1:
            raise ValueError(
                f"The parent folder must be one Korean character: {image_path.parent}"
            )

        rows.append(
            {
                "image_path": image_path.relative_to(PROJECT_ROOT).as_posix(),
                "label": label,
            }
        )

    if not rows:
        raise FileNotFoundError(f"No PNG, JPG, or JPEG files found under {input_root}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=["image_path", "label"])
        writer.writeheader()
        writer.writerows(rows)

    return len(rows)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input-root", type=Path, default=DEFAULT_INPUT_ROOT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT_PATH)
    args = parser.parse_args()

    count = build_manifest(args.input_root, args.output)
    print(f"Wrote {count} records to {args.output}")


if __name__ == "__main__":
    main()
