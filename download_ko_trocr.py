"""Download a pinned public Korean TrOCR checkpoint for local experiments."""

import argparse
import json
from pathlib import Path

from huggingface_hub import snapshot_download

REPO_ID = "ddobokki/ko-trocr"
REVISION = "fe4f13c7e32b6a0c964b0f120f1cc80845b426f9"
ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=ROOT / "models" / "ko_trocr")
    args = parser.parse_args()
    snapshot_download(
        repo_id=REPO_ID,
        revision=REVISION,
        local_dir=args.output_dir,
        allow_patterns=["*.json", "*.txt", "*.safetensors", "README.md"],
    )
    (args.output_dir / "download_source.json").write_text(
        json.dumps({"repo_id": REPO_ID, "revision": REVISION}, indent=2), encoding="utf-8"
    )
    print(f"Downloaded {REPO_ID}@{REVISION} to {args.output_dir}")


if __name__ == "__main__":
    main()
