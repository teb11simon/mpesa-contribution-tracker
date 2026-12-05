r"""Run Google Cloud Vision on note photos and print the text, for an accuracy check.

Usage (PowerShell):
    $env:GOOGLE_VISION_API_KEY = "your-key"
    python scratch\test_vision.py "C:\path\to\note_photos"

Compare the printed text with what the notes actually say.
"""
import base64
import os
import sys
from pathlib import Path

import requests

EXTS = {".jpg", ".jpeg", ".png", ".bmp"}


def read_text(path: Path, api_key: str) -> str:
    content = base64.b64encode(path.read_bytes()).decode("ascii")
    body = {"requests": [{
        "image": {"content": content},
        "features": [{"type": "DOCUMENT_TEXT_DETECTION"}],
        "imageContext": {"languageHints": ["en"]},
    }]}
    resp = requests.post(
        "https://vision.googleapis.com/v1/images:annotate",
        headers={"x-goog-api-key": api_key},
        json=body,
        timeout=60,
    )
    resp.raise_for_status()
    result = resp.json()["responses"][0]
    if "error" in result:
        return f"[API error: {result['error'].get('message', 'unknown')}]"
    return result.get("fullTextAnnotation", {}).get("text", "[no text found]")


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    api_key = os.environ.get("GOOGLE_VISION_API_KEY")
    if not api_key:
        sys.exit("Set GOOGLE_VISION_API_KEY first.")
    folder = Path(sys.argv[1])
    images = sorted(p for p in folder.iterdir() if p.suffix.lower() in EXTS)
    if not images:
        sys.exit(f"No images found in {folder}")
    for img in images:
        print("=" * 70)
        print(img.name)
        print("-" * 70)
        print(read_text(img, api_key))
        print()


if __name__ == "__main__":
    main()
