import json
import re
from pathlib import Path

CONTENT_DIR = Path("content")
MANIFEST_PATH = CONTENT_DIR / "manifest.json"


def get_meta(file_path: Path) -> dict:
    data = json.loads(file_path.read_text(encoding="utf-8-sig"))
    if isinstance(data, dict):
        return data.get("meta") or {}
    if isinstance(data, list):
        for item in data:
            if isinstance(item, dict) and isinstance(item.get("meta"), dict):
                return item["meta"]
    return {}


def main():
    existing_titles = {}
    if MANIFEST_PATH.exists():
        manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8-sig"))
        for unit in manifest.get("units", []):
            for ch in unit.get("chapters", []):
                existing_titles[ch.get("id", "")] = ch.get("title", "")

    ch_dirs = sorted(
        [d for d in CONTENT_DIR.iterdir() if d.is_dir() and re.match(r"^ch\d+$", d.name, re.I)],
        key=lambda p: int(re.sub(r"\D", "", p.name)),
    )

    for d in ch_dirs:
        files = sorted(d.glob("*_content.json"))
        if not files:
            print(f"{d.name}: (no *_content.json files)")
            continue

        cur = existing_titles.get(d.name, "(not in manifest)")
        print(f"\n=== {d.name} [Current manifest title: {cur}] ===")
        for f in files:
            meta = get_meta(f)
            print(f"  - {meta.get('mod', f.stem)}: {meta.get('moduleTitle', '(missing moduleTitle)')}")


if __name__ == "__main__":
    main()