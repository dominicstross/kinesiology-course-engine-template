import argparse
import json
import re
import sys
from pathlib import Path

REPO_ROOT = Path.cwd()
LINKS_MD = REPO_ROOT / "downloads" / "links.md"
MANIFEST_PATH = REPO_ROOT / "content" / "manifest.json"

# Matches Markdown headings like:
#   ## Chapter 1: Structure and Function of Body Systems
#   ## Ch 01 - Biomechanics of Resistance Exercise
#   ## ch12 — Program Design
CHAPTER_HEADING_RE = re.compile(
    r"^#{1,3}\s+(?:Chapter|Ch\.?)\s*0*(\d+)\s*[:\-–—.]?\s*(.*)$",
    re.IGNORECASE,
)


def parse_chapter_titles(md_path: Path) -> dict[str, str]:
    """Extract { 'ch01': 'Chapter 1: ...', ... } from downloads/links.md."""
    titles: dict[str, str] = {}
    for raw_line in md_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        m = CHAPTER_HEADING_RE.match(line)
        if not m:
            continue

        ch_num = int(m.group(1))
        ch_id = f"ch{ch_num:02d}"
        subtitle = m.group(2).strip()

        # Keep clean "Chapter N: Subtitle" format if a subtitle is present
        if subtitle:
            titles[ch_id] = f"Chapter {ch_num}: {subtitle}"
        else:
            titles[ch_id] = f"Chapter {ch_num}"

    return titles


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Sync chapter titles from downloads/links.md into content/manifest.json."
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Write updated chapter titles to content/manifest.json.",
    )
    parser.add_argument(
        "--subtitle-only",
        action="store_true",
        help="Omit the 'Chapter N: ' prefix and store only the chapter name.",
    )
    args = parser.parse_args()

    if not LINKS_MD.exists():
        print(f"[ERROR] Missing {LINKS_MD}")
        sys.exit(1)
    if not MANIFEST_PATH.exists():
        print(f"[ERROR] Missing {MANIFEST_PATH}")
        sys.exit(1)

    parsed_titles = parse_chapter_titles(LINKS_MD)
    if not parsed_titles:
        print("[WARN] No chapter headings (e.g., '## Chapter 1: Title') found in downloads/links.md.")
        sys.exit(0)

    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8-sig"))
    updated = 0

    for unit in manifest.get("units", []):
        for ch in unit.get("chapters", []):
            ch_id = str(ch.get("id", "")).strip().lower()
            if ch_id not in parsed_titles:
                continue

            new_title = parsed_titles[ch_id]
            if args.subtitle_only and ": " in new_title:
                new_title = new_title.split(": ", 1)[1]

            old_title = ch.get("title", "")
            if old_title != new_title:
                updated += 1
                tag = "[UPDATED]" if args.apply else "[WOULD UPDATE]"
                print(f"{tag} {ch_id}: {old_title!r} -> {new_title!r}")
                if args.apply:
                    ch["title"] = new_title

    if args.apply and updated:
        MANIFEST_PATH.write_text(
            json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )

    mode = "APPLIED" if args.apply else "DRY RUN (no files modified)"
    print(f"\n=== {mode} ===")
    print(f"Matched headings in links.md: {len(parsed_titles)} | Chapters updated: {updated}")


if __name__ == "__main__":
    main()