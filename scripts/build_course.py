import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
REPO_ROOT = Path.cwd()
CONTENT_DIR = REPO_ROOT / "content"
MANIFEST_PATH = CONTENT_DIR / "manifest.json"


def run_step(label: str, cmd: list[str]) -> None:
    print(f"\n--- {label} ---")
    result = subprocess.run(cmd)
    if result.returncode != 0:
        print(f"\n[BUILD HALTED] Step failed: {label}")
        sys.exit(result.returncode)


def natural_mod_key(mod_str: str) -> tuple:
    """Sort module IDs numerically (e.g., '1.2' before '1.10')."""
    parts = re.split(r"(\d+)", str(mod_str))
    return tuple(int(p) if p.isdigit() else p for p in parts)


def extract_module_meta(content_file: Path) -> tuple[str, str]:
    """Read meta.mod and meta.moduleTitle from *_content.json (supports dict or list root)."""
    raw = content_file.read_text(encoding="utf-8-sig")
    data = json.loads(raw)

    meta = {}
    if isinstance(data, dict):
        meta = data.get("meta") or {}
    elif isinstance(data, list):
        for item in data:
            if isinstance(item, dict) and isinstance(item.get("meta"), dict):
                meta = item["meta"]
                break

    fallback_mod = content_file.stem.replace("_content", "")
    mod_id = str(meta.get("mod") or fallback_mod).strip()
    mod_title = str(
        meta.get("moduleTitle")
        or meta.get("title")
        or f"Module {mod_id}"
    ).strip()

    return mod_id, mod_title


def rebuild_content_manifest() -> None:
    """Scan ch## folders in content/ and rebuild content/manifest.json."""
    print("\n--- Step 2: Rebuild content/manifest.json ---")

    if not CONTENT_DIR.exists():
        print(f"[ERROR] Missing content directory: {CONTENT_DIR}")
        sys.exit(1)

    existing = {}
    if MANIFEST_PATH.exists():
        try:
            existing = json.loads(MANIFEST_PATH.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as e:
            print(f"[ERROR] Existing content/manifest.json is invalid JSON: {e}")
            sys.exit(1)

    existing_chapters = {}
    for unit in existing.get("units", []):
        for ch in unit.get("chapters", []):
            ch_id = str(ch.get("id", "")).strip()
            if ch_id:
                existing_chapters[ch_id] = ch

    ch_dirs = sorted(
        [d for d in CONTENT_DIR.iterdir() if d.is_dir() and re.match(r"^ch\d+$", d.name, re.I)],
        key=lambda p: int(re.sub(r"\D", "", p.name)),
    )

    if not ch_dirs:
        print("[ERROR] No ch## folders found inside content/")
        sys.exit(1)

    rebuilt_chapters = {}
    total_modules = 0

    for ch_dir in ch_dirs:
        ch_num = int(re.sub(r"\D", "", ch_dir.name))
        ch_id = f"ch{ch_num:02d}"
        content_files = sorted(ch_dir.glob("*_content.json"))

        if not content_files:
            print(f"  [WARN] {ch_dir.name} has no *_content.json files; skipping.")
            continue

        modules = []
        for cf in content_files:
            mod_id, mod_title = extract_module_meta(cf)
            modules.append({"mod": mod_id, "title": mod_title})

        modules.sort(key=lambda m: natural_mod_key(m["mod"]))
        total_modules += len(modules)

        prev = existing_chapters.get(ch_id, {})
        ch_title = prev.get("title") or f"Chapter {ch_num}"

        rebuilt_chapters[ch_id] = {
            "id": ch_id,
            "number": prev.get("number", ch_num),
            "title": ch_title,
            "modules": modules,
        }

    units = existing.get("units")
    if units and isinstance(units, list):
        assigned = set()
        new_units = []
        for unit in units:
            unit_copy = {k: v for k, v in unit.items() if k != "chapters"}
            unit_ch_list = []
            for ch in unit.get("chapters", []):
                cid = str(ch.get("id", "")).strip()
                if cid in rebuilt_chapters:
                    unit_ch_list.append(rebuilt_chapters[cid])
                    assigned.add(cid)
            unit_copy["chapters"] = unit_ch_list
            new_units.append(unit_copy)

        unassigned = [
            rebuilt_chapters[cid]
            for cid in sorted(rebuilt_chapters.keys())
            if cid not in assigned
        ]
        if unassigned:
            new_units[0]["chapters"].extend(unassigned)
            new_units[0]["chapters"].sort(key=lambda c: int(re.sub(r"\D", "", c["id"])))
    else:
        new_units = [
            {
                "id": "unit1",
                "title": "Course Modules",
                "chapters": [
                    rebuilt_chapters[cid] for cid in sorted(rebuilt_chapters.keys())
                ],
            }
        ]

    manifest_out = {k: v for k, v in existing.items() if k != "units"}
    manifest_out["units"] = new_units

    MANIFEST_PATH.write_text(
        json.dumps(manifest_out, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    print(
        f"Updated {MANIFEST_PATH.relative_to(REPO_ROOT)}: "
        f"{len(rebuilt_chapters)} chapters, {total_modules} modules."
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Clean content JSON, rebuild content/manifest.json, sync chapter titles, and build downloads."
    )
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="Pass --no-backup to clean_latex.py to skip creating _backup_content_* folders.",
    )
    args = parser.parse_args()

    py = sys.executable
    links_md = REPO_ROOT / "downloads" / "links.md"

    # 1. Clean LaTeX/mojibake and validate JSON + HTML
    clean_script = SCRIPTS_DIR / "clean_latex.py"
    if not clean_script.exists():
        print(f"[ERROR] Missing {clean_script}")
        sys.exit(1)

    clean_cmd = [py, str(clean_script), "--apply", "--strict"]
    if args.no_backup:
        clean_cmd.append("--no-backup")

    run_step("Step 1: Clean LaTeX & Validate Content JSON", clean_cmd)

    # 2. Rebuild content/manifest.json across all ch## folders
    rebuild_content_manifest()

    # 3. Sync chapter titles from downloads/links.md into content/manifest.json
    sync_titles_script = SCRIPTS_DIR / "sync_chapter_titles.py"
    if sync_titles_script.exists() and links_md.exists():
        run_step(
            "Step 3: Sync Chapter Titles from downloads/links.md",
            [py, str(sync_titles_script), "--apply"],
        )
    else:
        print("\n--- Step 3: Sync Chapter Titles (skipped; missing sync_chapter_titles.py or downloads/links.md) ---")

    # 4. Rebuild downloads/manifest.json from downloads/links.md
    downloads_script = SCRIPTS_DIR / "build_downloads.py"
    if downloads_script.exists() and links_md.exists():
        run_step(
            "Step 4: Build Downloads Manifest",
            [py, str(downloads_script)],
        )
    else:
        print("\n--- Step 4: Build Downloads Manifest (skipped; no downloads/links.md found) ---")

    print("\n[BUILD SUCCESS] Content cleaned, manifests rebuilt, chapter titles synced, and downloads updated.")


if __name__ == "__main__":
    main()