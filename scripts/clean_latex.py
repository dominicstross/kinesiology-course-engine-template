import argparse
import json
import re
import shutil
import sys
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path

# Resolve relative to current working directory so calling from any course repo targets that repo's content/
CONTENT_DIR = Path.cwd() / "content"

# Standard HTML tags expected in module JSON strings
ALLOWED_HTML_TAGS = {
    "h1", "h2", "h3", "h4", "h5", "h6",
    "p", "br", "hr",
    "ul", "ol", "li",
    "strong", "b", "em", "i", "u", "small", "mark",
    "sub", "sup",
    "table", "caption", "thead", "tbody", "tfoot", "tr", "th", "td",
    "div", "span", "blockquote", "pre", "code", "a",
}

VOID_HTML_TAGS = {"br", "hr", "img", "meta", "link", "input"}

# Explicit mojibake replacements (UTF-8 bytes misread as Windows-1252 / Latin-1)
MOJIBAKE_FIXES = {
    "\ufeff": "",        # Stray UTF-8 BOM
    "â€”": "—",          # Em dash
    "â€“": "–",          # En dash
    "â€˜": "‘",          # Left single quote
    "â€™": "’",          # Right single quote / apostrophe
    "â€œ": "“",          # Left double quote
    "â€\x9d": "”",       # Right double quote (C1 control byte)
    "â€": "”",          # Right double quote
    "â€¢": "•",          # Bullet
    "â€¦": "…",          # Ellipsis
    "â„¢": "™",          # Trademark
    "â‰¤": "≤",          # Less than or equal
    "â‰¥": "≥",          # Greater than or equal
    "â‰ˆ": "≈",          # Approximately equal
    "â‡Œ": "⇌",          # Equilibrium arrows
    "Âµ": "µ",           # Micro sign (µm)
    "Â°": "°",           # Degree sign
    "Â±": "±",           # Plus-minus sign
    "Â·": "·",           # Middle dot
    "Ã—": "×",           # Multiplication sign
    "Ã·": "÷",           # Division sign
    "Ã©": "é",           # e-acute
    "Ã¨": "è",           # e-grave
    "Ã¡": "á",           # a-acute
    "Ã­": "í",           # i-acute
    "Ã³": "ó",           # o-acute
    "Ãº": "ú",           # u-acute
    "Ã±": "ñ",           # n-tilde
    "Â ": " ",           # Double-encoded non-breaking space
}

# Residual mojibake detector for any rarer sequences not in MOJIBAKE_FIXES
MOJIBAKE_RE = re.compile(
    r"â[\x80-\x9f\u20ac\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u017d\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u017e\u0178]"
    r"|Â[\xa0-\xff]"
    r"|Ã[\x80-\xbf]"
    r"|\ufffd"
    r"|\ufeff"
)

# Ordered symbol replacements inside math blocks
SYMBOL_MAP = [
    (r"\\rightleftharpoons", "⇌"),
    (r"\\sqrt\{([^{}]+)\}", r"√(\1)"),
    (r"\\sqrt\b", "√"),
    (r"\\sum\b", "Σ"),
    (r"\\bar\{([^{}]+)\}", "\\1\u0304"),
    (r"\\bar\s+([A-Za-z])", "\\1\u0304"),
    (r"\\times", "×"),
    (r"\\div", "÷"),
    (r"\\cdot", "·"),
    (r"\\approx", "≈"),
    (r"\\sim", "~"),
    (r"\\neq", "≠"),
    (r"\\leq", "≤"),
    (r"\\geq", "≥"),
    (r"\\pm", "±"),
    (r"\\degree", "°"),
    (r"\^\{\\circ\}", "°"),
    (r"\^\\circ", "°"),
    (r"\\Delta", "Δ"),
    (r"\\alpha", "α"),
    (r"\\beta", "β"),
    (r"\\gamma", "γ"),
    (r"\\theta", "θ"),
    (r"\\lambda", "λ"),
    (r"\\mu", "μ"),
    (r"\\sigma", "σ"),
    (r"\\Sigma", "Σ"),
    (r"\\omega", "ω"),
    (r"\\Omega", "Ω"),
    (r"\\%", "%"),
    (r"\{,\}", ","),
]

# Match 1 or 2 backslashes before (, ), [, ] after json.loads()
DISPLAY_DOLLAR_RE = re.compile(r"\$\$([\s\S]+?)\$\$")
PAREN_MATH_RE = re.compile(r"\\{1,2}\(([\s\S]+?)\\{1,2}\)")
BRACKET_MATH_RE = re.compile(r"\\{1,2}\[([\s\S]+?)\\{1,2}\]")
INLINE_DOLLAR_RE = re.compile(r"(?<!\\)\$([^0-9\s][^$\n]*?)\$")


class HTMLAuditParser(HTMLParser):
    """Checks HTML snippets for unknown tags, mismatched pairs, and unclosed tags."""

    def __init__(self):
        super().__init__(convert_charrefs=False)
        self.stack = []
        self.issues = []

    def handle_starttag(self, tag, attrs):
        tag_lower = tag.lower()
        if tag_lower not in ALLOWED_HTML_TAGS:
            self.issues.append(f"Unknown/typo tag <{tag}>")
        if tag_lower not in VOID_HTML_TAGS:
            self.stack.append(tag_lower)

    def handle_endtag(self, tag):
        tag_lower = tag.lower()
        if tag_lower not in ALLOWED_HTML_TAGS:
            self.issues.append(f"Unknown/typo closing tag </{tag}>")
            return
        if tag_lower in VOID_HTML_TAGS:
            return
        if not self.stack:
            self.issues.append(f"Unexpected closing tag </{tag}> with nothing open")
        elif self.stack[-1] != tag_lower:
            self.issues.append(
                f"Mismatched closing tag </{tag}> (expected </{self.stack[-1]}>)"
            )
            if tag_lower in self.stack:
                while self.stack and self.stack[-1] != tag_lower:
                    self.stack.pop()
                if self.stack:
                    self.stack.pop()
        else:
            self.stack.pop()

    def close(self):
        super().close()
        if self.stack:
            unclosed = ", ".join(f"<{t}>" for t in self.stack)
            self.issues.append(f"Unclosed tag(s): {unclosed}")


def repair_encoding_and_spaces(text: str) -> str:
    """Repair common UTF-8 mojibake sequences and replace non-breaking spaces."""
    for bad, good in MOJIBAKE_FIXES.items():
        if bad in text:
            text = text.replace(bad, good)
    if "\u00a0" in text:
        text = text.replace("\u00a0", " ")
    return text


def audit_html_and_encoding(text: str) -> list[str]:
    """Return a list of remaining HTML or encoding issues after repair."""
    issues = []

    # 1. Check for any unfixed UTF-8 mojibake sequences
    for m in MOJIBAKE_RE.finditer(text):
        start = max(0, m.start() - 12)
        end = min(len(text), m.end() + 12)
        snippet = text[start:end].replace("\n", " ")
        issues.append(f"Unrepaired mojibake {m.group(0)!r} in context: {snippet!r}")

    # 2. Check HTML structure if tags appear present
    if "<" in text or ">" in text:
        if re.search(r"<[a-zA-Z/][^>]*<", text):
            issues.append("Malformed tag with missing '>' before next '<'")
        parser = HTMLAuditParser()
        parser.feed(text)
        parser.close()
        issues.extend(parser.issues)

    return issues


def unwrap_text_commands(s: str) -> str:
    """Iteratively unwrap \\text{...}, \\mathrm{...}, \\mathbf{...}."""
    pattern = re.compile(r"\\(?:text|mathrm|mathbf|mathit)\{([^{}]*)\}")
    while pattern.search(s):
        s = pattern.sub(r"\1", s)
    return s


def convert_fractions(s: str) -> str:
    """Convert \\frac{num}{den} into num / den."""
    pattern = re.compile(r"\\frac\s*\{([^{}]*)\}\s*\{([^{}]*)\}")
    while pattern.search(s):
        s = pattern.sub(r"\1 / \2", s)
    return s


def flatten_nested_scripts(s: str) -> str:
    """Collapse nested <sub>...<sub>...</sub>...</sub> or <sup>...<sup>...</sup>...</sup> into a single tag."""
    sub_nested = re.compile(r"<sub>((?:(?!</sub>).)*?)<sub>(.*?)</sub>(.*?)</sub>")
    while sub_nested.search(s):
        s = sub_nested.sub(r"<sub>\1\2\3</sub>", s)

    sup_nested = re.compile(r"<sup>((?:(?!</sup>).)*?)<sup>(.*?)</sup>(.*?)</sup>")
    while sup_nested.search(s):
        s = sup_nested.sub(r"<sup>\1\2\3</sup>", s)

    return s


def clean_math_expression(expr: str) -> str:
    """Convert a single LaTeX math expression into clean HTML + Unicode."""
    s = expr.strip()

    # Collapse double-escaped backslashes (e.g. \\text -> \text, \\approx -> \approx)
    s = s.replace("\\\\", "\\")

    # 1. Convert symbols, radicals, bars & degree signs first (before generic ^ handling)
    for pat, repl in SYMBOL_MAP:
        s = re.sub(pat, repl, s)

    # 2. Unwrap \text{...} first so nested braces inside \frac{\text{...}}{...} clear, then convert fractions
    s = unwrap_text_commands(s)
    s = convert_fractions(s)

    # 3. Braced superscripts and subscripts: ^{2+} -> <sup>2+</sup>, _{2} -> <sub>2</sub>
    while re.search(r"\^\{([^{}]+)\}", s):
        s = re.sub(r"\^\{([^{}]+)\}", r"<sup>\1</sup>", s)
    while re.search(r"_\{([^{}]+)\}", s):
        s = re.sub(r"_\{([^{}]+)\}", r"<sub>\1</sub>", s)

    # 4. Single-token superscripts and subscripts: ^2, ^+, _2, _m, _r
    s = re.sub(r"\^([A-Za-z0-9+\-])", r"<sup>\1</sup>", s)
    s = re.sub(r"_([A-Za-z0-9+\-])", r"<sub>\1</sub>", s)

    # 5. Flatten any nested <sub> or <sup> tags (e.g., P_{AO2} -> P<sub>AO2</sub>) and run fractions again
    s = flatten_nested_scripts(s)
    s = convert_fractions(s)

    # 6. Strip leftover grouping braces and normalize spacing
    s = s.replace("{", "").replace("}", "")
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s


def clean_bare_latex(text: str) -> str:
    """Clean stray LaTeX commands/wrappers that appear outside $...$ or \\(...\\) delimiters."""
    # Collapse double backslashes before known LaTeX command names (use lambda to avoid regex template escape error)
    text = re.sub(
        r"\\\\(?=(?:text|mathrm|mathbf|mathit|frac|sqrt|sum|bar|rightleftharpoons|times|div|cdot|approx|sim|neq|leq|geq|pm|degree|Delta|alpha|beta|gamma|theta|lambda|mu|sigma|Sigma|omega|Omega)\b)",
        lambda m: "\\",
        text,
    )

    # Replace bare symbol commands and unwrap \text{...} before converting fractions
    for pat, repl in SYMBOL_MAP:
        text = re.sub(pat, repl, text)
    text = unwrap_text_commands(text)
    text = convert_fractions(text)

    # Convert braced superscripts/subscripts attached to identifiers/tags (e.g. Ca^{2+}, VO_{2}, P_{AO2})
    while re.search(r"(?<=[A-Za-z0-9>)])\^\{([^{}]+)\}", text):
        text = re.sub(r"(?<=[A-Za-z0-9>)])\^\{([^{}]+)\}", r"<sup>\1</sup>", text)
    while re.search(r"(?<=[A-Za-z0-9>)])_\{([^{}]+)\}", text):
        text = re.sub(r"(?<=[A-Za-z0-9>)])_\{([^{}]+)\}", r"<sub>\1</sub>", text)

    text = flatten_nested_scripts(text)
    text = convert_fractions(text)
    return text


def clean_string(text: str) -> str:
    # Step 1: Repair UTF-8 mojibake & non-breaking spaces first
    text = repair_encoding_and_spaces(text)

    # Step 2: Convert delimited LaTeX math expressions
    text = DISPLAY_DOLLAR_RE.sub(lambda m: clean_math_expression(m.group(1)), text)
    text = PAREN_MATH_RE.sub(lambda m: clean_math_expression(m.group(1)), text)
    text = BRACKET_MATH_RE.sub(lambda m: clean_math_expression(m.group(1)), text)
    text = INLINE_DOLLAR_RE.sub(lambda m: clean_math_expression(m.group(1)), text)

    # Step 3: Clean any remaining un-delimited LaTeX commands
    text = clean_bare_latex(text)
    return text


def transform_node(node):
    """Recursively clean all strings in a parsed JSON structure."""
    if isinstance(node, str):
        return clean_string(node)
    if isinstance(node, list):
        return [transform_node(item) for item in node]
    if isinstance(node, dict):
        return {k: transform_node(v) for k, v in node.items()}
    return node


def audit_tree(node, path="root"):
    """Scan cleaned JSON for residual LaTeX, malformed HTML, or unrepaired mojibake."""
    residual_re = re.compile(
        r"\$\$|\\\(|\\\)|\\\[|\\\]|\\(?:text|frac|sqrt|sum|bar|times|sim|approx|rightleftharpoons|Delta)\b"
    )
    latex_hits = []
    html_encoding_hits = []

    if isinstance(node, str):
        for m in residual_re.finditer(node):
            latex_hits.append((path, m.group(0)))
        for issue in audit_html_and_encoding(node):
            html_encoding_hits.append((path, issue))
    elif isinstance(node, list):
        for i, item in enumerate(node):
            l_h, he_h = audit_tree(item, f"{path}[{i}]")
            latex_hits.extend(l_h)
            html_encoding_hits.extend(he_h)
    elif isinstance(node, dict):
        for k, v in node.items():
            l_h, he_h = audit_tree(v, f"{path}.{k}")
            latex_hits.extend(l_h)
            html_encoding_hits.extend(he_h)

    return latex_hits, html_encoding_hits


def main():
    parser = argparse.ArgumentParser(
        description="Clean stray LaTeX, repair mojibake/NBSP, and audit HTML in module JSON files."
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Write cleanup changes to disk (creates a timestamped backup folder unless --no-backup is set).",
    )
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="Skip creating a timestamped _backup_content_* folder when using --apply.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 1 if invalid JSON, residual LaTeX, or HTML/encoding issues remain.",
    )
    args = parser.parse_args()

    if not CONTENT_DIR.exists():
        print(f"[ERROR] Could not find content folder at: {CONTENT_DIR}")
        sys.exit(1)

    json_files = sorted(CONTENT_DIR.rglob("*.json"))
    backup_dir = None
    if args.apply and not args.no_backup:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = Path.cwd() / f"_backup_content_{stamp}"

    invalid_count = 0
    modified_count = 0
    residual_latex_count = 0
    html_encoding_count = 0

    for file_path in json_files:
        raw_text = file_path.read_text(encoding="utf-8-sig")
        try:
            data = json.loads(raw_text)
        except json.JSONDecodeError as e:
            invalid_count += 1
            print(f"[INVALID JSON] {file_path.relative_to(Path.cwd())} (Line {e.lineno}: {e.msg})")
            continue

        cleaned_data = transform_node(data)
        new_text = json.dumps(cleaned_data, indent=2, ensure_ascii=False) + "\n"
        rel_path = file_path.relative_to(Path.cwd())

        if cleaned_data != data:
            modified_count += 1
            print(f"{'[UPDATED]' if args.apply else '[WOULD UPDATE]'} {rel_path}")

            if args.apply:
                if backup_dir:
                    dest_backup = backup_dir / rel_path
                    dest_backup.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(file_path, dest_backup)
                file_path.write_text(new_text, encoding="utf-8")

        latex_hits, html_encoding_hits = audit_tree(cleaned_data)

        if latex_hits:
            residual_latex_count += len(latex_hits)
            for r_path, token in latex_hits:
                print(f"  [RESIDUAL LATEX] {rel_path} -> {r_path}: {token!r}")

        if html_encoding_hits:
            html_encoding_count += len(html_encoding_hits)
            for h_path, issue in html_encoding_hits:
                print(f"  [HTML/ENCODING]  {rel_path} -> {h_path}: {issue}")

    mode = "APPLIED" if args.apply else "DRY RUN (no files modified)"
    print(f"\n=== {mode} ===")
    print(
        f"Scanned: {len(json_files)} files | "
        f"Invalid JSON: {invalid_count} | "
        f"Cleaned: {modified_count} file(s) | "
        f"Residual LaTeX: {residual_latex_count} | "
        f"HTML/Encoding: {html_encoding_count}"
    )
    if backup_dir and modified_count:
        print(f"Backup saved to: {backup_dir.resolve()}")

    if args.strict and (invalid_count or residual_latex_count or html_encoding_count):
        sys.exit(1)


if __name__ == "__main__":
    main()