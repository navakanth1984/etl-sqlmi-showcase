"""Fast (<5s) shift-left sensor for the sanitized static etl-sqlmi-showcase site."""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKIP_DIRS = {".git", ".venv", "__pycache__", ".pytest_cache", ".vercel", "node_modules", ".export_tmp"}
VOID_HTML_TAGS = {
    "area", "base", "br", "col", "embed", "hr", "img", "input",
    "link", "meta", "param", "source", "track", "wbr",
}
REQUIRED_HTML_FILES = ("index.html", "presentation.html", "workflows.html")
EXTERNAL_PREFIXES = ("http://", "https://", "//")

# Tokens are assembled dynamically so this scanner file never self-matches.
FORBIDDEN_LITERALS = (
    ("vercel_tok", "".join(["VERCEL", "_TOKEN"])),
    ("aws_sec", "".join(["AWS_", "SECRET"])),
    ("github_oauth", "".join(["gh", "o_"])),
    ("github_pat", "".join(["gh", "p_"])),
    ("github_fine_pat", "".join(["github", "_pat_"])),
    ("private_key_pem", "".join(["BEGIN ", "PRIVATE KEY"])),
    ("private_key_rsa", "".join(["BEGIN RSA ", "PRIVATE KEY"])),
    ("private_key_openssh", "".join(["BEGIN OPENSSH ", "PRIVATE KEY"])),
    ("instr_key", "".join(["Instrumentation", "Key"])),
    ("live_suffix_bck", "".join(["bck264", "ypunmok"])),
    ("live_nat_ip", "".join(["20.207.", "200.242"])),
    ("live_org_handle", "".join(["nav", "kanthr"])),
    ("live_user_name", "".join(["nav", "akanth"])),
    ("live_guid_1", "".join(["11a0", "2b49"])),
    ("live_guid_2", "".join(["a1ce", "2694"])),
    ("live_guid_3", "".join(["7264", "b209"])),
    ("live_guid_4", "".join(["852c", "cd78"])),
    ("live_local_drive", "".join(["D:\\", "nav", "akanth001"])),
    ("live_run_id", "".join(["pp9", "m04h"])),
    ("live_secret_id", "".join(["kob", "0t8d"])),
)

FORBIDDEN_REGEXES = (
    ("aws_access_key", re.compile(r"".join(["AK", "IA", "[0-9A-Z]{16}"]))),
    ("aws_sec_assign", re.compile(r"(?i)" + "".join(["AWS_", "SECRET"]) + r"(?:_ACCESS_KEY)?\s*[:=]\s*[\"']?[A-Za-z0-9+/]{12,}")),
    ("sql_conn_server", re.compile(r"(?i)" + "".join(["SQL_CONNECTION_", "STRING"]) + r"\s*=\s*[\"']?Server\s*=")),
    ("sql_pwd_assign", re.compile(r"(?i)(?:^|[;\s])" + "".join(["PW", "D"]) + r"\s*=")),
    ("azure_account_key", re.compile(r"".join(["Account", "Key="]) + r"[A-Za-z0-9+/=]{20,}")),
    ("sas_signature", re.compile(r"[?&]sig=[A-Za-z0-9%+/=]{20,}")),
)

NETWORK_API_CALL = re.compile(r"\b(?:fetch|XMLHttpRequest|WebSocket|sendBeacon)\s*\(")


@dataclass(frozen=True)
class Violation:
    check: str
    location: str
    problem: str
    remediation: str

    def format(self) -> str:
        return f"[FAIL][{self.check}] {self.location}: {self.problem}\n  Fix: {self.remediation}"


class _HtmlInspector(HTMLParser):
    """Track tag balance, external resource references, and inline <script> blocks."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=False)
        self.stack: list[tuple[str, int]] = []
        self.tag_errors: list[tuple[int, str]] = []
        self.external_refs: list[tuple[int, str]] = []
        self.scripts: list[tuple[int, str]] = []
        self._in_script = False
        self._script_line = 0
        self._script_buf: list[str] = []
        self._script_has_src = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        line = self.getpos()[0]
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t in ("script", "link", "iframe", "img"):
            key = "href" if t == "link" else "src"
            ref = attr_map.get(key, "").strip()
            if ref and (ref.startswith(EXTERNAL_PREFIXES) or ref.startswith("/api") or ref.startswith("api/")):
                self.external_refs.append((line, f"<{t} {key}={ref!r}>"))
        if t == "script":
            self._in_script = True
            self._script_line = line
            self._script_buf = []
            self._script_has_src = "src" in attr_map
        if t not in VOID_HTML_TAGS:
            self.stack.append((t, line))

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        line = self.getpos()[0]
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t in ("script", "link", "iframe", "img"):
            key = "href" if t == "link" else "src"
            ref = attr_map.get(key, "").strip()
            if ref and (ref.startswith(EXTERNAL_PREFIXES) or ref.startswith("/api") or ref.startswith("api/")):
                self.external_refs.append((line, f"<{t} {key}={ref!r}>"))

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        line = self.getpos()[0]
        if t == "script" and self._in_script:
            if not self._script_has_src:
                self.scripts.append((self._script_line, "".join(self._script_buf)))
            self._in_script = False
            self._script_buf = []
        if t in VOID_HTML_TAGS:
            return
        if not self.stack:
            self.tag_errors.append((line, f"unexpected closing </{t}> with empty tag stack"))
            return
        top, open_line = self.stack[-1]
        if top == t:
            self.stack.pop()
            return
        self.tag_errors.append((line, f"expected </{top}> (opened at line {open_line}) before </{t}>"))
        for idx in range(len(self.stack) - 1, -1, -1):
            if self.stack[idx][0] == t:
                del self.stack[idx:]
                break

    def handle_data(self, data: str) -> None:
        if self._in_script and not self._script_has_src:
            self._script_buf.append(data)


def iter_repo_paths(root: Path) -> tuple[list[Path], list[Path]]:
    """Return (directories, files) under root, pruning .git/.vercel/caches."""
    dirs_found: list[Path] = []
    files_found: list[Path] = []
    for dirpath, dirnames, filenames in os.walk(root):
        kept: list[str] = []
        for d in sorted(dirnames):
            if d in SKIP_DIRS:
                continue
            kept.append(d)
            dirs_found.append(Path(dirpath) / d)
        dirnames[:] = kept
        for name in sorted(filenames):
            files_found.append(Path(dirpath) / name)
    return dirs_found, files_found


def check_no_api_or_env(root: Path, dirs: list[Path], files: list[Path]) -> list[Violation]:
    """Ensure the repo contains no api/, .env*, serverless config, or stray Python endpoints."""
    violations: list[Violation] = []
    for d in dirs:
        if d.name.lower() == "api":
            rel = d.relative_to(root).as_posix()
            violations.append(Violation(
                check="no-api",
                location=rel,
                problem="forbidden 'api/' directory in static showcase repo",
                remediation=f"Delete '{rel}/' so this repo remains 100% static HTML/CSS/JS with zero serverless endpoints.",
            ))
    for path in files:
        rel = path.relative_to(root)
        rel_str = rel.as_posix()
        if path.name.lower().startswith(".env"):
            violations.append(Violation(
                check="no-env",
                location=rel_str,
                problem="forbidden '.env*' file in public showcase repo",
                remediation=f"Remove '{rel_str}' immediately and keep '.env*' ignored in .gitignore.",
            ))
        if path.suffix.lower() == ".py" and (len(rel.parts) < 2 or rel.parts[0] != "scripts"):
            violations.append(Violation(
                check="no-api",
                location=rel_str,
                problem="Python file exists outside scripts/",
                remediation=f"Move '{rel_str}' into scripts/ if it is a local sensor, or delete any Python server endpoint.",
            ))
    vercel_cfg = root / "vercel.json"
    if vercel_cfg.exists():
        violations.extend(_check_vercel_json(vercel_cfg))
    return violations


def _check_vercel_json(path: Path) -> list[Violation]:
    violations: list[Violation] = []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        return [Violation("no-api", "vercel.json", f"invalid JSON: {e}", "Fix JSON syntax in vercel.json.")]
    for key in ("functions", "builds"):
        if key in data:
            violations.append(Violation(
                check="no-api",
                location="vercel.json",
                problem=f"forbidden serverless '{key}' block",
                remediation=f"Remove '{key}' from vercel.json; only static headers and cleanUrls are allowed.",
            ))
    for key in ("rewrites", "redirects"):
        for entry in data.get(key, []):
            dest = str(entry.get("destination", ""))
            src = str(entry.get("source", ""))
            if dest.startswith(EXTERNAL_PREFIXES) or "/api" in dest or "/api" in src:
                violations.append(Violation(
                    check="no-api",
                    location="vercel.json",
                    problem=f"forbidden API/external rule in '{key}': {entry}",
                    remediation=f"Remove API or external proxy rules from '{key}' in vercel.json.",
                ))
    return violations


def check_secrets_and_leaks(root: Path, files: list[Path]) -> list[Violation]:
    """Scan all text files for secret patterns and leaked live/private identifiers."""
    violations: list[Violation] = []
    for path in files:
        if path.suffix.lower() in {".png", ".jpg", ".jpeg", ".gif", ".ico", ".woff", ".woff2", ".pdf", ".docx"}:
            continue
        rel = path.relative_to(root).as_posix()
        text = path.read_text(encoding="utf-8", errors="ignore")
        for lineno, line in enumerate(text.splitlines(), 1):
            lowered = line.lower()
            hit = None
            for rule, literal in FORBIDDEN_LITERALS:
                if literal.lower() in lowered:
                    hit = f"matched forbidden '{rule}'"
                    break
            if hit is None:
                for rule, pattern in FORBIDDEN_REGEXES:
                    if pattern.search(line):
                        hit = f"matched forbidden pattern '{rule}'"
                        break
            if hit is not None:
                violations.append(Violation(
                    check="sanitize",
                    location=f"{rel}:{lineno}",
                    problem=hit,
                    remediation=(
                        f"Sanitize {rel}:{lineno}: replace live/private IDs or credentials with generic "
                        "placeholders (e.g., dev, 203.0.113.10, your-ado-org, <subscription-id>)."
                    ),
                ))
    return violations


def _check_js_syntax(rel: str, lineno: int, code: str) -> list[Violation]:
    violations: list[Violation] = []
    if NETWORK_API_CALL.search(code):
        violations.append(Violation(
            check="html-js",
            location=f"{rel}:{lineno}",
            problem="inline <script> contains network/API call (fetch/XHR/WebSocket/sendBeacon)",
            remediation=f"Remove external/API network calls from inline <script> in {rel}.",
        ))
    if not code.strip():
        return violations
    with tempfile.NamedTemporaryFile("w", suffix=".js", encoding="utf-8", delete=False) as tmp:
        tmp.write(code)
        tmp_path = tmp.name
    try:
        proc = subprocess.run(["node", "--check", tmp_path], capture_output=True, text=True, timeout=5)
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout).strip().splitlines()[:3]
            violations.append(Violation(
                check="html-js",
                location=f"{rel}:{lineno}",
                problem=f"JS syntax error: {' | '.join(err)}",
                remediation=f"Fix JavaScript syntax inside <script> starting at {rel}:{lineno}.",
            ))
    except FileNotFoundError:
        violations.append(Violation(
            check="html-js",
            location=f"{rel}:{lineno}",
            problem="node binary not found on PATH for JS syntax check",
            remediation="Install Node.js so `node --check` can verify inline scripts.",
        ))
    finally:
        Path(tmp_path).unlink(missing_ok=True)
    return violations


def check_html_pages(root: Path, files: list[Path]) -> list[Violation]:
    """Validate required HTML files, tag balance, inline SVG XML, zero external calls, and JS syntax."""
    violations: list[Violation] = []
    for name in REQUIRED_HTML_FILES:
        if not (root / name).is_file():
            violations.append(Violation(
                check="html-js",
                location=name,
                problem="required static page is missing",
                remediation=f"Create sanitized {name} in the repository root.",
            ))
    for path in files:
        if path.suffix.lower() != ".html":
            continue
        rel = path.relative_to(root).as_posix()
        text = path.read_text(encoding="utf-8", errors="replace")
        inspector = _HtmlInspector()
        inspector.feed(text)
        inspector.close()
        for line, msg in inspector.tag_errors:
            violations.append(Violation("html-js", f"{rel}:{line}", msg, f"Balance HTML tags in {rel} near line {line}."))
        for tag, line in inspector.stack:
            violations.append(Violation("html-js", f"{rel}:{line}", f"unclosed <{tag}> tag", f"Add closing </{tag}> in {rel}."))
        for line, ref in inspector.external_refs:
            violations.append(Violation(
                check="html-js",
                location=f"{rel}:{line}",
                problem=f"forbidden external or API asset reference {ref}",
                remediation=f"Inline all CSS/JS/SVG assets in {rel} and remove external CDN or /api references.",
            ))
        for idx, match in enumerate(re.finditer(r"<svg\b[^>]*>.*?</svg>", text, re.DOTALL | re.IGNORECASE), 1):
            lineno = text.count("\n", 0, match.start()) + 1
            try:
                ET.fromstring(match.group(0))
            except ET.ParseError as e:
                violations.append(Violation(
                    check="html-js",
                    location=f"{rel}:{lineno} (svg #{idx})",
                    problem=f"invalid inline SVG XML: {e}",
                    remediation=f"Fix malformed XML/attributes or unescaped '&' in SVG #{idx} in {rel}.",
                ))
        for lineno, code in inspector.scripts:
            violations.extend(_check_js_syntax(rel, lineno, code))
    return violations


def run_checks(root: Path = ROOT) -> list[Violation]:
    """Run all static-site security, sanitization, and HTML/SVG/JS checks."""
    dirs, files = iter_repo_paths(root)
    return [
        *check_no_api_or_env(root, dirs, files),
        *check_secrets_and_leaks(root, files),
        *check_html_pages(root, files),
    ]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Verify static showcase site has zero secrets, APIs, or broken HTML/JS/SVG.")
    parser.add_argument("--root", type=Path, default=ROOT, help="Repository root to inspect")
    args = parser.parse_args(argv)

    started = time.monotonic()
    violations = run_checks(args.root.resolve())
    elapsed = time.monotonic() - started
    if violations:
        for v in violations:
            print(v.format(), file=sys.stderr)
        print(f"FAIL: {len(violations)} public-site violation(s) found in {elapsed:.2f}s", file=sys.stderr)
        return 1
    print(f"OK: all public-site checks passed in {elapsed:.2f}s")
    return 0


if __name__ == "__main__":
    sys.exit(main())
