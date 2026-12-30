#!/usr/bin/env python3
"""
Clean-environment helpers for showcase builders and acceptance test suites (D03 / T1 / 必修 2).
Zero personal absolute paths; supports explicit `--assets-dir`, `--baseline-dir`, and `--release-dir`
CLI overrides, auto-extraction of the immutable v1.1.0 release archive, and standalone SHA256SUMS checks.
"""

import hashlib
import re
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_FIXTURES_DIR = REPO_ROOT / "tests" / "fixtures" / "assets"
DEFAULT_RELEASE_DIR = REPO_ROOT / "releases" / "v1.1.0"

PERSONAL_PATH_PATTERNS = [
    re.compile(r"/Users/[A-Za-z0-9._-]+/"),
    re.compile(r"/home/[A-Za-z0-9._-]+/"),
    re.compile(r"[A-Za-z]:\\Users\\[A-Za-z0-9._-]+\\"),
    re.compile(r"\.gemini/antigravity/brain/"),
]


def resolve_fixtures_dir(explicit: Path | None = None) -> Path:
    d = Path(explicit).resolve() if explicit else DEFAULT_FIXTURES_DIR
    if not d.exists():
        raise FileNotFoundError(
            f"Fixture assets directory not found: {d}. Pass --assets-dir or populate tests/fixtures/assets/."
        )
    return d


def resolve_release_dir(explicit: Path | None = None) -> Path:
    d = Path(explicit).resolve() if explicit else DEFAULT_RELEASE_DIR
    return d


def verify_release_manifest(release_dir: Path) -> tuple[bool, list[str], dict[str, str]]:
    """
    Verify all files listed in `<release_dir>/SHA256SUMS.txt` independently of Git tracking state.
    Returns `(ok, errors, verified_hashes)`.
    """
    errors: list[str] = []
    verified: dict[str, str] = {}
    manifest = release_dir / "SHA256SUMS.txt"
    if not release_dir.exists():
        return False, [f"Release directory not found: {release_dir}"], verified
    if not manifest.exists():
        return False, [f"SHA256SUMS.txt not found in {release_dir}"], verified

    entries = []
    for raw_line in manifest.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m = re.match(r"^([0-9a-fA-F]{64})\s+\*?(.+)$", line)
        if not m:
            errors.append(f"Malformed SHA256SUMS line: {line}")
            continue
        entries.append((m.group(1).lower(), m.group(2).strip()))

    if not entries:
        return False, ["SHA256SUMS.txt contains no valid entries."], verified

    for exp_sha, fname in entries:
        fpath = release_dir / fname
        if not fpath.exists() or not fpath.is_file():
            errors.append(f"Missing release asset: {fname}")
            continue
        act_sha = hashlib.sha256(fpath.read_bytes()).hexdigest().lower()
        if act_sha != exp_sha:
            errors.append(f"SHA-256 mismatch for {fname}: expected {exp_sha[:16]}..., got {act_sha[:16]}...")
        else:
            verified[fname] = act_sha

    return len(errors) == 0, errors, verified


def resolve_v110_baseline(explicit: Path | None, temp_parent: Path, release_dir: Path | None = None) -> Path:
    """Return path to `editorial-sci-slides/` of the v1.1.0 baseline."""
    if explicit:
        p = Path(explicit).resolve()
        if (p / "scripts" / "build_deck.py").exists():
            return p
        if (p / "editorial-sci-slides" / "scripts" / "build_deck.py").exists():
            return p / "editorial-sci-slides"
        if p.is_file() and p.suffix.lower() == ".zip":
            return _extract_baseline_zip(p, temp_parent)
        raise FileNotFoundError(f"Invalid --baseline-dir (missing scripts/build_deck.py or .zip): {p}")

    rdir = resolve_release_dir(release_dir)
    zip_path = rdir / "PPT-Masterpiece-v1.1.0.zip"
    if not zip_path.exists():
        raise FileNotFoundError(
            f"Baseline release archive not found: {zip_path}. Pass --baseline-dir or --release-dir explicitly."
        )
    return _extract_baseline_zip(zip_path, temp_parent)


def _extract_baseline_zip(zip_path: Path, temp_parent: Path) -> Path:
    extract_dir = temp_parent / "v110_baseline_extracted"
    extract_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path, "r") as zf:
        zf.extractall(extract_dir)
    for cand in (extract_dir / "editorial-sci-slides", extract_dir):
        if (cand / "scripts" / "build_deck.py").exists():
            return cand
    for sub in sorted(extract_dir.iterdir()):
        if sub.is_dir():
            if (sub / "scripts" / "build_deck.py").exists():
                return sub
            if (sub / "editorial-sci-slides" / "scripts" / "build_deck.py").exists():
                return sub / "editorial-sci-slides"
    raise FileNotFoundError(f"Could not locate editorial-sci-slides/ inside {zip_path}")


def scan_for_personal_paths(repo_root: Path = REPO_ROOT) -> list[tuple[str, int, str]]:
    """Scan active project source, docs, examples, and tests for leaked personal absolute paths."""
    hits: list[tuple[str, int, str]] = []
    scan_roots = [
        repo_root / "editorial-sci-slides",
        repo_root / "examples",
        repo_root / "tests",
        repo_root / "docs",
    ]
    exts = {".py", ".yaml", ".yml", ".md", ".sh", ".json"}
    for root in scan_roots:
        if not root.exists():
            continue
        for p in sorted(root.rglob("*")):
            if not p.is_file() or p.suffix.lower() not in exts:
                continue
            if "__pycache__" in p.parts:
                continue
            rel = str(p.relative_to(repo_root))
            if rel == "tests/test_env_utils.py":
                continue
            if rel.startswith(("examples/01_", "examples/02_", "examples/03_", "examples/04_")) and p.name == "qa_report.md":
                continue
            try:
                text = p.read_text(encoding="utf-8", errors="ignore")
            except Exception:
                continue
            for lineno, line in enumerate(text.splitlines(), 1):
                for pat in PERSONAL_PATH_PATTERNS:
                    m = pat.search(line)
                    if m:
                        hits.append((rel, lineno, m.group(0)))
                        break
    return hits
