#!/usr/bin/env python3
"""
Standard Pipeline Entrypoint (`run_standard_pipeline.py`) for Unseen Material Intake (T6).

Runs the full 4-stage Skill pipeline cleanly on ANY user/reviewer-supplied brief + blueprint + assets
folder without any showcase-specific code, saving:
  - <out-dir>/first_pass_output/<name>.pptx
  - <out-dir>/preview/ (slide_01..NN.png + contact_sheet.png + contact_sheet_400px.png)
  - <out-dir>/asset_analysis.yaml
  - <out-dir>/qa_report.md
"""

import argparse
import subprocess
import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
TOKENS_DEFAULT = SCRIPTS_DIR.parent / "resources" / "theme_tokens.yaml"
PY = sys.executable


def _run(cmd: list[str], step: str):
    proc = subprocess.run(cmd, capture_output=True, text=True)
    print(f"[{step}] exit={proc.returncode}")
    if proc.stdout.strip():
        print(proc.stdout.strip())
    if proc.returncode != 0:
        if proc.stderr.strip():
            print(proc.stderr.strip(), file=sys.stderr)
        raise SystemExit(proc.returncode)


def main() -> int:
    parser = argparse.ArgumentParser(description="Run the standard 4-stage PPT Masterpiece pipeline on any unseen input.")
    parser.add_argument("--brief", type=Path, required=True, help="Path to brief.yaml")
    parser.add_argument("--blueprint", type=Path, required=True, help="Path to deck_blueprint.yaml")
    parser.add_argument("--assets", type=Path, required=True, help="Path to input assets directory")
    parser.add_argument("--out-dir", type=Path, required=True, help="Output directory for first-pass deck, previews & QA")
    parser.add_argument("--name", type=str, default="first_pass_deck.pptx", help="Output PPTX filename")
    parser.add_argument("--tokens", type=Path, default=TOKENS_DEFAULT, help="Tokens YAML path")
    args = parser.parse_args()

    out_dir = args.out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    bg_dir = out_dir / "work_backgrounds"
    pptx_out = out_dir / "first_pass_output" / args.name

    _run([PY, str(SCRIPTS_DIR / "validate_brief.py"), str(args.brief)], "Gate1-Brief")
    _run([PY, str(SCRIPTS_DIR / "analyze_assets.py"), "--brief", str(args.brief), "--out", str(out_dir / "asset_analysis.yaml")], "Analyze-Assets")
    _run([PY, str(SCRIPTS_DIR / "validate_blueprint.py"), str(args.blueprint), "--brief", str(args.brief), "--tokens", str(args.tokens)], "Gate2-Blueprint")
    _run([PY, str(SCRIPTS_DIR / "generate_backgrounds.py"), "--tokens", str(args.tokens), "--blueprint", str(args.blueprint), "--out", str(bg_dir)], "Generate-Backgrounds")
    _run([PY, str(SCRIPTS_DIR / "build_deck.py"), "--blueprint", str(args.blueprint), "--tokens", str(args.tokens), "--assets", str(args.assets), "--brief", str(args.brief), "--out", str(pptx_out)], "Build-Deck")
    _run([PY, str(SCRIPTS_DIR / "qa_audit.py"), "--pptx", str(pptx_out), "--tokens", str(args.tokens), "--brief", str(args.brief), "--blueprint", str(args.blueprint), "--report", str(out_dir / "qa_report.md")], "GateA-QA")
    _run([PY, str(SCRIPTS_DIR / "render_slides.py"), "--pptx", str(pptx_out), "--out", str(out_dir / "preview"), "--backend", "pillow_preview", "--thumb-width", "400"], "Render-Previews")

    print(f"\n[OK] Standard first-pass run complete -> {pptx_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
