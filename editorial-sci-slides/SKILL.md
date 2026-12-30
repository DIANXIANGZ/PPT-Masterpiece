---
name: editorial-sci-slides
description: >-
  Dual-mode end-to-end pipeline for creating high-craft editable PPTX
  presentations via a 4-stage, 3-gate factory workflow (Brief -> Material
  Analysis & Blueprint -> Deterministic Build -> Multi-Gate QA). Supports Mode A
  (preset one-click editorial style) AND Mode B (custom mode: user-provided PPTX
  templates, local photos/figures/data, custom formatting rules, custom outlines,
  and acceptance criteria). Adapts slide composition to actual material content
  and audience task while preserving strict factual, template, and legibility
  guardrails.
---

# Editorial Scientific Slides Pipeline (`editorial-sci-slides`) — Dual-Mode

A 4-stage deterministic pipeline for producing crisp, publication-grade, **100% editable** PPTX presentations in **two modes**:

- **Mode A · `preset`（一键预设模式）**：Give a topic or raw materials without a template. Preserves built-in warm-sand / ice-blue / neutral paper options and default Chinese typography (**Heiti titles + Songti body** with explicit `<a:ea>` XML).
- **Mode B · `custom`（自定义契约模式）**：Supply any combination of a `.pptx` template, local photos/figures/data, custom palette/fonts/ratio, mandatory outline, verbatim phrases, and structured `acceptance_criteria`. Read [05_custom_mode_workflow.md](./references/05_custom_mode_workflow.md).

## Hard Constraints vs Visual Expression Choices

Always keep **hard engineering constraints** separate from **visual preferences**:

| Layer | Rules (Non-Negotiable vs Flexible) |
| :--- | :--- |
| **Hard Constraints** | 1. **Factual & Data Fidelity**: Every number, unit, and condition traces to `ground_truth_ledger` / raw data; never fabricate scene photos or alter evidence pixels.<br>2. **Template & Asset Protection**: Never cover template `protected_zones` (logos/headers) or crop declared `protected_regions` (e.g., scale bars, north arrows); keep originals read-only.<br>3. **Legibility & Editability**: All text, tables, and visual objects stay native editable PPTX shapes; never silently delete mandatory text or crush fonts below floor when conflicts arise.<br>4. **Clean Audience Canvas**: Internal reasoning, mode names, QA IDs, or build terminology stay in working files & notes — **never** print them on finished slides. |
| **Visual Expression Choices** | Chosen from **audience task (`F01`) + actual material (`F02`) + deck continuity (`F03`) + missing-asset fallback (`F04`)**: single full-bleed photo with negative-space title, multi-object evidence spread, whole + traceable native-crop detail views, consecutive same-axis comparison pages, data-only typographic/chart pages, or conclusion-led closing slides. |

## Unified Pipeline Overview

```text
[Stage 1: Brief] ──(Gate 1: validate_brief.py)──▶ [Step 0: inspect_template.py + analyze_assets.py]
                                                               │
[Deliverable PPTX] ◀──(Gate A+B+C QA)── [Stage 3: build_deck.py] ◀──(Gate 2: validate_blueprint.py)── [Stage 2: Blueprint]
```

**Precedence Rule (Custom Mode)**:
`User Explicit Requirements (Brief)` > `User .pptx Template Master/Theme` > `Skill Preset Defaults`.

---

## Stage 1: Authoring the Brief (`BRIEF`)

1. Read [01_brief_spec.md](./references/01_brief_spec.md) (and [05_custom_mode_workflow.md](./references/05_custom_mode_workflow.md) for Custom Mode).
2. Register verified facts, units, and conditions in `ground_truth_ledger`. In Custom Mode, register `user_assets` with optional provenance (`source`, `author`, `date`, `license`, `purpose`, `protected_regions`, `allow_detail_crop`).
3. Run Gate 1:
   ```bash
   python3 scripts/validate_brief.py <path/to/brief.yaml>
   ```
   Missing `mandatory` assets fail Gate 1 with exact asset IDs (keeping draft status instead of pretending completeness).

---

## Stage 2: Material Analysis, Task Extraction & Blueprinting (`F01`–`F04`)

1. Read [02_intake_and_blueprint.md](./references/02_intake_and_blueprint.md).
2. **Inspect Template & Analyze Real Material Content (Read-Only)**:
   ```bash
   python3 scripts/inspect_template.py \
     --brief <path/to/brief.yaml> \
     --base-tokens resources/theme_tokens.yaml \
     --out-profile <work_dir>/template_profile.yaml \
     --out-tokens <work_dir>/effective_tokens.yaml

   python3 scripts/analyze_assets.py \
     --brief <path/to/brief.yaml> \
     --out <work_dir>/asset_analysis.yaml
   ```
   `analyze_assets.py` reads true EXIF-transposed dimensions, aspect orientation (`landscape`/`portrait`/`square`), sharpness, and classifies regions into `protected_regions` (user-marked > auto), `safe_text_regions`, and `uncertain_regions` (low texture does NOT guarantee semantic emptiness; e.g., distant mountains, steam, or contact shadows must stay unobstructed). If detail resolution is insufficient, flags a concrete close-up photo request instead of inventing detail.
3. **Author `deck_blueprint.yaml`** following [blueprint_schema.yaml](./resources/blueprint_schema.yaml):
   - Define `slide_task` (`F01`) and `reading_order` per slide: what the audience must inspect, compare, trace, or decide first, second, and third. Changing `slide_task` (`contextualize_scene` vs `inspect_object`) on the same asset actively changes slide composition (whole silhouette vs whole-to-detail native `<a:srcRect>` inspection).
   - Never map "business" or "research" blindly to a single palette; derive emphasis from content across three domain standards: **Business & Product** (exact denominators, periods, reconciliation, whole-before-detail), **Scientific Evidence** (same-location `location_id` + `observation_date`, preserved scale bars, `multi_series_overlay` vs `small_multiples` without dropping outliers), and **Art & Curatorial** (protected semantic negative space, semantic Chinese line-breaks, narrow-screen adaptation).
   - For consecutive or same-page comparisons (`F03`), declare `comparison_group` locking `unit`, `denominator`, `axis_range`, and `frame_rect_cm`; record structured per-datum `data_check` (`category`/`period`, `series`, `value`, `numeric_value`, `unit`, `denominator`) and `data_reconciliation` so QA verifies every bar height, table cell, and weighted average independently (never letting title/notes hide a chart or table error).
   - For data-only or argument-only slides (`F04`), let clean tables, native charts, or structured typography carry the visual focus — never fabricate fake scene photos.
4. Run Gate 2:
   ```bash
   python3 scripts/validate_blueprint.py <path/to/deck_blueprint.yaml> \
     --brief <path/to/brief.yaml> \
     --tokens <effective_or_base_tokens.yaml> \
     [--template-profile <work_dir>/template_profile.yaml]
   ```

---

## Stage 3: Deterministic & Adaptive Compilation

Read [03_design_system_and_layouts.md](./references/03_design_system_and_layouts.md):

1. Generate backgrounds via `scripts/generate_backgrounds.py` (supports `cover_photo_scrim`, `photo_veil`, `gradient_warm_left`, `gradient_cool_left`, `paper_neutral`, `dark_neutral`).
2. Compile native editable PPTX via `scripts/build_deck.py`:
   - Preserves all legacy `L01`–`L13`, `primary_visual`, and `text_rows` behavior.
   - Dynamically adapts when a title lengthens or a landscape image is swapped for a portrait image (`F03`), keeping subjects, scale bars, and mandatory text intact (or explicitly logging a conflict if constraints cannot all be satisfied).
   - Writes atomically so a failed build never overwrites a previously valid `.pptx`.

---

## Stage 4: Evidence-Based QA & Visual Review

Read [04_qa_acceptance_protocol.md](./references/04_qa_acceptance_protocol.md):

1. **Gate A — Static, Lineage, Visibility & Data Audit**:
   ```bash
   python3 scripts/qa_audit.py \
     --pptx <work_dir>/output/deck.pptx \
     --blueprint <path/to/deck_blueprint.yaml> \
     --tokens <effective_or_base_tokens.yaml> \
     --report <work_dir>/qa/qa_report.md \
     [--brief <path/to/brief.yaml>] \
     [--template-profile <work_dir>/template_profile.yaml]
   ```
   Audits per-slide expected visuals, embedded media byte/pixel lineage, `<a:srcRect>` crop windows, hidden shapes/groups & nested group off-canvas transforms, expected/orphan captions, `protected_regions` crop AND foreground text-occlusion checks, per-datum `data_check` (chart category + bar-height encoding + table row/column + denominator guard), `data_reconciliation`, cross-time `location_id`/`observation_date`, and per-criterion `AC1..ACn`.
2. **Gate B — Two-Round Visual Render Inspection**:
   ```bash
   python3 scripts/render_slides.py \
     --pptx <work_dir>/output/deck.pptx \
     --out <work_dir>/qa/renders \
     --thumb-width 400
   ```
   Review 400px thumbnails (`contact_sheet_400px.png`) first for deck rhythm and hierarchy, then inspect full-size slides. Simplified `pillow_preview` never substitutes for real PowerPoint / LibreOffice visual sign-off; visual review stays `PENDING` until human confirmation.

---

## Example Prompts

- **Preset Mode (Topic / Data)**:
  > “根据这组 25 °C 与 45 °C 循环测试数据做一份 6 页组会汇报：对比两次测量结果，保留原始单位与测试条件差异，缺照片的异常分析页直接用数据和表格讲清楚。”
- **Custom Mode (Template + Local Assets)**:
  > “使用我附带的 `.pptx` 模板和现场照片做 8 页汇报：先用整张照片说明设备整体结构，再放大说明密封接口，如原图清晰度不足请直接标注需要补充近照。”

## Python Environment Note

Requires Python 3.10+ with `python-pptx`, `Pillow`, and `PyYAML` (see `requirements.txt`).
