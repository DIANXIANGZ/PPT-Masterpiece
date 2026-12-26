---
name: editorial-sci-slides
description: >-
  Dual-mode end-to-end pipeline for creating high-craft editable PPTX
  presentations via a 4-stage, 3-gate factory workflow (Brief -> Intake &
  Blueprint -> Deterministic Build -> Multi-Gate QA). Supports Mode A (preset
  one-click editorial scientific style) AND Mode B (custom mode: user-provided
  PPTX templates, local images/charts/assets, custom formatting rules, custom
  outlines, and custom acceptance criteria). Use whenever the user asks to write
  a PPT brief, fill or adapt a custom PPTX template, build a deck from custom
  requirements/materials, or audit a finished deck against requirements.
---

# Editorial Scientific Slides Pipeline (`editorial-sci-slides`) — Dual-Mode

A 4-stage deterministic factory pipeline for producing crisp, publication-grade,
100% editable PPTX presentations in **two modes**:

- **Mode A · `preset`（一键式标杆模式）**：Built-in editorial scientific design
  system (Deep Navy `#133447` / Terracotta `#D96528` / Steel `#5F93AE` +
  warm-sand-to-ice-blue gradient + `L01`–`L13` archetypes).
- **Mode B · `custom`（自定义契约模式）**：User supplies any combination of a
  `.pptx` template, local figures/photos/logos, custom formatting rules (colors,
  fonts, aspect ratio, density), custom required outline/verbatim phrasing, and
  explicit acceptance criteria (`AC1..ACn`). Read [05_custom_mode_workflow.md](./references/05_custom_mode_workflow.md).

## Unified Pipeline Overview (4 Stages, 3+ Quality Gates)

```text
                       [Mode B only: Step 0 inspect_template.py]
                          (User .pptx -> template_profile.yaml
                                      + effective_tokens.yaml)
                                         │
[Stage 1: Brief] ──(Gate 1: validate_brief.py)──▶ [Stage 2: Blueprint]
                                                          │
                                              (Gate 2: validate_blueprint.py)
                                                          ▼
[Deliverable PPTX] ◀──(Gate 3: QA A+B+C)── [Stage 3: Deterministic Build]
```

**Iron Rules**:
1. Never jump straight from a prompt to slide generation, and never deliver a
   `.pptx` without passing Gates A, B, and C.
2. In **Custom Mode**, precedence is strictly:
   `User Explicit Requirements (Brief)` > `User .pptx Template Master/Theme` > `Skill Preset Defaults`.

---

## Mode Selection (Choose First)

- Choose **`preset`** when the user gives a topic/materials without a `.pptx`
  template or custom brand/formatting spec.
- Choose **`custom`** when the user provides **any** of:
  1. A `.pptx` template file to inherit;
  2. Local figures/charts/logos with mandatory placement rules;
  3. Custom colors, fonts, canvas ratio (e.g., 4:3), or density limits;
  4. Mandatory chapter outline, verbatim phrases, or custom acceptance criteria.

---

## Stage 1: Authoring the PPT Development Brief (`BRIEF`)

1. Read [01_brief_spec.md](./references/01_brief_spec.md). For Custom Mode also
   read [05_custom_mode_workflow.md](./references/05_custom_mode_workflow.md).
2. Use the matching template:
   - Preset Mode: [brief_template.yaml](./resources/brief_template.yaml) or
     [brief_template.md](./resources/brief_template.md)
   - Custom Mode: [brief_template_custom.yaml](./resources/brief_template_custom.yaml)
     or [brief_template_custom.md](./resources/brief_template_custom.md)
3. Register all facts/data in `ground_truth_ledger` with epistemic tags
   (`VERIFIED_DATA`, `LITERATURE_CITED`, `CONCEPTUAL_MODEL`, `HYPOTHESIS_UNVERIFIED`).
   In Custom Mode, also complete `template_spec`, `user_assets`,
   `format_requirements`, `content_requirements`, and `acceptance_criteria`.
4. Run Gate 1:
   ```bash
   python3 scripts/validate_brief.py <path/to/brief.yaml>
   ```

---

## Stage 2: Intake, Template Profiling & Blueprinting

1. Read [02_intake_and_blueprint.md](./references/02_intake_and_blueprint.md)
   (and [05_custom_mode_workflow.md](./references/05_custom_mode_workflow.md) for Custom Mode).
2. **Custom Mode Step 0 — Inspect Template & Merge Effective Tokens**:
   ```bash
   python3 scripts/inspect_template.py \
     --brief <path/to/brief.yaml> \
     --base-tokens resources/theme_tokens.yaml \
     --out-profile <work_dir>/template_profile.yaml \
     --out-tokens <work_dir>/effective_tokens.yaml
   ```
   Extracts canvas size, slide layouts, placeholder coordinates, master/layout
   `protected_zones` (logos/headers/footers that must never be overlapped),
   theme colors, and fonts; verifies all `user_assets` paths/dimensions; merges
   a project-specific `effective_tokens.yaml`.
3. **Conflict Arbitration & Blueprinting**:
   - Resolve any conflicts using `User Brief > User Template > Preset Defaults`.
     If user requirements contradict each other (or a `mandatory` asset is
     missing), pause and ask concise clarifying questions.
   - Emit `deck_blueprint.yaml` following [blueprint_schema.yaml](./resources/blueprint_schema.yaml):
     map every `mandatory` user asset, cover every `mandatory_outline` section,
     preserve every `verbatim_phrase`, assign `template_layout_index` (if using
     a template), and offload full narration to `speaker_notes`.
4. Run Gate 2:
   ```bash
   python3 scripts/validate_blueprint.py <path/to/deck_blueprint.yaml> \
     --brief <path/to/brief.yaml> \
     --tokens <effective_or_base_tokens.yaml> \
     [--template-profile <work_dir>/template_profile.yaml]
   ```

---

## Stage 3: Deterministic Production

Read [03_design_system_and_layouts.md](./references/03_design_system_and_layouts.md).

- **Preset Mode**:
  1. Generate backgrounds via `scripts/generate_backgrounds.py`.
  2. Produce custom vector/high-DPI figures if needed.
  3. Compile editable PPTX via `scripts/build_deck.py --tokens resources/theme_tokens.yaml ...`.
- **Custom Mode**:
  1. If `template_pptx` is provided, `build_deck.py` opens the user's `.pptx`
     directly (preserving all Slide Masters, Layouts, Logos, Themes, and
     Headers), strips template sample slides, instantiates each slide from its
     mapped `template_layout_index`, avoids `protected_zones`, and places
     `preserve_full` user figures with strict zero-distortion aspect fidelity.
  2. If no `.pptx` template is provided (custom-spec-from-scratch), generate
     custom backgrounds using `effective_tokens.yaml` and compile with custom
     colors, fonts, and canvas ratio.
  3. Run:
     ```bash
     python3 scripts/build_deck.py \
       --blueprint <path/to/deck_blueprint.yaml> \
       --tokens <work_dir>/effective_tokens.yaml \
       --assets <work_dir>/assets \
       --out <work_dir>/output/deck.pptx \
       [--brief <path/to/brief.yaml>] \
       [--template-profile <work_dir>/template_profile.yaml]
     ```

---

## Stage 4: Multi-Gate QA & Acceptance Sign-Off

Read [04_qa_acceptance_protocol.md](./references/04_qa_acceptance_protocol.md):

1. **Gate A — Dynamic Automated Static Audit**:
   ```bash
   python3 scripts/qa_audit.py \
     --pptx <work_dir>/output/deck.pptx \
     --blueprint <path/to/deck_blueprint.yaml> \
     --tokens <effective_or_base_tokens.yaml> \
     --report <work_dir>/qa/qa_report.md \
     [--brief <path/to/brief.yaml>] \
     [--template-profile <work_dir>/template_profile.yaml]
   ```
   In Custom Mode, audits dynamically against `effective_tokens.yaml`, plus
   checks: protected-zone (logo/header) non-collision (`P0`), 100% mandatory
   user asset presence & zero aspect-ratio distortion (`P0`), verbatim phrase
   retention (`P0`), custom font compliance (`P1`), and generates the
   **Acceptance Criteria Traceability Matrix (`AC1..ACn`)**.
2. **Gate B — Visual Render Inspection**:
   ```bash
   python3 scripts/render_slides.py \
     --pptx <work_dir>/output/deck.pptx \
     --out <work_dir>/qa/renders
   ```
   Inspect `contact_sheet.png` and complex slides visually (confirming template
   logos/headers are unobstructed and user figures are crisp and uncropped).
3. **Gate C — Brief & Custom Acceptance Sign-Off**:
   Verify every `AC1..ACn`, number, epistemic disclaimer, and red-line rule.
   Repair any `P0`/`P1` and re-run Gates A + B (max 3 iterations). Sign off only
   when `P0 = 0`, `P1 = 0`, and all `AC` items are `PASS`.

---

## Python Environment Note

Scripts require Python 3.10+ with `python-pptx`, `Pillow`, and `PyYAML`.
