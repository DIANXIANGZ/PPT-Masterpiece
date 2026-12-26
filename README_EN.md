# PPT Masterpiece (`editorial-sci-slides`)

**v1.1.0** · Dual-Mode Editable PPTX Pipeline Skill for Academic, Course & Technical Presentations (Evidence-Based QA + Safe Atomic Installer)

[简体中文](./README.md) | [English](./README_EN.md) | [Privacy & License Notes](./docs/PRIVACY_AND_LICENSE_NOTES.md) | [v1.1.0 Release Notes](./releases/v1.1.0/RELEASE_NOTES_v1.1.0.md)

> **About**: A 4-stage PPTX production skill (`Brief -> Intake & Blueprint -> Deterministic Build -> Evidence-Based QA`) supporting both one-click preset styling and custom user templates/assets, outputting native editable slides and speaker notes.

---

[Download v1.1.0](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/PPT-Masterpiece-v1.1.0.zip)

## Slide gallery

<table>
<tr>
<td width="50%" align="center"><img src="docs/example-1.png" width="100%" alt="Glacier boundaries"/><br/><strong>Glacier boundaries</strong> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Glacier.pptx">Download PPTX</a> · 2 slides</td>
<td width="50%" align="center"><img src="docs/example-2.png" width="100%" alt="The lotus effect"/><br/><strong>The lotus effect</strong> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Lotus.pptx">Download PPTX</a> · 2 slides</td>
</tr>
<tr>
<td width="50%" align="center"><img src="docs/slide-3.png" width="100%" alt="Ethanol distillation"/><br/><strong>Ethanol distillation</strong> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Ethanol.pptx">Download PPTX</a> · 6 slides</td>
<td width="50%" align="center"><img src="docs/saturn.png" width="100%" alt="Saturn’s rings"/><br/><strong>Saturn’s rings</strong> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.0.0/Saturn.pptx">Download PPTX</a> · 2 slides</td>
</tr>
</table>

The glacier, lotus and Saturn backgrounds are AI-generated. Click any image to enlarge.

<details>
<summary><strong>Explore four full decks and QA reports · v1.1.0 · 38 slides</strong></summary>

| Topic | Slides | Preview | Download | QA |
| --- | :---: | :---: | :---: | :---: |
| Battery materials | 12 | [Preview](./examples/previews/01_battery_preview.png) | [PPTX](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Battery_Materials_Research_12p.pptx) | [Report](./examples/01_battery_materials/qa_report.md) |
| Glacier melt and climate change | 8 | [Preview](./examples/previews/02_glacier_preview.png) | [PPTX](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Glacier_Melt_Climate_8p.pptx) | [Report](./examples/02_glacier_climate/qa_report.md) |
| Lotus-inspired materials | 8 | [Preview](./examples/previews/03_lotus_preview.png) | [PPTX](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Lotus_Bionics_Custom_8p.pptx) | [Report](./examples/03_lotus_bionics_custom/qa_report.md) |
| AI industry trends | 10 | [Preview](./examples/previews/04_ai_trends_preview.png) | [PPTX](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/AI_Industry_Trends_10p.pptx) | [Report](./examples/04_ai_industry_trends/qa_report.md) |

[View the ethanol brief and outline](./editorial-sci-slides/examples/sample_ethanol_brief_to_blueprint.yaml)

</details>

---

## 2. Core Capabilities & Mode Comparison

| Aspect | Mode A · Preset (`preset`) | Mode B · Custom (`custom`) |
| :--- | :--- | :--- |
| **Best For** | Starting from a topic/paper without a template | Bringing your own `.pptx` template, local figures, brand rules, or strict outline |
| **Typography & Styling** | Built-in editorial warm-sand-to-ice-blue system; Chinese Heiti titles + Songti body (`<a:ea>` explicitly set) | Strict precedence: **User Brief > Template Master > Preset Defaults** |
| **Assets & Protection** | Clean built-in charts + 13 archetypes (`L01`–`L13`) | `inspect_template.py` detects protected logo/header zones + `preserve_full` aspect fidelity |
| **QA Acceptance (v1.1.0)** | 8 static XML checks + visual inspection | Independent per-criterion evidence (`slide_count`, `verbatim`, `outline_order`, `required_assets`); unknown/legacy/manual items stay `PENDING` |

---

## 3. Safe Installation, Upgrade & Dependencies

```bash
# First install into Antigravity global skills (~/.gemini/config/skills/editorial-sci-slides)
bash install.sh --target antigravity-global

# Workspace install (handles paths with spaces safely)
bash install.sh --target workspace --dir "/path/to/your project"

# Safe upgrade of an existing directory (creates timestamped backup; rolls back on error)
bash install.sh --target antigravity-global --upgrade

# Install Python runtime dependencies (verified on Python 3.12)
cd editorial-sci-slides
python3 -m pip install -r requirements.txt
```

- Recommended rendering backends for Gate B visual QA: `LibreOffice` (`soffice`) + `PyMuPDF` (or `pdftoppm`), or macOS `Keynote`. Built-in `pillow_preview` is a simplified layout preview only and does **not** replace real PowerPoint playback verification.

---

## 4. First-Use Prompt Example

After installing and starting a new agent session, try:

> "请根据这篇论文做一份 8 分钟的中文组会汇报。先给出逐页大纲，图表保留原始单位和出处，材料中没有的数据请标注待补充。"

*(English equivalent: "Create an 8-minute Chinese group-meeting deck from this paper. Propose a slide-by-slide outline first, preserve original units and sources on all figures, and mark any missing data as TBD.")*

---

## 5. FAQ & License

- **Why are some acceptance criteria marked `PENDING`?** In v1.1.0, unknown check names, legacy free-text rules without a structured `check:` field, and `visual`/`manual` criteria never auto-pass; they remain `PENDING` with an explanation until human verification.
- **Privacy & Licensing**: See [docs/PRIVACY_AND_LICENSE_NOTES.md](./docs/PRIVACY_AND_LICENSE_NOTES.md) for scrubbed PII verification, historical Git commit notices, and asset provenance. Repository license is set by the repository owner in `LICENSE`.
