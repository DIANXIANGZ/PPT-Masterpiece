# PPT Masterpiece (`editorial-sci-slides`)

**v1.1.0** · Dual-Mode Editable PPTX Pipeline Skill for Academic, Course & Technical Presentations (Evidence-Based QA + Safe Atomic Installer)

[简体中文](./README.md) | [English](./README_EN.md) | [Privacy & License Notes](./docs/PRIVACY_AND_LICENSE_NOTES.md) | [v1.1.0 Release Notes](./releases/v1.1.0/RELEASE_NOTES_v1.1.0.md)

> **About**: A 4-stage PPTX production skill (`Brief -> Intake & Blueprint -> Deterministic Build -> Evidence-Based QA`) supporting both one-click preset styling and custom user templates/assets, outputting native editable slides and speaker notes.

---

[Download v1.1.0](https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/PPT-Masterpiece-v1.1.0.zip)

## 1. Showcase Examples (Inspect Results Before Choosing a Mode)

All four complete decks below were built end-to-end through the `editorial-sci-slides` pipeline (cover, outline, core content, figures, takeaways, sources, and speaker notes; all titles & body text remain native editable textboxes):

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/previews/01_battery_preview.png" alt="Battery Materials Research Preview" width="100%" />
      <br />
      <strong>1. Lithium-Ion Battery Materials Progress</strong> (Preset Mode · 12 slides)<br />
      File: <code>Battery_Materials_Research_12p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Battery_Materials_Research_12p.pptx">Download PPTX</a> · <a href="./examples/01_battery_materials/qa_report.md">QA Report</a><br />
      <sub>Highlights: Horizontal comparison table with explicit units, 0.1C test conditions & sources; avoids cross-condition ranking.</sub>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/previews/02_glacier_preview.png" alt="Glacier Melt & Climate Change Preview" width="100%" />
      <br />
      <strong>2. Glacier Melt &amp; Global Climate Change</strong> (Preset Mode · 8 slides)<br />
      File: <code>Glacier_Melt_Climate_8p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Glacier_Melt_Climate_8p.pptx">Download PPTX</a> · <a href="./examples/02_glacier_climate/qa_report.md">QA Report</a><br />
      <sub>Highlights: Full-bleed glacier cover + mass-balance uncertainty band; clearly separates schematics from published observations.</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/previews/03_lotus_preview.png" alt="Lotus Bionics Custom Template Preview" width="100%" />
      <br />
      <strong>3. Biomimetic Materials &amp; Lotus Effect</strong> (Custom Template Mode · 8 slides)<br />
      File: <code>Lotus_Bionics_Custom_8p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/Lotus_Bionics_Custom_8p.pptx">Download PPTX</a> · <a href="./examples/03_lotus_bionics_custom/qa_report.md">QA Report</a><br />
      <sub>Highlights: Real custom institutional template inheritance, protected emblem/footer clearance, and zero-distortion figure placement.</sub>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/previews/04_ai_trends_preview.png" alt="AI Industry Trends Preview" width="100%" />
      <br />
      <strong>4. AI Industry Trends (2021–2026)</strong> (Preset Mode · 10 slides)<br />
      File: <code>AI_Industry_Trends_10p.pptx</code> · <a href="https://github.com/DIANXIANGZ/PPT-Masterpiece/releases/download/v1.1.0/AI_Industry_Trends_10p.pptx">Download PPTX</a> · <a href="./examples/04_ai_industry_trends/qa_report.md">QA Report</a><br />
      <sub>Highlights: Defines statistical scope up front and visually separates reported historical surveys from 2026E* forecasts.</sub>
    </td>
  </tr>
</table>

<details>
<summary><strong>More Examples &amp; Legacy Downloads</strong></summary>

- Built-in minimal sanitized sample: [`editorial-sci-slides/examples/sample_ethanol_brief_to_blueprint.yaml`](./editorial-sci-slides/examples/sample_ethanol_brief_to_blueprint.yaml)
- Historical `v1.0.0` ethanol/Saturn sample assets remain preserved on the GitHub `v1.0.0` release page without overwriting old attachments.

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
