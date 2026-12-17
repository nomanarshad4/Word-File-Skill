---
name: lab-assignment
description: >
  End-to-end workflow and formatting standard for university computer science lab assignments,
  Microsoft Word (.docx) reports, code/output/diagram screenshot cards, and editorial PowerPoint
  (.pptx) decks. Enforces clean source code, universal pure-black Times New Roman Word layouts,
  zero-dash/zero-border validation, and automated verification.
license: MIT
---

# Word-File-Skill (`lab-assignment`)

A single, clear standard for building reproducible university lab reports (`.docx`), crisp code and output cards (`.png`), and editorial presentations (`.pptx`) across **all CS subjects** (DSA / C++, COAL / 8086 Assembly, Web Technologies / HTML / CSS / Bootstrap / JS / PHP, and more).

---

## 1. End-to-End 5-Step Workflow

Every lab assignment follows five clean steps:

1. **Organize the Weekly Folder**: Create `week_<N>/` with four folders (`code/`, `screenshots/`, `documents/`, `scripts/`).
2. **Write & Verify Clean Source Code**: Implement all tasks inside `code/` with **zero comments** and **zero ASCII banners**. Compile/run and confirm real outputs before rendering cards.
3. **Render High-Resolution Cards**: Use the PowerShell GDI+ renderers in `tools/` to generate VS Code code cards, terminal cards, tree/heap diagrams, EMU8086 cards, or browser preview cards inside `screenshots/`.
4. **Build & Package the Word Document**: Use `tools/docx-builder.js` to assemble a self-contained OpenXML folder, then zip it safely with `tools/pack-docx.ps1` into **one combined `.docx`** inside `documents/`.
5. **Run Automated Verification**: Run `tools/verify-docx.ps1` and confirm every check passes (0 dashes, 0 borders, 0 headers/footers, pure black Times New Roman, exact media count).

---

## 2. Weekly Assignment Folder Layout

Keep every lab folder cleanly separated by role:

```text
week_<N>/
├── code/          # Pure, comment-free source files (.cpp, .asm, .html, .php) — no compiled binaries
├── screenshots/   # Rendered PNG code, terminal, browser, EMU8086, and tree/heap cards
├── documents/     # Final combined .docx (and optional PDF) + university logo.jpeg
└── scripts/       # Small lab-specific runner scripts calling ../../tools/*
```

---

## 3. Universal Word Document Layout Standard

Unless the user explicitly overrides a rule (for example, requesting zero underlines), **all subjects** follow this single layout standard implemented in [`tools/docx-builder.js`](./tools/docx-builder.js).

### 3.1 Page Setup & Deliverable Structure
- **Single Combined File**: Produce one combined `.docx` containing:
  1. **Page 1 — Cover Page** (zero-table centered design)
  2. **Part I — `LAB REPORT`** (`1. Objectives`, `2. Theory` with subsections + borderless Summary Table, `3. Conclusion`)
  3. **Part II — `LAB TASKS`** (Class Tasks and Home Tasks, each with `Task Objective`, `Step by Step Solution`, `Code`, `Output`, plus optional diagrams/observations)
- **Page Geometry**: US Letter (`8.5 × 11.0 in`), uniform `0.75 in` margins, single line spacing (`w:line="240"`).
- **Font & Color**: **Times New Roman** and **Pure Black (`#000000`)** on every single run. Never mix fonts or use colored headings.

### 3.2 Cover Page Standard (No Tables)
1. **ALL CAPS Underlined Headers** (`18pt`, Bold, Underlined, Centered):
   - University name (e.g., `NASTP INSTITUTE OF INFORMATION TECHNOLOGY`)
   - Degree title (e.g., `BS COMPUTER SCIENCE`)
2. **University Logo**: Centered emblem (`assets/logo.jpeg`) sized `2.75 × 2.75 in`.
3. **Metadata Lines** (`18pt`, Centered — label words are **Bold + Underlined**, `: ` is **Bold**, value is **Regular**):
   - `Submitted To: <Instructor Name>`
   - `Submitted By: <Student Name>`
   - Single multiline block (`<w:br/>`): `Roll No`, `Subject`, `Date` (slash format `DD/MM/YYYY`, never dashes).
4. **Hard Page Break** immediately after the metadata block.

### 3.3 Typography & Underline Hierarchy

| Document Element | Size | Weight | Underline | Alignment | Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Cover Headers (ALL CAPS)** | `18pt` | Bold | Yes | Center | Institute & degree |
| **Part Banners (`LAB REPORT`, `LAB TASKS`)** | `18pt` | Bold | Yes | Center | Add 1 spacer line after `LAB TASKS` |
| **Main Headings** (`1. Objectives`, `Class Task 1: ...`) | `16pt` | Bold | Yes | Left | `keepNext = true` |
| **Task Subheadings** (`Task Objective`, `Step by Step Solution`, `Code`, `Output`) | `14pt` | Bold | Yes | Left | Add 1 spacer line before `Code` |
| **Theory Subheadings** (`2.1 ...`, `2.7 Summary Table`) | `12pt` | Bold | Yes | Left | Keeps Theory compact and clean |
| **Objectives List Labels** | `12pt` | Bold label / Reg text | Label only | Justified | Number and `: ` not underlined |
| **Task Step Labels & Q&A Labels** | `12pt` | Bold label / Reg text | No | Justified | Plain bold label |
| **Summary Table Headers** | `12pt` | Bold | Yes | Center | Borderless (`val="none"`), `#F4F6F9` fill |
| **Body Paragraphs & Table Cells** | `12pt` | Regular | No | Justified / Left | Single spacing (`line="240"`) |

### 3.4 Five Mandatory Breathing-Room Spacers
Insert one blank spacer line (`doc.addSpacer()`) at these exact boundaries:
1. Before **`2. Theory`** (after the last Objective)
2. Between the **Summary Table heading** and the table itself
3. Before **`3. Conclusion`** (after the Summary Table)
4. Between **`LAB TASKS`** banner and the first task heading
5. Before **`Code`** in every task (after the last step)

### 3.5 Image Proportions & No-Caption Rule
- **Never add `Figure X.X` captions** under screenshots. The `Code` and `Output` headings speak for themselves.
- **Short tasks (≤ 30 lines)**: Scale Code card `~5.1–5.5 in` wide and Output card `~4.7–5.4 in` wide so the whole task fits on **1 page**.
- **Longer tasks (35–55 lines)**: Fit Objective + Steps + Code on Page 1 and Output on Page 2.
- **Very long tasks (> 55 lines)**: Split code at function boundaries into uniform cards (`17–35 lines` each) with continuous line numbers so Consolas text stays large and crisp.

---

## 4. Strict Quality, Voice & Hygiene Rules

### 4.1 Always-Enforced Negative Constraints
- **Zero Dashes**: Never put `-`, `–`, `—`, or `−` inside any Word text node (`<w:t>`). Replace common phrases cleanly:
  - `step-by-step` → `step by step` | `if-else` → `if else` | `built-in` → `built in`
  - `in-order` / `pre-order` / `post-order` → `in order` / `pre order` / `post order`
  - `min-heap` / `max-heap` / `in-place` / `bottom-up` → `min heap` / `max heap` / `in place` / `bottom up`
  - `n - 1` / `-1` → `n minus 1` / `minus 1` | `->` → `to` | `15-12-2026` → `15/12/2026`
  - Never use `-` as a bullet point; use numbered lists (`1.`, `2.`, `3.`).
- **Zero Borders**: Omit `<w:pgBorders>` and `<w:pBdr>`, and set all six `<w:tblBorders>` edges to `w:val="none"`.
- **Zero Headers & Footers**: Omit `<w:headerReference>` and `<w:footerReference>`.
- **Optional Strict Modes**:
  - *Zero-Comma Mode*: Pass `{ checkCommas: true }` to `docx-builder.js` and `-CheckZeroCommas` to `verify-docx.ps1`.
  - *Zero-Underline Mode*: Pass `{ underlineHeadings: false }` to `createDocumentBuilder()` and `-CheckZeroUnderlines` to `verify-docx.ps1`.

### 4.2 Writing Voice, Source Code Hygiene & Academic Integrity
- **Simple Student Voice (8th-Grade Plain English)**: Write clear, natural, everyday English using relatable analogies (boxes for variables, cafeteria trays for stacks, school lockers for arrays). Avoid robotic buzzwords and heavy jargon.
- **Comment-Free Source Code**: Strip all `//`, `/* ... */`, and `#` comments and remove all decorative ASCII dividers (`===`, `---`, `***`) from submitted code and printed outputs.
- **100% Original Work**: When adapting a reference or manual, always choose unique variable names, labels, test numbers, and messages, rewrite every explanation from scratch, and regenerate every screenshot from your own compiled/executed code.

---

## 5. Screenshot & Diagram Card Standards

All renderers use native Windows GDI+ (`System.Drawing`) with zero browser/Chromium dependencies:

- **VS Code Code Cards** (`tools/render-code-cards.ps1` → `New-VSCodeEditorCard`, `Split-FileIntoCodeCards`):
  - `880px` wide, `Consolas 10.5pt`, line-number gutter, active language tab (`C++`, `<>`, `PHP`, `JS`), and status bar.
  - Themes: **One Dark Pro** (default for C++/DSA) and **Dark+** (default for HTML/PHP/JS).
  - Keep code lines **≤ 95 characters** to prevent right-edge clipping.
- **PowerShell Terminal Cards** (`tools/render-code-cards.ps1` → `New-TerminalOutputCard`):
  - `880px` wide VS Code integrated terminal (`PROBLEMS | OUTPUT | DEBUG CONSOLE | TERMINAL | PORTS`), highlighted metrics, warning tint, and trailing block cursor.
- **Binary Tree, AVL & Heap Diagrams** (`tools/render-code-cards.ps1` → `New-TreeDiagramCard`):
  - Clean white anti-aliased canvas with circular nodes, highlighted paths, custom node radii, and an optional indexed heap array strip underneath.
- **EMU8086 Assembly Cards** (`tools/render-emu8086-card.ps1` → `New-Emu8086Card`):
  - Uses `assets/emu8086_base.png`; renders line-numbered highlighted 8086 code, all **13 live registers** (`AX`–`DX` bytes + `CS`, `IP`, `SS`, `SP`, `BP`, `SI`, `DI`, `DS`, `ES`), and the bottom-right black output screen.
- **Chrome Localhost / Live Server Cards** (`tools/render-browser-card.ps1` → `New-BrowserFrame`, `Save-BrowserFrame`):
  - `880px` Chrome window header with control dots, tab title, navigation buttons, `http` URL bar, and green server badge (`Port: 5500` or `XAMPP :80`).

---

## 6. Subject Quick-Reference Guardrails

| Subject | Language & Scope Rules | Primary Tools |
| :--- | :--- | :--- |
| **DSA (C++)** | Prefer `#include <iostream>` only (add `<climits>` only when needed for `INT_MIN`/`INT_MAX`); avoid unstudied STL containers (`<stack>`, `<queue>`, `<vector>`, `<algorithm>`); compile with `g++ -std=c++11` into a scratch folder. | `render-code-cards.ps1`, `docx-builder.js`, `pack-docx.ps1`, `verify-docx.ps1` |
| **COAL (8086)** | COM format (`org 100h`, jump over `DB`/`DW` data blocks, end with `ret`); use `INC SI` for `DB` arrays and `ADD SI, 2` for `DW` arrays; verify exact hex register states (`AX`–`ES`, `IP`, `SI`). | `render-emu8086-card.ps1`, `assets/emu8086_base.png`, `docx-builder.js`, `pack-docx.ps1`, `verify-docx.ps1` |
| **Web Tech (HTML / CSS / JS / PHP)** | Use only studied beginner HTML/CSS/Bootstrap/JS/PHP constructs; lint PHP with `php -l` and verify real execution via XAMPP/browser; keep code clean and comment-free. | `render-code-cards.ps1`, `render-browser-card.ps1`, `docx-builder.js`, `pack-docx.ps1`, `verify-docx.ps1` |

---

## 7. Editorial PowerPoint (`.pptx`) & Archive Standard (Optional)

When building slide decks or packaging them for a GitHub showcase:
- **6-Slide 16:9 Cadence**: Hero poster (`Vermilion #C82800`) → 4 content/case-study slides alternating `Warm Cream #F6EFE0`, `Deep Crimson #9B1D00`, and `Deep Espresso #180B06` with `Electric Cyan #1CE6F5` / `Deep Teal #008B99` accents → Closing Sources & Thank You slide.
- **Low-Text Rule**: Keep slides spacious (3 main points max, clean `300 DPI` `matplotlib` graphs, short plain-English copy, no web nav bars or UI chrome).
- **Safe User-Edit Preservation**: Use `create_widescreen_deck(existing_pptx)` in `tools/ppt-builder.py` to keep a user-edited Slide 1 intact while rebuilding Slides 2–6, and use `set_speaker_notes()` to guard against missing notes placeholders.
- **Visual Export & Showcase**: Export crisp `1920×1080` WebP slide captures plus a stitched `full-deck.webp` using `tools/archive-ppt.ps1`.

---

## 8. Bundled Tools & Assets Reference

| File | Role |
| :--- | :--- |
| [`tools/docx-builder.js`](./tools/docx-builder.js) | Zero-dependency OpenXML Word document builder + constraint validator |
| [`tools/pack-docx.ps1`](./tools/pack-docx.ps1) | Windows PS 5.1-safe `.docx` packager with file-lock fallback |
| [`tools/verify-docx.ps1`](./tools/verify-docx.ps1) | Post-packaging `.docx` quality verifier (dashes, borders, fonts, media) |
| [`tools/render-code-cards.ps1`](./tools/render-code-cards.ps1) | VS Code editor cards (C++/HTML/PHP/JS), Terminal cards, & Tree/Heap diagrams |
| [`tools/render-emu8086-card.ps1`](./tools/render-emu8086-card.ps1) | Full-register EMU8086 Assembly screenshot card renderer |
| [`tools/render-browser-card.ps1`](./tools/render-browser-card.ps1) | Chrome Live Server / XAMPP browser preview frame helper |
| [`tools/ppt-builder.py`](./tools/ppt-builder.py) | Editorial PowerPoint (`.pptx`) theme & helper primitives |
| [`tools/archive-ppt.ps1`](./tools/archive-ppt.ps1) | PowerPoint → WebP slides & stitched `full-deck.webp` exporter |
| [`assets/logo.jpeg`](./assets/logo.jpeg) | Default university emblem for Cover Pages |
| [`assets/emu8086_base.png`](./assets/emu8086_base.png) | Base EMU8086 interface template for Assembly cards |
