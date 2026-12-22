# Word-File-Skill

> **Zero external Node.js packages required — builds OpenXML `.docx` documents natively with Node.js and Windows PowerShell.**

Word-File-Skill is an AI agent skill and script toolkit that turns lab briefs and source code into submission-ready Microsoft Word (`.docx`) reports, high-resolution code/output/diagram cards, and editorial PowerPoint (`.pptx`) decks.

## Table of Contents

- [How It Works](#how-it-works)
- [Output Structure](#output-structure)
- [Project Structure](#project-structure)
- [Quick Start](#quick-start)
- [Supported Subjects](#supported-subjects)
- [Requirements](#requirements)

## How It Works

The workflow runs in five stages:

1. **Workspace Setup** — Organizes each lab into `code/`, `screenshots/`, `documents/`, and `scripts/`.
2. **Clean Source Code** — Writes and tests comment-free source files before generating any visuals.
3. **Card Rendering** — Generates syntax-highlighted VS Code cards (auto-split at function boundaries with continuous line numbers), terminal outputs, browser previews, tree/heap diagrams, or EMU8086 register frames.
4. **OpenXML Build & Packaging** — Generates raw OpenXML files via `tools/docx-builder.js` (Times New Roman, `#000000`, US Letter, `0.75 in` margins, zero borders, zero dashes) and packages them safely with `tools/pack-docx.ps1`.
5. **Automated Verification** — Validates the final `.docx` with `tools/verify-docx.ps1` for zero dashes, zero borders, zero headers/footers, valid fonts, and exact embedded media count.

## Output Structure

Each combined `.docx` file contains three sections:

- **Page 1: Cover Page** — Centered university and degree headers, `2.75 × 2.75 in` emblem (`assets/logo.jpeg`), and submission metadata.
- **Part I: Lab Report** — `1. Objectives`, `2. Theory` (with borderless Summary Table), and `3. Conclusion`.
- **Part II: Lab Tasks** — Class and Home Tasks with objectives, step-by-step solutions, auto-scaled code/output cards, and optional diagrams.

## Project Structure

```text
Word-File-Skill/
├── assets/
│   ├── logo.jpeg                 # Default cover-page university emblem
│   └── emu8086_base.png          # Base EMU8086 frame for 8086 Assembly cards
├── tools/
│   ├── docx-builder.js           # Zero-dependency OpenXML Word (.docx) builder
│   ├── pack-docx.ps1             # OpenXML folder -> .docx packager (lock-safe)
│   ├── verify-docx.ps1           # Post-build .docx compliance verifier
│   ├── render-code-cards.ps1     # VS Code, Terminal, and Tree/Heap card renderer
│   ├── render-emu8086-card.ps1   # EMU8086 code, registers, and output renderer
│   ├── render-browser-card.ps1   # Chrome Live Server / XAMPP preview renderer
│   ├── ppt-builder.py            # Editorial PowerPoint (.pptx) helper toolkit
│   └── archive-ppt.ps1           # PowerPoint -> WebP slide & full-deck exporter
├── SKILL.md                      # AI agent skill specification & formatting rules
└── README.md                     # This file
```

## Quick Start

### Use as an Agent Skill

Clone the repository into your workspace or global skills folder so your agent automatically loads [`SKILL.md`](./SKILL.md):

```bash
git clone https://github.com/nomanarshad4/Word-File-Skill.git
```

### Package & Verify a Built Word Package

```powershell
# Package an OpenXML build folder into a .docx file
powershell -ExecutionPolicy Bypass -File .\tools\pack-docx.ps1 -SourceDir .\build_pkg -TargetDocx .\Lab_Report.docx

# Verify formatting compliance and embedded media count
powershell -ExecutionPolicy Bypass -File .\tools\verify-docx.ps1 -DocxPath .\Lab_Report.docx -ExpectedMedia 1
```

For full API usage (`render-code-cards.ps1`, `docx-builder.js`, and PowerPoint helpers), see [`SKILL.md`](./SKILL.md).

## Supported Subjects

| Subject | Renderer | Visual Output |
| :--- | :--- | :--- |
| **DSA (C++)** | `tools/render-code-cards.ps1` | VS Code One Dark Pro cards, PowerShell terminal, Tree/Heap diagrams |
| **Web Technologies** | `tools/render-code-cards.ps1` + `render-browser-card.ps1` | VS Code Dark+ HTML/CSS/JS/PHP cards and Chrome preview cards |
| **COAL (8086 Assembly)** | `tools/render-emu8086-card.ps1` | EMU8086 `.asm` code, all 13 live registers (`AX`–`ES`), and output |

## Requirements

- **Word Pipeline:** Windows PowerShell 5.1+ and Node.js v14+ (no `npm install` required).
- **PowerPoint Helpers (Optional):** Python 3.9+ (`python-pptx`, `matplotlib`, `numpy`, `Pillow`) and Microsoft PowerPoint on Windows for `archive-ppt.ps1`.
