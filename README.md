# Word-File-Skill

An AI Agent Skill and lightweight toolkit for automatically generating clean, formatted **Microsoft Word (`.docx`) lab reports**, high-resolution **code/output/diagram screenshot cards**, and **editorial PowerPoint (`.pptx`) decks** — with zero external Node.js packages and automated quality verification.

Built to turn raw lab manuals and source code into submission-ready `.docx` files across **Data Structures & Algorithms (C++)**, **Computer Organization & Assembly Language (8086 / EMU8086)**, and **Web Technologies (HTML, CSS, Bootstrap, JavaScript, PHP)**.

---

## Visual Preview & Reference Images

> [!NOTE]
> **Reference Images Coming Next:** Add your generated Word file preview screenshots into the [`assets/`](./assets/) folder using the filenames below so GitHub visitors can visually see how the skill builds the Word document and every component added to it.

### 1. How the Skill Works (End-to-End Pipeline)

```text
Assignment Brief ──▶ Clean Source Code ──▶ Rendered Code/Output Cards ──▶ OpenXML .docx Build ──▶ Automated Verification
                     (comment-free)        (VS Code / Terminal / EMU)      (docx-builder.js)       (verify-docx.ps1)
```

<!-- Replace with your pipeline / generated output overview image once added to assets/ -->
<!-- ![How Word-File-Skill Works](./assets/preview-workflow.png) -->
*Reference image slot: `assets/preview-workflow.png` — End-to-end showcase of the skill generating a complete Word document.*

### 2. What Gets Added Inside the Generated Word File (`.docx`)

Every generated Word document follows a strict, consistent academic layout (pure black `#000000` **Times New Roman**, US Letter, `0.75 in` margins, single line spacing, zero borders, zero headers/footers, and zero dashes):

| Section in Generated `.docx` | What This Skill Adds Automatically | Reference Image Slot |
| :--- | :--- | :--- |
| **Page 1: Cover Page** | Zero-table centered design with ALL CAPS underlined university & degree headers (`18pt`), centered `2.75 × 2.75 in` emblem (`logo.jpeg`), and underlined metadata labels (`Submitted To`, `Submitted By`, `Roll No`, `Subject`, `Date`). | `assets/preview-cover-page.png` |
| **Part I: Lab Report** | `LAB REPORT` (`18pt` banner), `1. Objectives` (underlined bold labels), `2. Theory` (`12pt` underlined subsections + borderless shaded Summary Table), breathing-room spacers, and `3. Conclusion` written in clear, student-friendly English. | `assets/preview-lab-report.png` |
| **Part II: Lab Tasks** | `LAB TASKS` (`18pt` banner) followed by every Class Task & Home Task (`16pt`), `Task Objective` & `Step by Step Solution` (`14pt`), auto-scaled **Code** cards (split cleanly at function boundaries with continuous line numbers), **Output** terminal/browser/EMU8086 cards, and optional **Tree/Heap Diagrams** + observation Q&As. | `assets/preview-code-output.png` |

<!-- Uncomment these image tags once you drop your screenshots into assets/ -->
<!--
| Cover Page | Lab Report & Summary Table | Code, Output & Diagrams |
| :---: | :---: | :---: |
| ![Cover Page Preview](./assets/preview-cover-page.png) | ![Lab Report Preview](./assets/preview-lab-report.png) | ![Code and Output Preview](./assets/preview-code-output.png) |
-->

---

## Key Features

- **Zero-Dependency OpenXML Word Engine (`tools/docx-builder.js`)**: Generates every required OpenXML file (`document.xml`, `styles.xml`, `fontTable.xml`, relationships, and embedded media) from scratch using plain Node.js — no `npm install` needed.
- **Full Multi-Subject Coverage (DSA C++, Web Tech, COAL 8086)**:
  - **DSA (C++ in VS Code)**: Rendered 100% programmatically in `tools/render-code-cards.ps1` (One Dark Pro editor with multi-card splitting, PowerShell terminal, and Binary Tree / AVL / Heap diagrams — no base PNG required).
  - **Web Technologies (HTML, CSS, Bootstrap, JS, PHP)**: Rendered 100% programmatically via `tools/render-code-cards.ps1` (VS Code Dark+ HTML/PHP/JS) and `tools/render-browser-card.ps1` (Chrome Live Server / XAMPP window — no base PNG required).
  - **COAL (8086 Assembly in EMU8086)**: Uses `tools/render-emu8086-card.ps1` with `assets/emu8086_base.png` to paint syntax-highlighted `.asm` code, all 13 live registers (`AX`–`ES`), and terminal output.
- **Smart Multi-Card Code Splitting**: Automatically slices long source files at function boundaries with continuous line numbers so code never shrinks to unreadable tiny text inside Word.
- **Built-In Quality & Compliance Guardrails**: Enforces zero dashes, zero page/paragraph/table borders, zero headers/footers, exclusive pure black Times New Roman typography, and optional zero-comma or zero-underline modes.
- **Windows File-Lock Safe Packaging**: Automatically saves a backup `.docx` copy if Microsoft Word currently has your target file open.
- **Bonus Editorial PowerPoint Toolkit**: Includes a 4-surface editorial `.pptx` builder (`tools/ppt-builder.py`) and WebP showcase archiver (`tools/archive-ppt.ps1`).

---

## Repository Structure

The repository is intentionally kept **flat and easy to navigate** (maximum one folder deep):

```text
Word-File-Skill/
├── README.md                    # Project guide, showcase slots, and usage instructions
├── SKILL.md                     # AI Agent Skill specification (single source of truth)
├── .gitignore                   # Ignores build artifacts, __pycache__, and Word lock files
├── assets/                      # Static templates & README reference screenshots
│   ├── logo.jpeg                # Default cover-page emblem (swap with your university logo)
│   └── emu8086_base.png         # Base EMU8086 UI frame for Assembly lab cards
└── tools/                       # Clean, single-purpose reusable scripts
    ├── docx-builder.js          # Zero-dependency OpenXML Word (.docx) builder & validator
    ├── pack-docx.ps1            # Windows PS 5.1-safe OpenXML folder -> .docx ZIP packager
    ├── verify-docx.ps1          # Post-packaging .docx verifier (dashes, borders, fonts, media)
    ├── render-code-cards.ps1    # VS Code editor cards, Terminal cards, & Tree/Heap diagrams
    ├── render-emu8086-card.ps1  # EMU8086 Assembly card renderer (code + all 13 registers + output)
    ├── render-browser-card.ps1  # Chrome Live Server / XAMPP browser output card helper
    ├── ppt-builder.py           # Editorial PowerPoint (.pptx) builder helpers
    └── archive-ppt.ps1          # PowerPoint -> WebP slide & full-deck showcase exporter
```

---

## Quick Start

### Option 1: Use as an AI Agent Skill
Clone this repository into your workspace or global agent skills directory:

```bash
git clone https://github.com/nomanarshad4/Word-File-Skill.git
```

Because [`SKILL.md`](./SKILL.md) sits directly at the repository root, your AI coding agent will automatically read the workflow, formatting standard, and tool paths.

### Option 2: Run the Tools Directly

#### 1. Render Code & Terminal Cards (PowerShell)
```powershell
. .\tools\render-code-cards.ps1

New-VSCodeEditorCard `
    -OutputPath "screenshots/task1_code.png" `
    -FileName "task1.cpp" `
    -Lines (Get-Content "code/task1.cpp") `
    -Language "cpp"

New-TerminalOutputCard `
    -OutputPath "screenshots/task1_output.png" `
    -Command "g++ task1.cpp -o task1; .\task1" `
    -OutputLines @("Result: 42", "Status: PASSED")
```

#### 2. Build the OpenXML Word Package (Node.js)
```javascript
const { createDocumentBuilder } = require('./tools/docx-builder');

const doc = createDocumentBuilder();

doc.addCoverPage({
    university: 'NASTP INSTITUTE OF INFORMATION TECHNOLOGY',
    degree: 'BS COMPUTER SCIENCE',
    logoPath: './assets/logo.jpeg',
    submittedTo: 'Instructor Name',
    submittedBy: 'Student Name',
    rollNo: 'F2025CS006',
    subject: 'Data Structures and Algorithms Lab',
    date: '15/12/2026'
});

doc.addPartBanner('LAB REPORT');
doc.addMainHeading('1. Objectives');
doc.addObjective(1, 'Core Goal', 'Build and verify a clean lab solution step by step.');
doc.addSpacer();

doc.addMainHeading('2. Theory');
doc.addTheorySubHeading('2.1 Summary Table');
doc.addSpacer();
doc.addBorderlessTable([
    ['Concept', 'Purpose', 'Complexity'],
    ['Array Queue', 'Stores items in first in first out order', 'O(1) enqueue and dequeue']
]);

doc.writePackage('./build_pkg');
```

#### 3. Package & Verify the `.docx` File (PowerShell)
```powershell
# Zip the OpenXML folder into a .docx file
powershell -ExecutionPolicy Bypass -File .\tools\pack-docx.ps1 `
    -SourceDir .\build_pkg `
    -TargetDocx .\Lab_Report.docx

# Verify 0 dashes, 0 borders, 0 headers/footers, pure black Times New Roman, and media count
powershell -ExecutionPolicy Bypass -File .\tools\verify-docx.ps1 `
    -DocxPath .\Lab_Report.docx `
    -ExpectedMedia 1
```

---

## Requirements

- **Word Document Pipeline**: Windows PowerShell 5.1+ (built into Windows) and **Node.js** (v14+, zero `npm` packages required).
- **PowerPoint Tools (Optional)**: Python 3.9+ with `python-pptx`, `matplotlib`, `numpy`, and `Pillow` (plus Microsoft PowerPoint installed on Windows for COM slide export in `tools/archive-ppt.ps1`).

---

## License

Released under the [MIT License](https://opensource.org/licenses/MIT).
