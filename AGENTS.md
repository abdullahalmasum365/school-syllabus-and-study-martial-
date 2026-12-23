# AGENTS.md — AI Agent Onboarding & Academic Production Guide

Welcome! This repository is the **Singapore School Kinderland — Department of Information Technology & Computer Science (Academic Year 2026–2027)** master curriculum, workbook, term-plan, exam-paper, and portal repository.

Any AI agent (Antigravity, Claude Code, Codex, Cursor, Gemini CLI, etc.) cloning this repository can follow this guide to produce **100% consistent** documents, verify them, sync the web portal, and push updates back to GitHub.

---

## 1. Repository Layout

| Path | Purpose |
| :--- | :--- |
| `AGENTS.md` / `CLAUDE.md` | Agent onboarding rules, curriculum map, formatting specs, and Git push workflow |
| `README.md` | Human & teacher overview, download links, and GitHub collaborator access instructions |
| `index.html`, `app.js`, `server.js` | Static Academic Portal served via GitHub Pages & localhost |
| `data.json`, `data.js` | Auto-generated portal index built by `node sync.js` |
| `sync.js` | Safe sync/indexer script (works both with local `../01..08` class folders and standalone inside a cloned repo) |
| `downloads/<classId>/` | All class deliverables (`.pdf`, `.docx`, reference textbooks, images): `p1`, `p2`, `p3`, `p4`, `p6`, `sec1`, `sec2`, `olevel`, plus `term3/` (P1–P3 Term 3 consolidated plans & workbooks) |
| `templates/` | Official `logo.png`, `Question Template.docx/.pdf`, `IT_Term_2_Syllabus_Master.docx/.pdf`, `P6_IT_SA1_Part1_Blank_Template.pdf` |
| `templates/scripts/` | Complete PowerShell / Word COM generator scripts (`build_*.ps1`) used to produce every exam, syllabus, term plan, lesson plan, and workbook |

---

## 2. Verified Curriculum & Textbook Map (2026–2027)

### Primary Classes (`Click Start` Series)
- **Primary 1 (`downloads/p1/`)**
  - **Term 1:** Ch 1 *Natural & Man-Made Things*, Ch 2 *Types of Machines* (Fixed, Moving, Fixed with Moving Parts)
  - **Term 2:** Ch 4 *Parts of a Computer* (Pg 26–33), Ch 5 *Introduction to Logic* (Pg 34–44)
  - **Term 3:** Ch 6 *Knowing the Computer Mouse* (Pg 45–52), Ch 7 *Knowing the Keyboard* (Pg 53–58)
- **Primary 2 (`downloads/p2/`)**
  - **Term 1:** Ch 2 *Computer Basics* (Hardware vs Software, Monitor/CPU/Keyboard/Mouse/Speaker, IPO Cycle; RAM excluded in WS1)
  - **Term 2:** Ch 2B *Keyboard & Notepad* (Pg 18–26), Ch 3 *Windows 10 O/S* (Pg 27–38), Ch 4 *Algorithm* (Pg 39–48)
  - **Term 3:** Ch 5 *The Internet* (Pg 51–58), Ch 6 *Amazing Robots* (Pg 59–64)
- **Primary 3 (`downloads/p3/`)**
  - **Term 1:** Ch 1A *Parts of Computer Hardware* (Pg 2–7), Ch 2 *Ethics in Computing* (Pg 8–10)
  - **Term 2:** Ch 3 *Internet & Networks* (Pg 18–28), Ch 4 *E-Commerce* (Pg 29–38), Ch 5A *MS Word Formatting* (Pg 39–50)
  - **Term 3:** Ch 8 *Algorithm and Flowchart* (Pg 111–117), Ch 9 *Scratch Programming* (Pg 118–132). **Note:** Chapter 10 (*Paint*) is explicitly excluded from Term 3.
- **Primary 4 (`downloads/p4/`)**
  - Shared Term 2 IT track aligned with Primary 3 (`Ch 3`, `Ch 4`, `Ch 5A`), adapted to Primary 4 header/labels (`P3` & `P4` easy CA1/Term 2 papers match).
- **Primary 6 (`downloads/p6/`)**
  - **Term 2 / SA-1:** Ch 2 *Introduction to OpenOffice I — Writer & Impress* (`Click Start Level 6` Pg 32–50; earlier edition Pg 12–28) & Ch 3 *Introduction to OpenOffice II — Calc & Base* (Pg 52–71; earlier edition Pg 29–48). **Important:** OpenOffice Calc `IF` syntax uses semicolons `;` (`=IF(H5>40;"PASS";"FAIL")`).

### Secondary & O Level Classes (`Cambridge IGCSE & O Level Computer Science 0478/2210 Second Edition`)
- **Secondary 1 (`downloads/sec1/`)**
  - Ch 2 *Data Transmission* (`2.1` Packet structure/switching/USB, `2.2` Error Detection: Parity bits/2D Parity Block, Checksum, Echo Check, Check Digits ISBN-13 & Modulo-11, ARQ, `2.3` Symmetric & Asymmetric Encryption).
- **Secondary 2 (`downloads/sec2/`)**
  - Ch 1.3 *Data Storage & Compression* (KiB/MiB vs KB/MB, sound/image/text file size math, Lossy vs Lossless, RLE) + Ch 2.2 *Error Detection* + Ch 2.3 *Encryption*.
- **O Level Computer Science (`downloads/olevel/`)**
  - Topics 01–05 Exam Questions & Mark Schemes (2023–2026) + `Cambridge_IGCSE_and_O_Level_Computer_Science_Second_Edition.pdf`.

---

## 3. Document Standards & Formatting Rules

Always inspect the matching reference script in `templates/scripts/` and existing PDFs in `downloads/` before creating a new document.

### A. Semestral / Continual Assessment Papers (`SA1` & `CA1`)
- **Marks Structure:** Two separate papers per class:
  - **Part 1:** `30 Exam Marks + 5 HW/CW = 35 Marks`
  - **Part 2:** `30 Exam Marks + 5 HW/CW = 35 Marks`
  - **Grand Total:** `70 Marks`
- **Cover Page (Page 1):**
  - Centered school logo (`templates/logo.png`, ~200–220 pt wide)
  - Centered headings: `Semestral Assessment 1` (or `Continual Assessment 1`), Class (`Primary 6`, `Secondary 1`, etc.), Subject (`Information Technology` or `Computer Science`), `Part 1` / `Part 2` (underlined), `2026-2027`
  - `Date: ________    Name: ________`
  - `Instructions:` with 3 bullets (omit calculator bullet for Primary classes)
  - Bottom-right bordered **Marks Box** (`Total marks | 35`, `Part 1/2 | 30`, `CW` or `HW` `| 5`, `Marks Obtained | /` with diagonal slash border `Borders.Item(-8).LineStyle = 1`)
- **Pages 2+:**
  - Running header: `P6` (left) | `Information Technology (Part 1)` (center) | `SA-1` or `SA-1 (Key)` (right)
  - Centered footer page numbers (suppressed on cover page via `DifferentFirstPageHeaderFooter = -1`)
  - Font: `Times New Roman` (`10.5–11 pt` body, `11.5–12 pt Bold Underlined` section headers)
- **Compact Layout & Anti-Waste Rule:**
  - **Never** leave giant half-empty pages (>40% empty) due to premature page breaks, and **never** split a question table from its questions across a page break.
  - Set `KeepWithNext = -1` on headings and question prompts.
- **Required Outputs:** Always save **4 files per assessment** (`Part1_Question_Paper`, `Part1_Answer_Key`, `Part2_Question_Paper`, `Part2_Answer_Key`), each in **both `.docx` and `.pdf`**.

### B. Class Tests (`CT 1` = 15 Marks, `CT 2` = 25 Marks)
- Match `templates/Question Template.docx` (logo, school title, class/subject/term/test, Date/Name, Total marks / Marks obtained, Teacher's & Parent's signature).
- P1–P4 CT 1 follows the 15-mark pattern (e.g., 5 MCQs + 5 Blanks with Word Bank + 5 True/False).

### C. Term Plans, Lesson Plans & Syllabi
- **Syllabi:** Clean 1-page overview matching `templates/IT_Term_2_Syllabus_Master.pdf` or `downloads/p3/P3_IT_Term_3_Syllabus.pdf` (table of prescribed chapters, book page ranges, topics, and assessment focus).
- **Term Plans:** 8-week landscape layout (`Day 1` and `Day 2` per week, Lesson Objectives + Content). See `templates/scripts/build_p3_term3_docs.ps1`.

### D. Comprehensive Student Workbooks (Term 3 Standard = 18 Pages)
- Larger, readable typography and **generous writing lines/blank space** for young learners (P1–P2).
- **Real Screenshots Rule:** Never draw fake UI/browser/Scratch diagrams programmatically when real screenshots/assets can be used (use genuine Scratch/website captures or Canva/generated illustrations).
- **Creative End-of-Chapter Pages:** Include **2 trace-and-color / dot-to-dot pages** at the end of each chapter, relevant to that chapter's topics.
- Always produce an exact page-aligned **18-page Teacher Answer Key** (`.docx` & `.pdf`).

---

## 4. Mandatory Verification Before Committing

1. When using Word COM on Windows PowerShell:
   - Kill lingering headless `WINWORD` first:
     `Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force`
   - Never use C-style `\"` escaping inside PowerShell double-quoted strings.
2. Convert every `.docx` to `.pdf` and **visually inspect EVERY page** of each rendered PDF to verify:
   - Zero clipped text, overlapping columns, or split tables
   - Zero unintended sparse/40%-empty pages
   - Exact mark sums match headers (`= 30` per SA1/CA1 part, `= 15` for CT1, `= 25` for CT2)
   - Answer Key answers match Question Paper numbering and facts 100%

---

## 5. How Another Agent Syncs & Updates This Repository

1. **Pull latest changes first:**
   ```bash
   git pull --rebase origin main
   ```
2. **Add or update deliverables** inside the appropriate folder:
   - `downloads/p1/`, `downloads/p2/`, `downloads/p3/`, `downloads/p4/`, `downloads/p6/`, `downloads/sec1/`, `downloads/sec2/`, `downloads/olevel/`, or `downloads/term3/`
   - Keep both `.docx` and `.pdf` side-by-side with consistent naming (`<Class>_IT_<Term>_...`).
3. **Rebuild the web portal index (`data.json` & `data.js`):**
   ```bash
   node sync.js
   ```
   *(Safe on any machine: if `../01 - Primary 1` does not exist locally, `sync.js` automatically indexes `downloads/<classId>/` without erasing existing files.)*
4. **Verify file sizes & git status:**
   - GitHub rejects individual files `> 100 MB` (keep every file under `50 MB`).
   - Run `git status`.
5. **Commit and push back to GitHub:**
   ```bash
   git add -A
   git commit -m "Describe the added/updated class materials"
   git push origin main
   ```
