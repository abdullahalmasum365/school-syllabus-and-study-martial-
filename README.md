# 🏫 Singapore School Kinderland — Academic Resource, Syllabus & AI Agent Hub

Welcome to the official IT & Computer Science repository (**Academic Year 2026–2027**) for **Singapore School Kinderland** (Primary 1 to O Level Computer Science).

---

## 🔗 Quick Access & Download Links (For Everyone)

- **🌐 Live Web Portal (Browse & 1-Click Download by Class):**
  https://abdullahalmasum365.github.io/school-syllabus-and-study-martial-/
- **📦 Download All Files in One ZIP:**
  https://github.com/abdullahalmasum365/school-syllabus-and-study-martial-/archive/refs/heads/main.zip
- **📚 All Term 3 Plans & Workbooks (P1–P3):**
  [downloads/term3/](./downloads/term3/)
- **📂 Class Folders:**
  [P1](./downloads/p1/) · [P2](./downloads/p2/) · [P3](./downloads/p3/) · [P4](./downloads/p4/) · [P6](./downloads/p6/) · [Sec 1](./downloads/sec1/) · [Sec 2](./downloads/sec2/) · [O Level](./downloads/olevel/)

---

## 🤖 For AI Agents & Contributors

If you are an **AI coding/document agent** (Antigravity, Claude Code, Codex, Cursor, etc.) cloned onto another computer:

1. **Clone the repository:**
   ```bash
   git clone https://github.com/abdullahalmasum365/school-syllabus-and-study-martial-.git
   cd school-syllabus-and-study-martial-
   ```
2. **Read [`AGENTS.md`](./AGENTS.md)** — it contains the full curriculum map, textbook page references, cover-page & marks-table formatting standards, anti-whitespace rules, workbook conventions, and reference Word-COM generator scripts in [`templates/scripts/`](./templates/scripts/).
3. **Add/update materials** inside `downloads/<class>/` (always produce both `.docx` + `.pdf` + Answer Key, and visually verify every PDF page).
4. **Sync portal data & push updates:**
   ```bash
   git pull --rebase origin main
   node sync.js
   git add -A
   git commit -m "Add/update <Class> <Term> resources"
   git push origin main
   ```

---

## 🔐 How to Allow Another User / Agent to Push Updates to This GitHub Repo

By default, GitHub only lets the repository owner push commits (`git push`). To let another teacher or AI agent push their updates directly:

### Option A: Add Them as a Repository Collaborator (Recommended)
1. Open **https://github.com/abdullahalmasum365/school-syllabus-and-study-martial-/settings/access**
2. Click **Add people** and enter the collaborator's GitHub username or email.
3. Once they accept the invite, they can sign in on their machine (`gh auth login` or Git Credential Manager) and run `git push origin main`.

### Option B: Give Another Agent a Fine-Grained Personal Access Token (PAT)
1. On GitHub, go to **Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token**.
2. Restrict **Repository access** to **Only select repositories** → `school-syllabus-and-study-martial-`.
3. Under **Repository permissions**, grant **Contents: Read and write**.
4. Have the other agent configure their git remote / credential store using that token so they can clone and push cleanly without accessing any of your other repositories.

### Option C: Fork & Pull Request (No Direct Write Access Needed)
Anyone without write access can **Fork** the repo, make updates on their fork, and open a **Pull Request** for you to review and merge with 1 click.

---

## 🖥️ Running the Portal Locally

```bash
node sync.js   # Refresh data.json & data.js from downloads/
node server.js # Start local preview server at http://localhost:3000
```
