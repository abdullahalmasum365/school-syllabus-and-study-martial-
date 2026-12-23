# CLAUDE.md

Read and follow [AGENTS.md](./AGENTS.md) completely before creating, editing, syncing, or pushing any academic documents in this repository.

Quick reminders:
1. Pull first: `git pull --rebase origin main`
2. Use `templates/` (`logo.png`, `Question Template.docx`, `IT_Term_2_Syllabus_Master.pdf`, `P6_IT_SA1_Part1_Blank_Template.pdf`, and `templates/scripts/*.ps1`) to preserve exact school branding, marks tables, and layout density.
3. Put generated `.docx` and `.pdf` files into `downloads/<class>/` (and `downloads/term3/` when updating Term 3 bundles).
4. Visually inspect every page of every rendered PDF before committing.
5. Run `node sync.js` to refresh `data.json` & `data.js`, then `git add -A && git commit -m "..." && git push origin main`.
