# EXPRESS UPSC — Daily Indian Express Breakdown for Prelims & Mains

A daily-updated UPSC Civil Services preparation web app built from **The Indian Express** e-paper, deployed on GitHub Pages.

## Features
- **UPSC Prelims Digest**: High-yield subject-wise facts, constitutional articles, schemes, places in news, exam traps, and revision tracking.
- **UPSC Mains Analysis (GS I–IV)**: Multi-dimensional issue briefs mapped to UPSC syllabus headings with substantiation and Way Forward.
- **Prelims MCQ Test Simulator**: UPSC-style statement & conceptual MCQs with Exam Mode / Practice Mode, official `+2 / -0.66` marking, timer, question palette, and detailed source-linked explanations.
- **Mains Answer Writing Studio**: Dedicated answer editor with live word-count tracker, per-question timer, auto-saving drafts, toggleable Model Answer Frameworks, and self-evaluation scoring.
- **Persistent Response Storage**:
  - Automatic browser `localStorage` vault + JSON export/import.
  - Optional **Google Drive Cloud Sync** (`google-drive-sync/Code.gs`) saving every Prelims attempt & Mains answer into a `UPSC_Express_Responses` Drive folder + Google Sheet.
- **Historical Archive**: Switch between any past daily edition via the header dropdown, the Historical Archive tab, or URL (`?date=YYYY-MM-DD`).

## Daily 07:00 AM IST Update Pipeline
Each morning at **7:00 AM IST**, an automated job downloads that day's Indian Express e-paper from Gmail, generates `data/editions/YYYY-MM-DD.json`, prepends it to `data/manifest.json`, runs `python scripts/validate_edition.py`, and pushes to `main` (triggering GitHub Pages deployment while preserving all previous editions).
