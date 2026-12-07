# EXPRESS UPSC — Daily Current Affairs Breakdown for Prelims & Mains

A daily-updated UPSC Civil Services preparation web app for Prelims and Mains current affairs, hosted on GitHub Pages.

## Features
- **UPSC Prelims Digest**: Subject-wise high-yield facts, constitutional provisions, institutions, schemes, places in news, exam traps, and revision tracking.
- **UPSC Mains Analysis (GS I–IV)**: Multi-dimensional issue briefs mapped to UPSC syllabus headings with substantiation and Way Forward.
- **Prelims MCQ Test Simulator**: UPSC-style statement & conceptual MCQs with Exam Mode / Practice Mode, official `+2 / -0.66` marking, timer, question palette, and detailed source-linked explanations.
- **Mains Answer Writing Studio**: Answer editor with live word-count tracker, per-question timer, auto-saving drafts, toggleable Model Answer Frameworks, and self-evaluation scoring.
- **Persistent Response Storage**:
  - Automatic browser `localStorage` vault + JSON export/import.
  - Optional hardened **Google Drive Cloud Sync** (`google-drive-sync/Code.gs`) with mandatory 16+ character passphrase, POST-only transport, schema validation, empty-wipe guard, and Google Sheets formula-injection protection.
- **Historical Archive**: Switch between any past daily edition via the header dropdown, the Historical Archive tab, or URL (`?date=YYYY-MM-DD`).

## Data Structure
- `data/manifest.json`: Archive index listing all published daily editions.
- `data/editions/YYYY-MM-DD.json`: Immutable daily UPSC edition snapshot.
- `scripts/validate_edition.py`: Schema validator ensuring clean builds before publishing.
