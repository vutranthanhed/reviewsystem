# LEVMS v2.5 — Lightweight Edited-Volume Management System
**Model A: Independent Self-Hosted Turnkey Edition**

LEVMS is a zero-cost, privacy-preserving academic submission and double-blind peer-review portal built for scholars editing multi-chapter books and conference proceedings. Each editorial team hosts its own independent instance using **free GitHub Pages** (frontend) and **personal Google Workspace / Gmail + Google Sheets + Google Drive + Apps Script** (backend).

## What's New in v2.5 (100% In-Place Upgrade from v2.4.x)
- **Fast Batch Excel Import + Duplicate Protection:** Bulk `setValues()` writes finish 37+ abstract imports in ~1–2 seconds (eliminating 30s timeouts), skip duplicate `SubmissionID` or `Email + Title` rows on both client and server, and include a safe **Duplicate Scanner & Cleanup** tool.
- **Two-Column Abstract Triage Workspace:** Clickable KPI progress cards, structured abstract reader (`Background`, `Tension(s) Addressed`, `Central Question(s)`, `Main Arguments`, `Research Design`), `← Prev / Next →` screening navigation, explicit decision cards (preventing accidental invites), live interpolated email preview, and pre-send confirmation.
- **Full Peer Review Rubric Display:** All qualitative review criteria (`FormResponsesJSON`) are rendered clearly for both editors and anonymized author feedback views.
- **Reviewer Link Recovery & Friendly Reminders:** Copy or rotate reviewer links anytime, and send quota-safe author or reviewer reminders with active one-click links.
- **Automatic `.docx` Word Count Check:** Counts words (body + tables + footnotes/endnotes) in the browser during double-blind XML scrubbing (also scrubbing `word/people.xml`) and flags submissions exceeding the volume's word limit (default 6,000 words).
- **Books, Custom Form Schemas & Team Directory:** Edit existing volumes without retyping, customize per-book Abstract & Peer Review Rubric fields, and browse/manage all user accounts.
- **Email Templates Studio:** Preserves selected template on save, provides clickable placeholder chips, live rendered preview, and **Send Test Email to Myself**.
- **System & Activity Tab:** Direct links to the active Master Google Sheet and Drive folder, Gmail daily quota meter, duplicate scanner, and searchable live `AuditLog` viewer.
- **One-Click `.xlsx` Editorial Exports:** Export Abstracts/Decisions or Manuscripts/Reviews directly to Excel.

## Upgrading From v2.4.x
See **[`UPGRADE_GUIDE.md`](./UPGRADE_GUIDE.md)** for the 4-step zero-downtime upgrade checklist.

## Repository Layout
| Path | Purpose |
| :--- | :--- |
| `UPGRADE_GUIDE.md` | Step-by-step in-place upgrade instructions (zero broken links) |
| `index.html` | Main portal entry point |
| `css/monochrome.css` | Clean academic bluescale stylesheet |
| `js/config.js` | Portal title, Apps Script `/exec` URL, timeout & word limit config |
| `js/app.js` | Main editorial, author, and reviewer workspace controller |
| `js/api.js` | CORS-safe Google Apps Script JSON client |
| `js/docxScrubber.js` | Client-side double-blind `.docx` XML scrubber & word counter |
| `js/excelImporter.js` | Smart `.xlsx` duplicate-safe importer & editorial tracker exporter |
| `js/preflight.js` | Configuration validator |
| `backend-dist/LEVMS_Backend_Bundle.gs` | Single-file Google Apps Script backend (`Code.gs`, v2.5.0) |
| `backend-dist/appsscript.json` | Apps Script manifest (`Asia/Ho_Chi_Minh` timezone & minimal OAuth scopes) |
| `templates/LEVMS_Abstract_Import_Template.xlsx` | Excel template for batch-importing chapter abstracts |

## License & Attribution
Released under the **MIT License**. Cite using `CITATION.cff`.
