# LEVMS v2.4 — Lightweight Edited-Volume Management System
**Model A: Independent Self-Hosted Turnkey Edition**

LEVMS is a zero-cost, privacy-preserving academic submission and double-blind peer-review portal built specifically for scholars editing multi-chapter books and conference proceedings. Each editorial team hosts its own independent instance using **free GitHub Pages** (frontend) and **personal Google Workspace / Gmail + Google Sheets + Google Drive + Apps Script** (backend).

```text
+-----------------------+       HTTPS POST (CORS-Safe)      +----------------------------+
|   GITHUB PAGES UI     | ================================> | GOOGLE APPS SCRIPT WEB APP |
|  - Monochrome UI      | <================================ |  - LockService Concurrency |
|  - Pre-Flight Guard   |         Structured JSON           |  - COI Wall & Role Auth    |
|  - .docx XML Scrubber |                                   |  - Quota-Safe MailApp      |
|  - .xlsx Importer     |                                   +-------------+--------------+
+-----------------------+                                                 |
                                                    +---------------------+---------------------+
                                                    |                                           |
                                                    v                                           v
                                      +---------------------------+               +---------------------------+
                                      |   GOOGLE SHEETS (7 TABS)  |               |   PRIVATE GOOGLE DRIVE    |
                                      |  Books | Users | Abstracts|               |  [BookCode]_[SubID]_R1v1  |
                                      |  Manuscripts | Reviews ...|               |  Backend-Proxied Download |
                                      +---------------------------+               +---------------------------+
```

---

## Key Capabilities (v2.3)

* **Zero-Cost & Full Data Ownership:** All manuscripts, reviews, and spreadsheets stay strictly inside your own Google Drive and Google Sheet.
* **Zero-Email Password Login (Quota-Safe):** Lead Editors, Co-Editors, and Authors log in via salted SHA-256 password authentication—consuming **0 daily Gmail quota** (one-time email OTP remains available as an optional fallback).
* **Two-Tier Abstract Screening Workflow:**
  * **Co-Editors** screen abstracts and record structured recommendations (`RECOMMEND INVITE (FULL CHAPTER)`, `RECOMMEND INVITE WITH FRAMING SUGGESTIONS`, or `RECOMMEND REJECT`) plus framing notes.
  * **Lead Editors** inspect all Co-Editor recommendations side-by-side, finalize the decision, preview the interpolated email (including `{{EDITOR_COMMENTS}}`), and dispatch invitations under the book's custom sender name.
* **Smart `.xlsx` Batch Abstract Importer:** Import external Call-for-Chapters spreadsheets in seconds using `templates/LEVMS_Abstract_Import_Template.xlsx`. Anchor fields map automatically; extra columns are preserved cleanly as structured custom metadata.
* **Client-Side Double-Blind `.docx` Scrubbing + Proxied Downloads:** Strips author/institution metadata from Word XML (`docProps/core.xml`, `docProps/app.xml`, comments, and tracked-change author tags) in the browser before upload, renames files to `[BookCode]_[SubmissionID]_R[Round]v[Version].docx`, and serves files via backend proxy without exposing Google Drive URLs.
* **Strict Author Conflict-of-Interest (COI) Wall:** Editors or Co-Editors who are listed as authors/co-authors on a chapter are automatically blocked from viewing reviewer identities, confidential comments, or making editorial decisions on that submission.
* **One-Click Tokenized Reviewer Links:** Reviewers complete qualitative, non-numeric evaluations via a direct tokenized link—no account registration required.

---

## Quick Start (15 Minutes, Zero Coding Required)

Open **[`SETUP_GUIDE.md`](./SETUP_GUIDE.md)** and follow the 5-step checklist:
1. Click **"Use this template"** on GitHub and enable **GitHub Pages**.
2. Paste **`backend-dist/LEVMS_Backend_Bundle.gs`** into a new project at `script.google.com`.
3. Fill in the **4 setup lines** at the top of the script and click **Run → `initializeLEVMS`** (auto-creates your Sheet, private Drive folder, protected headers, email templates, and initial Admin account).
4. Click **Deploy → New deployment → Web app** (`Execute as: Me`, `Who has access: Anyone`) and copy the `/exec` URL.
5. Paste the `/exec` URL into **`js/config.js`** in your GitHub repository.

---

## Repository Layout

| Path | Purpose |
| :--- | :--- |
| `SETUP_GUIDE.md` | Step-by-step non-technical installation & troubleshooting manual |
| `MASTER_PLAN.md` | Full technical specification, 7-tab schema, and workflow state machine |
| `js/config.js` | **The ONLY frontend file you edit** (paste your GAS `/exec` URL here) |
| `backend-dist/LEVMS_Backend_Bundle.gs` | **Single-file turnkey Apps Script backend** with 1-click `initializeLEVMS()` |
| `backend-dist/appsscript.json` | Optional Google Apps Script manifest declaring minimal OAuth scopes |
| `backend-src/*.gs` | Modularized backend source files for developers using `clasp` |
| `templates/LEVMS_Abstract_Import_Template.xlsx` | Formatted Excel template for batch-importing chapter abstracts |
| `index.html`, `css/`, `js/` | Monochrome academic portal frontend with Pre-Flight Configuration Guard |

---

## License & Attribution

Released under the **MIT License**. If LEVMS supports your edited volume or conference proceedings, please cite it using the metadata in `CITATION.cff` (or click **"Cite this repository"** on GitHub).
