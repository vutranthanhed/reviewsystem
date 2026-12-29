# LEVMS v2.5 In-Place Upgrade Guide (Zero Downtime, Zero Broken Links)

Follow these 4 steps in order. Your existing Google Sheet (`LEVMS_Database_TERECONET Edited Volumes`), all 7 tabs, and all one-click author links already emailed to `SUB-01`–`SUB-10` remain 100% intact.

---

## Step 0 (Urgent Security): Change Your Portal Password
1. Sign into your live portal (`https://vutranthanhed.github.io/reviewsystem/`).
2. Click **Password** in the top-right bar and set a brand-new password (min 8 characters).
3. Your old hardcoded password has already been scrubbed from `Code.gs` and `reviewsystem-v2.5/backend-dist/LEVMS_Backend_Bundle.gs`.

---

## Step 1: Update Your Live Google Apps Script (`Code.gs`)
> **Reminder:** Your running Apps Script is attached to **`VTT-Peer Review System for Edited Books`** (which reads/writes remotely into `LEVMS_Database_TERECONET Edited Volumes`). **Do NOT delete `VTT-Peer Review System for Edited Books`**—you can safely rename it to `[DO NOT DELETE] LEVMS Script Host` to prevent confusion.

1. Open **`VTT-Peer Review System for Edited Books`** in Google Sheets → **Extensions → Apps Script**.
2. Open `Code.gs` in the Apps Script editor, select all (`Ctrl+A`), and paste the full contents of the new **`Code.gs`** (v2.5.0) from your `Peer Review` folder.
3. *(Optional but recommended)* In Apps Script **Project Settings** (gear icon on the left), check **"Show `appsscript.json` manifest file in editor"**, open `appsscript.json`, and update `"timeZone"` to `"Asia/Ho_Chi_Minh"` (matching `backend-dist/appsscript.json`).
4. Click **Save** (`Ctrl+S`).
5. **Deploy IN PLACE (Critical — keeps your existing `/exec` URL):**
   - Click **Deploy → Manage deployments** (do **NOT** click *New deployment*).
   - Click the **Edit (pencil icon)** next to your active Web App deployment (`AKfycbw6e7...`).
   - Under **Version**, select **New version**, add description `LEVMS v2.5.0`, and click **Deploy**.
6. *(Optional)* Run `initializeLEVMS` once only if you want the two new default reminder templates (`AUTHOR_REMINDER`, `REVIEWER_REMINDER`) seeded immediately—otherwise they seed automatically the next time you open **Email Templates**. Running `initializeLEVMS` will **never** overwrite your password or data.

---

## Step 2: Push `reviewsystem-v2.5/` to Your GitHub Repository
Replace the files in your `vutranthanhed/reviewsystem` GitHub repository with the clean contents of `reviewsystem-v2.5/` (and remove the old `backend-src/` folder and stray `desktop.ini` files so no outdated code or exposed password remains on `main`).
- `js/config.js` is already pre-configured with your live `/exec` URL (`AKfycbw6e7...`).
- Wait ~60 seconds for GitHub Pages to publish, then hard-refresh (`Ctrl+Shift+R`) your portal.

---

## Step 3: Clean Up the 37 Duplicate Abstract Rows Safely
1. Refresh your upgraded portal and open **Abstracts & Screening** (or **System & Activity**).
2. You will see the yellow **Duplicate Abstracts Detected** banner → click **Review & Clean Duplicates**.
3. Verify the preview table shows:
   - **37 Duplicate Groups** (`SUB-01`–`SUB-37`)
   - **Record Kept:** Rows 2–38 (your real working records with all 8 invitations, 3 rejections, and all linked manuscripts)
   - **Safe Untouched to Delete:** Rows 39–75 (0 decisions, 0 links)
   - **Protected (Manual Only):** `0`
4. Click **Remove 37 Untouched Duplicate Row(s) Safely**.
   - *(Tip: You can also run this exact same check from Google Sheets via `LEVMS Admin → Scan & Clean Duplicate Abstracts (Safe)`.)*

---

## Step 4 (Recommended): Polish Email Template Wording
Open **Email Templates** in the upgraded portal and check `ABSTRACT_INVITE`, `ABSTRACT_INVITE_FRAMING`, and `MANUSCRIPT_REVISION`:
- Update any *"Please sign in to upload..."* wording to *"Open your one-click submission link below (no sign-in required)..."* so authors know they can upload directly.
- Click **Send Test Email to Myself** to preview how it arrives in Gmail!
