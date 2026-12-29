/**
 * LEVMS v2.5 — Approach B Excel (.xlsx) Abstract Batch Importer & Editorial Exporter
 * Auto-maps anchor headers, flags client-side & in-volume duplicates before upload,
 * and exports clean publisher-ready .xlsx trackers for Abstracts & Manuscripts.
 */
window.LEVMS_EXCEL = (function () {
  const ANCHOR_ALIASES = {
    submissionId: ["submissionid", "subid", "id", "proposalid", "code"],
    correspondingName: ["correspondingname", "authorname", "leadauthor", "fullname", "name", "correspondingauthor"],
    correspondingEmail: ["correspondingemail", "email", "authoremail", "contactemail"],
    affiliation: ["affiliation", "institution", "university", "organization"],
    coAuthors: ["coauthors", "coauthor", "otherauthors", "contributors"],
    chapterTitle: ["chaptertitle", "title", "proposaltitle", "papertitle"],
    abstractText: ["abstracttext", "abstract", "summary", "chaptersummary"],
    keywords: ["keywords", "keyword", "tags"]
  };

  function normalizeHeader(h) {
    return String(h || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  }

  function normalizeTitleKey(t) {
    return String(t || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
  }

  function matchAnchorField(rawHeader) {
    const norm = normalizeHeader(rawHeader);
    const keys = Object.keys(ANCHOR_ALIASES);
    for (let i = 0; i < keys.length; i++) {
      const field = keys[i];
      if (ANCHOR_ALIASES[field].indexOf(norm) !== -1) return field;
    }
    return null;
  }

  async function parseExcelFile(file, existingAbstractsInBook) {
    if (!file) throw new Error("Please select an .xlsx spreadsheet file.");
    if (typeof window.XLSX === "undefined") {
      throw new Error("SheetJS (XLSX) library failed to load. Check internet connection.");
    }

    const buf = await file.arrayBuffer();
    const wb = window.XLSX.read(buf, { type: "array" });

    const targetSheetName = wb.SheetNames.indexOf("Abstracts_Import") !== -1
      ? "Abstracts_Import"
      : wb.SheetNames[0];
    const sheet = wb.Sheets[targetSheetName];
    const rawRows = window.XLSX.utils.sheet_to_json(sheet, { defval: "" });

    // Build lookup of already-imported records so duplicates are caught BEFORE sending
    const existingSubIds = {};
    const existingEmailTitles = {};
    (existingAbstractsInBook || []).forEach(function (a) {
      if (a.submissionId) existingSubIds[String(a.submissionId).trim().toUpperCase()] = true;
      const et = String(a.correspondingEmail || "").trim().toLowerCase() + "||" + normalizeTitleKey(a.chapterTitle);
      if (et !== "||") existingEmailTitles[et] = true;
    });

    const batchSubIds = {};
    const batchEmailTitles = {};
    const validRows = [];
    const duplicateRows = [];
    const skippedRows = [];

    rawRows.forEach(function (raw, idx) {
      const mapped = {
        submissionId: "",
        correspondingName: "",
        correspondingEmail: "",
        affiliation: "",
        coAuthors: "",
        chapterTitle: "",
        abstractText: "",
        keywords: "",
        customFields: {}
      };

      let hasAnyContent = false;
      Object.keys(raw).forEach(function (colHeader) {
        const val = String(raw[colHeader] !== undefined && raw[colHeader] !== null ? raw[colHeader] : "").trim();
        if (val !== "") hasAnyContent = true;
        const anchor = matchAnchorField(colHeader);
        if (anchor) {
          mapped[anchor] = val;
        } else if (val !== "") {
          mapped.customFields[colHeader.trim()] = val;
        }
      });

      if (!hasAnyContent) return;

      if (!mapped.correspondingEmail || mapped.correspondingEmail.indexOf("@") === -1 || !mapped.chapterTitle || !mapped.abstractText) {
        skippedRows.push({
          excelRow: idx + 2,
          chapterTitle: mapped.chapterTitle || "(Missing Title)",
          reason: "Requires valid CorrespondingEmail, ChapterTitle, and AbstractText"
        });
        return;
      }

      if (!mapped.correspondingName) mapped.correspondingName = mapped.correspondingEmail;

      const subKey = mapped.submissionId ? mapped.submissionId.toUpperCase() : "";
      const etKey = mapped.correspondingEmail.toLowerCase() + "||" + normalizeTitleKey(mapped.chapterTitle);

      if ((subKey && existingSubIds[subKey]) || existingEmailTitles[etKey]) {
        duplicateRows.push({
          excelRow: idx + 2,
          submissionId: mapped.submissionId || "(Auto)",
          chapterTitle: mapped.chapterTitle,
          reason: "Already exists in this volume"
        });
        return;
      }

      if ((subKey && batchSubIds[subKey]) || batchEmailTitles[etKey]) {
        duplicateRows.push({
          excelRow: idx + 2,
          submissionId: mapped.submissionId || "(Auto)",
          chapterTitle: mapped.chapterTitle,
          reason: "Duplicate row inside uploaded Excel file"
        });
        return;
      }

      if (subKey) batchSubIds[subKey] = true;
      batchEmailTitles[etKey] = true;
      validRows.push(mapped);
    });

    return {
      sheetName: targetSheetName,
      validRows: validRows,
      duplicateRows: duplicateRows,
      skippedRows: skippedRows
    };
  }

  function exportAbstractsToXlsx(abstracts, bookCode) {
    if (typeof window.XLSX === "undefined") {
      throw new Error("SheetJS (XLSX) library is unavailable.");
    }
    const rows = (abstracts || []).map(function (a) {
      const custom = a.customFields || {};
      const coEdSummary = (a.coEditorReviews || []).map(function (r) {
        return r.reviewerName + ": " + r.recommendation + (r.comment ? " (" + r.comment + ")" : "");
      }).join(" | ");
      return {
        SubmissionID: a.submissionId,
        BookCode: a.bookCode,
        ChapterTitle: a.chapterTitle,
        CorrespondingAuthor: a.correspondingName,
        Email: a.correspondingEmail,
        Affiliation: a.affiliation || "",
        CoAuthors: typeof a.coAuthors === "string" ? a.coAuthors : JSON.stringify(a.coAuthors || ""),
        MethodologyType: custom.MethodologyType || "",
        Status: a.status,
        LeadDecision: a.leadDecision || "PENDING",
        CoEditorScreenings: coEdSummary,
        EditorialGuidance: a.leadComment || "",
        SubmittedAt: a.submittedAt ? String(a.submittedAt).slice(0, 10) : "",
        UpdatedAt: a.updatedAt ? String(a.updatedAt).slice(0, 10) : ""
      };
    });
    const ws = window.XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [
      { wch: 12 }, { wch: 10 }, { wch: 48 }, { wch: 24 }, { wch: 28 },
      { wch: 30 }, { wch: 30 }, { wch: 22 }, { wch: 22 }, { wch: 20 },
      { wch: 32 }, { wch: 42 }, { wch: 12 }, { wch: 12 }
    ];
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Abstracts_Decisions");
    const stamp = new Date().toISOString().slice(0, 10);
    window.XLSX.writeFile(wb, "LEVMS_" + (bookCode || "AllVolumes") + "_Abstracts_" + stamp + ".xlsx");
  }

  function exportManuscriptsToXlsx(manuscripts, bookCode) {
    if (typeof window.XLSX === "undefined") {
      throw new Error("SheetJS (XLSX) library is unavailable.");
    }
    const rows = (manuscripts || []).map(function (m) {
      const anonFile = (m.activeFiles || []).find(function (f) { return f.category === "ANONYMOUS_MANUSCRIPT"; });
      const activeRevs = (m.reviews || []).filter(function (r) { return r.status !== "WITHDRAWN" && r.status !== "DECLINED_INVITE"; });
      const completedRevs = activeRevs.filter(function (r) { return r.status === "COMPLETED"; });
      const recs = completedRevs.map(function (r) { return r.reviewerName + ": " + (r.recommendation || r.status); }).join(" | ");
      return {
        SubmissionID: m.submissionId,
        BookCode: m.bookCode,
        ChapterTitle: m.chapterTitle,
        CorrespondingAuthor: m.correspondingName || m.correspondingEmail,
        Email: m.correspondingEmail,
        Round: m.currentRound,
        Version: m.currentVersionLabel,
        WordCount: (anonFile && typeof anonFile.wordCount === "number") ? anonFile.wordCount : "",
        FilesUploaded: (m.activeFiles || []).length,
        Status: m.status,
        Deadline: m.deadlineDate || "",
        ActiveReviewers: activeRevs.length,
        CompletedReviews: completedRevs.length,
        ReviewRecommendations: recs
      };
    });
    const ws = window.XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [
      { wch: 12 }, { wch: 10 }, { wch: 48 }, { wch: 24 }, { wch: 28 },
      { wch: 8 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 22 },
      { wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 36 }
    ];
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Manuscripts_Reviews");
    const stamp = new Date().toISOString().slice(0, 10);
    window.XLSX.writeFile(wb, "LEVMS_" + (bookCode || "AllVolumes") + "_Manuscripts_" + stamp + ".xlsx");
  }

  return {
    parseExcelFile: parseExcelFile,
    exportAbstractsToXlsx: exportAbstractsToXlsx,
    exportManuscriptsToXlsx: exportManuscriptsToXlsx
  };
})();
