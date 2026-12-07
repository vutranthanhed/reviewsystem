/**
 * LEVMS v2.3 — Approach B Excel (.xlsx) Abstract Batch Importer
 * Auto-maps anchor headers and preserves extra columns inside customFields.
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

  function matchAnchorField(rawHeader) {
    const norm = normalizeHeader(rawHeader);
    const keys = Object.keys(ANCHOR_ALIASES);
    for (let i = 0; i < keys.length; i++) {
      const field = keys[i];
      if (ANCHOR_ALIASES[field].indexOf(norm) !== -1) return field;
    }
    return null;
  }

  async function parseExcelFile(file) {
    if (!file) throw new Error("Please select an .xlsx spreadsheet file.");
    if (typeof window.XLSX === "undefined") {
      throw new Error("SheetJS (XLSX) library failed to load. Check internet connection.");
    }

    const buf = await file.arrayBuffer();
    const wb = window.XLSX.read(buf, { type: "array" });

    // Prefer 'Abstracts_Import' tab if present; otherwise use first worksheet
    const targetSheetName = wb.SheetNames.indexOf("Abstracts_Import") !== -1
      ? "Abstracts_Import"
      : wb.SheetNames[0];
    const sheet = wb.Sheets[targetSheetName];
    const rawRows = window.XLSX.utils.sheet_to_json(sheet, { defval: "" });

    const validRows = [];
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

      if (!hasAnyContent) return; // silently ignore trailing styled blank rows

      if (!mapped.correspondingEmail || mapped.correspondingEmail.indexOf("@") === -1 || !mapped.chapterTitle || !mapped.abstractText) {
        skippedRows.push({
          excelRow: idx + 2,
          chapterTitle: mapped.chapterTitle || "(Missing Title)",
          reason: "Requires valid CorrespondingEmail, ChapterTitle, and AbstractText"
        });
      } else {
        if (!mapped.correspondingName) mapped.correspondingName = mapped.correspondingEmail;
        validRows.push(mapped);
      }
    });

    return {
      sheetName: targetSheetName,
      validRows: validRows,
      skippedRows: skippedRows
    };
  }

  return { parseExcelFile: parseExcelFile };
})();
