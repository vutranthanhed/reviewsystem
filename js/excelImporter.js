/**
 * LEVMS v2.1 — Client-Side .xlsx Bulk Abstract Parser & Immutable Column Mapper (`SheetJS`)
 */
window.LevmsExcelImporter = {
  /**
   * Parses the first worksheet of an `.xlsx` / `.xls` / `.csv` file.
   * @param {File} file
   * @returns {Promise<{headers: string[], rawRows: Object[]}>}
   */
  async parseSpreadsheet(file) {
    if (!file) throw new Error('Please choose an Excel (.xlsx) file.');
    if (typeof window.XLSX === 'undefined') {
      throw new Error('SheetJS library is still loading. Please wait 2 seconds and try again.');
    }

    const buffer = await file.arrayBuffer();
    const workbook = window.XLSX.read(buffer, { type: 'array' });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) {
      throw new Error('No worksheets found in the uploaded file.');
    }

    const sheet = workbook.Sheets[firstSheetName];
    const matrix = window.XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    if (!matrix || matrix.length < 2) {
      throw new Error('Spreadsheet must contain a header row and at least one data row.');
    }

    const headers = matrix[0].map((h, i) => String(h || '').trim() || ('Column_' + (i + 1)));
    const rawRows = [];

    for (let r = 1; r < matrix.length; r++) {
      const rowArr = matrix[r];
      const hasAnyText = rowArr.some(cell => String(cell || '').trim() !== '');
      if (!hasAnyText) continue;

      const obj = {};
      headers.forEach((colName, cIdx) => {
        obj[colName] = String(rowArr[cIdx] == null ? '' : rowArr[cIdx]).trim();
      });
      rawRows.push(obj);
    }

    if (rawRows.length === 0) {
      throw new Error('All rows below the header row appear empty.');
    }

    return { headers: headers, rawRows: rawRows };
  },

  /**
   * Auto-guesses spreadsheet column names for Anchor Fields + active `f_xxxx` custom fields.
   */
  suggestColumnMap(excelHeaders, customSchema = []) {
    const findMatch = (keywords) => {
      for (const h of excelHeaders) {
        const lower = h.toLowerCase();
        if (keywords.some(k => lower.includes(k))) return h;
      }
      return '';
    };

    const map = {
      chapterTitle: findMatch(['chapter title', 'title', 'paper title', 'tiêu đề']),
      corrAuthorName: findMatch(['corresponding author', 'author name', 'full name', 'name', 'tác giả']),
      corrAuthorEmail: findMatch(['email', 'e-mail']),
      custom: {}
    };

    customSchema
      .filter(f => f && !f.archived && f.type !== 'section_header')
      .forEach(field => {
        const labelLower = field.label.toLowerCase();
        const exactOrClose = excelHeaders.find(h => {
          const hl = h.toLowerCase();
          return hl === labelLower || labelLower.includes(hl) || hl.includes(labelLower);
        });
        map.custom[field.id] = exactOrClose || '';
      });

    return map;
  },

  /**
   * Transforms raw spreadsheet rows into the backend `importAbstractsBatch` payload.
   */
  buildBatchRows(rawRows, columnMap) {
    if (!columnMap.chapterTitle || !columnMap.corrAuthorName || !columnMap.corrAuthorEmail) {
      throw new Error('Please map Chapter Title, Corresponding Author Name, and Corresponding Author Email.');
    }

    return rawRows.map((row, idx) => {
      const customFields = {};
      Object.keys(columnMap.custom || {}).forEach(fieldId => {
        const colName = columnMap.custom[fieldId];
        if (colName) {
          customFields[fieldId] = String(row[colName] || '').slice(0, window.LEVMS_CONFIG.LIMITS.CUSTOM_FIELD_MAX);
        }
      });

      return {
        rowNumber: idx + 2,
        chapterTitle: String(row[columnMap.chapterTitle] || '').trim(),
        corrAuthorName: String(row[columnMap.corrAuthorName] || '').trim(),
        corrAuthorEmail: String(row[columnMap.corrAuthorEmail] || '').trim().toLowerCase(),
        customFields: customFields
      };
    });
  }
};
