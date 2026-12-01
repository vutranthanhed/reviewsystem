/**
 * LEVMS v2.3 — Smart .xlsx Parser, Multi-Author (`Author 1..N`) Grouper,
 * Auto-Schema Field Creator, Duplicate Detector & Template Generator (`SheetJS`)
 */
window.LevmsExcelImporter = {
  AUTHOR_SLOT_REGEX: /^author\s*(\d+)\s*(name|full\s*name|email|e-mail|affiliation|institution|bio|biography|orcid)/i,
  IGNORED_META_HEADERS: /^(timestamp|submission\s*date|submitted\s*at|score|id|row)$/i,

  /**
   * Parses the first worksheet of an `.xlsx` / `.xls` / `.csv` file.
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

    // Deduplicate identical header names if present
    const seen = {};
    const headers = matrix[0].map((h, i) => {
      let base = String(h || '').trim() || ('Column_' + (i + 1));
      if (seen[base]) {
        seen[base] += 1;
        base = base + ' (' + seen[base] + ')';
      } else {
        seen[base] = 1;
      }
      return base;
    });

    const rawRows = [];
    for (let r = 1; r < matrix.length; r++) {
      const rowArr = matrix[r];
      const hasAnyText = rowArr.some(cell => String(cell || '').trim() !== '');
      if (!hasAnyText) continue;

      const obj = { _excelRowNum: r + 1 };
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
   * Analyzes spreadsheet headers against the book's existing `abstractSchema`:
   * 1. Matches Anchor columns (`Chapter Title`, `Corresponding Author Name`, `Corresponding Author Email`).
   * 2. Detects repeating `Author 1..N (Name / Email / Affiliation / Bio / ORCID)` columns.
   * 3. Matches existing `f_xxxx` schema fields by label similarity.
   * 4. Lists remaining substantive columns (e.g., `Paper Type`, `Background`, `Tension(s) Addressed`,
   *    `Central Question(s)`, `Main Argument`, `Research Design`, `References`) as `autoCreateCandidates`.
   */
  analyzeSpreadsheet(excelHeaders, rawRows, currentSchema = []) {
    const activeSchema = (currentSchema || []).filter(f => f && !f.archived && f.type !== 'section_header');

    // 1. Detect repeating `Author 1..N` columns first so they don't pollute anchor/custom matches
    const authorSlots = {}; // { "1": { nameCol, emailCol, affCol, bioCol, orcidCol } }
    const authorHeaderSet = new Set();

    excelHeaders.forEach(h => {
      const m = h.match(this.AUTHOR_SLOT_REGEX);
      if (!m) return;
      const slotNum = m[1];
      const subKind = m[2].toLowerCase();
      if (!authorSlots[slotNum]) authorSlots[slotNum] = {};
      if (subKind.includes('name')) authorSlots[slotNum].nameCol = h;
      else if (subKind.includes('mail')) authorSlots[slotNum].emailCol = h;
      else if (subKind.includes('affil') || subKind.includes('instit')) authorSlots[slotNum].affCol = h;
      else if (subKind.includes('bio')) authorSlots[slotNum].bioCol = h;
      else if (subKind.includes('orcid')) authorSlots[slotNum].orcidCol = h;
      authorHeaderSet.add(h);
    });

    const detectedAuthorNums = Object.keys(authorSlots).sort((a, b) => Number(a) - Number(b));
    const hasMultiAuthorColumns = detectedAuthorNums.length > 0;

    // 2. Match Anchor Fields from non-Author-slot headers (with Author 1 fallback if needed)
    const nonAuthorHeaders = excelHeaders.filter(h => !authorHeaderSet.has(h));
    const findAnchor = (keywords) => {
      for (const h of nonAuthorHeaders) {
        const lower = h.toLowerCase();
        if (keywords.some(k => lower.includes(k))) return h;
      }
      return '';
    };

    const chapterTitleCol = findAnchor(['chapter title', 'proposed title', 'paper title', 'manuscript title', 'title', 'tiêu đề']);
    const corrNameCol = findAnchor(['corresponding author', 'corr author', 'contact author', 'submitter name', 'author name', 'full name', 'tác giả']) ||
      (authorSlots['1'] && authorSlots['1'].nameCol) || '';
    const corrEmailCol = findAnchor(['corresponding email', 'corresponding author email', 'contact email', 'email', 'e-mail']) ||
      (authorSlots['1'] && authorSlots['1'].emailCol) || '';

    const usedHeaders = new Set([chapterTitleCol, corrNameCol, corrEmailCol].filter(Boolean));
    authorHeaderSet.forEach(h => usedHeaders.add(h));

    // 3. Match existing `f_xxxx` fields in the volume schema
    const customMap = {};
    activeSchema.forEach(field => {
      const fl = field.label.toLowerCase().trim();
      const match = nonAuthorHeaders.find(h => {
        if (usedHeaders.has(h)) return false;
        const hl = h.toLowerCase().trim();
        return hl === fl || (hl.length > 4 && (fl.includes(hl) || hl.includes(fl)));
      });
      customMap[field.id] = match || '';
      if (match) usedHeaders.add(match);
    });

    // Identify target fields for grouped Author 1..N output (reuse existing Bio / Co-Author fields if present, else auto-create)
    const existingContributorsField = activeSchema.find(f => /co-author|contributor|authors & affil/i.test(f.label));
    const existingBiosField = activeSchema.find(f => /\bbio/i.test(f.label));

    // 4. Collect remaining substantive columns to auto-create in `Abstract_Schema_JSON`
    const autoCreateFields = [];
    nonAuthorHeaders.forEach(h => {
      if (usedHeaders.has(h)) return;
      if (this.IGNORED_META_HEADERS.test(h.trim())) return;

      // Infer `short_text` vs `long_text` from sample cell lengths in `rawRows`
      let maxLen = 0;
      let hasNewline = false;
      (rawRows || []).forEach(r => {
        const v = String(r[h] || '');
        if (v.length > maxLen) maxLen = v.length;
        if (v.includes('\n')) hasNewline = true;
      });
      const inferredType = (maxLen > 120 || hasNewline) ? 'long_text' : 'short_text';

      autoCreateFields.push({
        excelHeader: h,
        include: true,
        id: window.LevmsApi.generateImmutableFieldId(),
        label: h,
        type: inferredType
      });
    });

    // 5. Detect duplicate `(corrEmail + chapterTitle)` rows in the spreadsheet
    const seenKeys = new Set();
    const duplicateRowNumbers = [];
    (rawRows || []).forEach(r => {
      const em = corrEmailCol ? String(r[corrEmailCol] || '').trim().toLowerCase() : '';
      const ti = chapterTitleCol ? String(r[chapterTitleCol] || '').trim().toLowerCase() : '';
      if (!em && !ti) return;
      const key = em + '||' + ti;
      if (seenKeys.has(key)) {
        duplicateRowNumbers.push(r._excelRowNum);
      } else {
        seenKeys.add(key);
      }
    });

    return {
      columnMap: {
        chapterTitle: chapterTitleCol,
        corrAuthorName: corrNameCol,
        corrAuthorEmail: corrEmailCol,
        custom: customMap
      },
      authorGrouping: {
        detected: hasMultiAuthorColumns,
        enabled: hasMultiAuthorColumns,
        slotNumbers: detectedAuthorNums,
        slots: authorSlots,
        contributorsFieldId: existingContributorsField ? existingContributorsField.id : window.LevmsApi.generateImmutableFieldId(),
        contributorsFieldExists: Boolean(existingContributorsField),
        biosFieldId: existingBiosField ? existingBiosField.id : window.LevmsApi.generateImmutableFieldId(),
        biosFieldExists: Boolean(existingBiosField)
      },
      autoCreateFields: autoCreateFields,
      duplicateRowNumbers: duplicateRowNumbers
    };
  },

  /**
   * Builds:
   * 1. `updatedSchema` (if new `f_xxxx` fields or grouped Author fields need to be appended to `Abstract_Schema_JSON`)
   * 2. `schemaChanged` boolean
   * 3. `batchRows` ready for `importAbstractsBatch`
   */
  prepareSmartImport({ rawRows, currentSchema, columnMap, authorGrouping, autoCreateFields, skipDuplicates }) {
    if (!columnMap.chapterTitle || !columnMap.corrAuthorName || !columnMap.corrAuthorEmail) {
      throw new Error('Please map Chapter Title, Corresponding Author Name, and Corresponding Author Email.');
    }

    const nextSchema = JSON.parse(JSON.stringify(currentSchema || []));
    let schemaChanged = false;

    const ensureSchemaField = (id, label, type, helper = '') => {
      const existing = nextSchema.find(f => f.id === id);
      if (existing) {
        if (existing.archived) {
          existing.archived = false;
          schemaChanged = true;
        }
        return;
      }
      nextSchema.push({
        id: id,
        type: type,
        label: label,
        helper: helper,
        required: false,
        options: [],
        archived: false
      });
      schemaChanged = true;
    };

    // A. Register grouped `Author 1..N` target fields if enabled
    const hasAnyBioCol = authorGrouping && authorGrouping.detected &&
      authorGrouping.slotNumbers.some(n => Boolean(authorGrouping.slots[n].bioCol));

    if (authorGrouping && authorGrouping.detected && authorGrouping.enabled) {
      ensureSchemaField(
        authorGrouping.contributorsFieldId,
        'Contributors & Affiliations',
        'long_text',
        'All chapter authors, emails, and institutional affiliations'
      );
      if (hasAnyBioCol) {
        ensureSchemaField(
          authorGrouping.biosFieldId,
          'Author Biographies',
          'long_text',
          'Short biographical notes for each contributor'
        );
      }
    }

    // B. Register checked auto-created columns from Excel headers (preserving exact spreadsheet column order)
    const activeAutoFields = (autoCreateFields || []).filter(af => af && af.include && af.label.trim());
    activeAutoFields.forEach(af => {
      ensureSchemaField(af.id, af.label.trim(), af.type || 'long_text', '');
    });

    // C. Archive unused default placeholder fields if this book has 0 prior abstracts and none were mapped
    //    (keeps the portal view clean so unmapped default placeholders don't show blank "—" boxes)
    nextSchema.forEach(f => {
      if (f.type === 'section_header' || f.archived) return;
      const isMapped = Boolean(columnMap.custom && columnMap.custom[f.id]);
      const isAutoCreated = activeAutoFields.some(af => af.id === f.id);
      const isAuthorTarget = authorGrouping && authorGrouping.enabled &&
        (f.id === authorGrouping.contributorsFieldId || f.id === authorGrouping.biosFieldId);
      if (!isMapped && !isAutoCreated && !isAuthorTarget) {
        f._unmappedInThisImport = true;
      }
    });

    // D. Transform spreadsheet rows
    const maxChars = window.LEVMS_CONFIG.LIMITS.CUSTOM_FIELD_MAX;
    const seenKeys = new Set();
    const batchRows = [];

    for (let i = 0; i < rawRows.length; i++) {
      const row = rawRows[i];
      const title = String(row[columnMap.chapterTitle] || '').trim();
      let corrName = String(row[columnMap.corrAuthorName] || '').trim();
      const corrEmail = String(row[columnMap.corrAuthorEmail] || '').trim().toLowerCase();

      // Clean common Google Form parenthetical annotations in name cell if email is separate
      if (!title && !corrEmail) continue;

      const dedupKey = corrEmail + '||' + title.toLowerCase();
      if (skipDuplicates && seenKeys.has(dedupKey)) {
        continue;
      }
      seenKeys.add(dedupKey);

      const customFields = {};

      // 1. Mapped existing fields
      Object.keys(columnMap.custom || {}).forEach(fid => {
        const col = columnMap.custom[fid];
        if (col && row[col] !== undefined) {
          customFields[fid] = String(row[col] || '').trim().slice(0, maxChars);
        }
      });

      // 2. Auto-created Excel columns
      activeAutoFields.forEach(af => {
        customFields[af.id] = String(row[af.excelHeader] || '').trim().slice(0, maxChars);
      });

      // 3. Grouped `Author 1..N` Contributors & Biographies
      if (authorGrouping && authorGrouping.detected && authorGrouping.enabled) {
        const contribLines = [];
        const bioBlocks = [];

        authorGrouping.slotNumbers.forEach(slotNum => {
          const s = authorGrouping.slots[slotNum] || {};
          const aName = s.nameCol ? String(row[s.nameCol] || '').trim() : '';
          const aEmail = s.emailCol ? String(row[s.emailCol] || '').trim() : '';
          const aAff = s.affCol ? String(row[s.affCol] || '').trim() : '';
          const aOrcid = s.orcidCol ? String(row[s.orcidCol] || '').trim() : '';
          const aBio = s.bioCol ? String(row[s.bioCol] || '').trim() : '';

          if (!aName && !aEmail && !aAff && !aBio) return;

          const parts = [];
          parts.push('Author ' + slotNum + ': ' + (aName || 'Unnamed'));
          if (aAff) parts.push(aAff);
          if (aEmail) parts.push('<' + aEmail + '>');
          if (aOrcid) parts.push('ORCID: ' + aOrcid);
          contribLines.push(parts.join(' — '));

          if (aBio) {
            bioBlocks.push('[' + (aName || ('Author ' + slotNum)) + ']\n' + aBio);
          }
        });

        if (contribLines.length > 0) {
          customFields[authorGrouping.contributorsFieldId] = contribLines.join('\n').slice(0, maxChars);
        }
        if (hasAnyBioCol && bioBlocks.length > 0) {
          customFields[authorGrouping.biosFieldId] = bioBlocks.join('\n\n').slice(0, maxChars);
        }
      }

      batchRows.push({
        rowNumber: row._excelRowNum || (i + 2),
        chapterTitle: title,
        corrAuthorName: corrName,
        corrAuthorEmail: corrEmail,
        customFields: customFields
      });
    }

    return {
      updatedSchema: nextSchema,
      schemaChanged: schemaChanged,
      batchRows: batchRows
    };
  },

  /**
   * Generates and downloads a clean `.xlsx` Abstract Import Template matching the book's active schema.
   */
  downloadBookAbstractTemplate(book) {
    if (typeof window.XLSX === 'undefined') {
      throw new Error('SheetJS library is still loading. Please try again in 2 seconds.');
    }
    const activeFields = ((book && book.abstractSchema) || [])
      .filter(f => f && !f.archived && f.type !== 'section_header');

    const headers = [
      'Corresponding Author Name',
      'Corresponding Author Email',
      'Chapter Title',
      ...activeFields.map(f => f.label)
    ];

    const sampleRow = [
      'Dr. Nguyen Van A',
      'nguyenvana@university.edu.vn',
      'Sample Proposed Chapter Title',
      ...activeFields.map(f => f.helper || ('Enter ' + f.label))
    ];

    const ws = window.XLSX.utils.aoa_to_sheet([headers, sampleRow]);
    ws['!cols'] = headers.map(h => ({ wch: Math.max(22, Math.min(42, h.length + 6)) }));

    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, 'Abstracts_Import_Template');
    const code = (book && book.bookCode) ? book.bookCode : 'VOLUME';
    window.XLSX.writeFile(wb, code + '_Abstract_Import_Template.xlsx');
  }
};
