/**
 * LEVMS v2.1 — Deep Client-Side OOXML .docx Scrubber (`JSZip`)
 * Matches Server Allowlist (`["Author", "Reviewer", ""]` and `["A", "R", ""]`).
 * Scrubs: docProps/core.xml, docProps/app.xml, docProps/custom.xml,
 * word/people.xml, and ALL word/*.xml parts (document, comments*, headers, footers, footnotes, endnotes).
 */
window.LevmsDocxScrubber = {
  /**
   * Inspects and scrubs a `.docx` File in browser memory.
   * @param {File} file - Browser File object
   * @param {'Author'|'Reviewer'} roleLabel - Placeholder written to author attributes
   * @returns {Promise<{base64: string, hadTrackedOrComments: boolean, scrubbedPartsCount: number}>}
   */
  async scrubFileToBase64(file, roleLabel = 'Author') {
    if (!file) throw new Error('No file selected.');
    if (!/\.docx$/i.test(file.name)) {
      throw new Error('Only Microsoft Word (.docx) files are accepted.');
    }
    if (file.size > window.LEVMS_CONFIG.LIMITS.MAX_FILE_BYTES) {
      throw new Error('File "' + file.name + '" exceeds the 15 MB maximum upload size.');
    }
    if (typeof window.JSZip === 'undefined') {
      throw new Error('JSZip library is still loading. Please wait 2 seconds and try again.');
    }

    const roleInitial = roleLabel === 'Reviewer' ? 'R' : 'A';
    const arrayBuffer = await file.arrayBuffer();

    let zip;
    try {
      zip = await window.JSZip.loadAsync(arrayBuffer);
    } catch (e) {
      throw new Error('"' + file.name + '" is not a valid .docx archive.');
    }

    if (!zip.file('word/document.xml')) {
      throw new Error('"' + file.name + '" is missing word/document.xml and is not a valid Word document.');
    }

    let hadTrackedOrComments = false;
    let scrubbedPartsCount = 0;

    const partNames = Object.keys(zip.files);

    for (const partName of partNames) {
      const zipEntry = zip.files[partName];
      if (!zipEntry || zipEntry.dir) continue;

      if (partName === 'docProps/core.xml') {
        let xml = await zipEntry.async('string');
        xml = this._emptyTagContents(xml, ['dc:creator', 'cp:lastModifiedBy', 'dc:description', 'cp:keywords']);
        zip.file(partName, xml);
        scrubbedPartsCount++;
      } else if (partName === 'docProps/app.xml') {
        let xml = await zipEntry.async('string');
        xml = this._emptyTagContents(xml, ['Company', 'Manager']);
        zip.file(partName, xml);
        scrubbedPartsCount++;
      } else if (partName === 'docProps/custom.xml') {
        let xml = await zipEntry.async('string');
        // Empty all `<vt:...>` value nodes inside custom properties while preserving valid XML structure
        xml = xml.replace(/(<vt:[a-zA-Z0-9]+(?:\s[^>]*)?>)[\s\S]*?(<\/vt:[a-zA-Z0-9]+>)/gi, '$1$2');
        zip.file(partName, xml);
        scrubbedPartsCount++;
      } else if (partName === 'word/people.xml') {
        let xml = await zipEntry.async('string');
        xml = this._replaceAttributeValues(xml, ['w15:author', 'w15:userId', 'w15:providerId'], roleLabel);
        zip.file(partName, xml);
        scrubbedPartsCount++;
      } else if (/^word\/.*\.xml$/i.test(partName)) {
        let xml = await zipEntry.async('string');

        if (/<w:(ins|del|commentRangeStart|rPrChange|pPrChange|sectPrChange)\b/i.test(xml)) {
          hadTrackedOrComments = true;
        }

        const updated = this._replaceAttributeValues(
          this._replaceAttributeValues(xml, ['w:author', 'w15:author'], roleLabel),
          ['w:initials'],
          roleInitial
        );

        if (updated !== xml) {
          zip.file(partName, updated);
          scrubbedPartsCount++;
        }
      }
    }

    const base64 = await zip.generateAsync({
      type: 'base64',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });

    return {
      base64: base64,
      hadTrackedOrComments: hadTrackedOrComments,
      scrubbedPartsCount: scrubbedPartsCount
    };
  },

  _emptyTagContents(xml, tags) {
    let out = xml;
    for (const tag of tags) {
      const escaped = tag.replace(':', '\\:');
      // Replace non-self-closing `<tag ...>content</tag>` with `<tag ...></tag>`
      const re = new RegExp('(<' + escaped + '(?:\\s[^/>]*)?>)[\\s\\S]*?(<\\/' + escaped + '>)', 'gi');
      out = out.replace(re, '$1$2');
    }
    return out;
  },

  _replaceAttributeValues(xml, attrs, replacement) {
    let out = xml;
    for (const attr of attrs) {
      const escaped = attr.replace(':', '\\:');
      const re = new RegExp('(\\s' + escaped + '\\s*=\\s*)"[^"]*"', 'gi');
      out = out.replace(re, '$1"' + replacement + '"');
    }
    return out;
  }
};
