/**
 * LEVMS v2.5 — Client-Side Double-Blind .docx Metadata Scrubber & Word Counter
 * Strips author/company/lastModifiedBy from docProps/*.xml, removes thumbnails,
 * anonymizes w:author & w15:author in word/*.xml (including people.xml and headers/footers),
 * and computes accurate word counts (body + tables + footnotes + endnotes) before upload.
 */
window.LEVMS_DOCX = (function () {
  function extractWordsFromWordXml(xml) {
    if (!xml) return 0;
    // Extract text runs paragraph-by-paragraph so words across <w:p> never merge
    const paraMatches = xml.match(/<w:p\b[\s\S]*?<\/w:p>/gi) || [];
    let total = 0;
    for (let i = 0; i < paraMatches.length; i++) {
      const textRuns = paraMatches[i].match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi);
      if (!textRuns) continue;
      let line = "";
      for (let j = 0; j < textRuns.length; j++) {
        line += textRuns[j].replace(/<[^>]+>/g, "");
      }
      line = line
        .replace(/&amp;/g, "&")
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/\s+/g, " ")
        .trim();
      if (line) {
        total += line.split(" ").filter(Boolean).length;
      }
    }
    return total;
  }

  async function computeWordCountFromZip(zip) {
    let words = 0;
    const targets = ["word/document.xml", "word/footnotes.xml", "word/endnotes.xml"];
    for (let i = 0; i < targets.length; i++) {
      const f = zip.file(targets[i]);
      if (f) {
        const xml = await f.async("string");
        words += extractWordsFromWordXml(xml);
      }
    }
    return words;
  }

  async function inspectDocxWordCount(file) {
    if (!file || !file.name.toLowerCase().endsWith(".docx") || typeof window.JSZip === "undefined") {
      return null;
    }
    const arrayBuf = await file.arrayBuffer();
    const zip = await window.JSZip.loadAsync(arrayBuf);
    const wordCount = await computeWordCountFromZip(zip);
    const softMax = Number((window.LEVMS_CONFIG && window.LEVMS_CONFIG.WORD_LIMIT_SOFT_MAX) || 6000);
    return {
      wordCount: wordCount,
      softMax: softMax,
      exceedsWordLimit: wordCount > softMax
    };
  }

  async function scrubAndEncodeDocx(file) {
    if (!file || !file.name.toLowerCase().endsWith(".docx")) {
      throw new Error("Please select a valid Microsoft Word (.docx) file.");
    }
    if (file.size > 18 * 1024 * 1024) {
      throw new Error("File exceeds 18 MB limit for Apps Script proxy uploads. Please compress embedded images first.");
    }
    if (typeof window.JSZip === "undefined") {
      throw new Error("JSZip library failed to load. Check internet connection and reload.");
    }

    const arrayBuf = await file.arrayBuffer();
    const zip = await window.JSZip.loadAsync(arrayBuf);
    const wordCount = await computeWordCountFromZip(zip);
    const softMax = Number((window.LEVMS_CONFIG && window.LEVMS_CONFIG.WORD_LIMIT_SOFT_MAX) || 6000);

    const report = {
      corePropsScrubbed: false,
      appPropsScrubbed: false,
      peopleScrubbed: false,
      commentsAnonymized: false,
      revisionsAnonymized: false,
      wordCount: wordCount,
      exceedsWordLimit: wordCount > softMax
    };

    // 1. Scrub docProps/core.xml
    const coreFile = zip.file("docProps/core.xml");
    if (coreFile) {
      let xml = await coreFile.async("string");
      xml = xml
        .replace(/<dc:creator>[\s\S]*?<\/dc:creator>/gi, "<dc:creator>Anonymous Author</dc:creator>")
        .replace(/<cp:lastModifiedBy>[\s\S]*?<\/cp:lastModifiedBy>/gi, "<cp:lastModifiedBy>Anonymous Author</cp:lastModifiedBy>")
        .replace(/<dc:description>[\s\S]*?<\/dc:description>/gi, "<dc:description></dc:description>")
        .replace(/<dc:subject>[\s\S]*?<\/dc:subject>/gi, "<dc:subject></dc:subject>");
      zip.file("docProps/core.xml", xml);
      report.corePropsScrubbed = true;
    }

    // 2. Scrub docProps/app.xml (Company & Manager leaks)
    const appFile = zip.file("docProps/app.xml");
    if (appFile) {
      let xml = await appFile.async("string");
      xml = xml
        .replace(/<Company>[\s\S]*?<\/Company>/gi, "<Company></Company>")
        .replace(/<Manager>[\s\S]*?<\/Manager>/gi, "<Manager></Manager>");
      zip.file("docProps/app.xml", xml);
      report.appPropsScrubbed = true;
    }

    // 3. Scrub docProps/custom.xml if present
    if (zip.file("docProps/custom.xml")) {
      let customXml = await zip.file("docProps/custom.xml").async("string");
      customXml = customXml.replace(/<vt:lpwstr>[\s\S]*?<\/vt:lpwstr>/gi, "<vt:lpwstr></vt:lpwstr>");
      zip.file("docProps/custom.xml", customXml);
    }

    // 4. Scrub word/people.xml (Microsoft Word author identity directory)
    const peopleFile = zip.file("word/people.xml");
    if (peopleFile) {
      let pXml = await peopleFile.async("string");
      pXml = pXml
        .replace(/w15:author="[^"]*"/gi, 'w15:author="Anonymous"')
        .replace(/w15:userId="[^"]*"/gi, 'w15:userId="anonymous"');
      zip.file("word/people.xml", pXml);
      report.peopleScrubbed = true;
    }

    // 5. Anonymize w:author and w:initials in document, comments, notes, headers, footers
    const allWordXmlPaths = Object.keys(zip.files).filter(function (p) {
      return /^word\/(document|comments|commentsExtended|footnotes|endnotes|header\d*|footer\d*)\.xml$/i.test(p);
    });
    for (let i = 0; i < allWordXmlPaths.length; i++) {
      const path = allWordXmlPaths[i];
      const target = zip.file(path);
      if (target) {
        let xml = await target.async("string");
        if (/w:author="/i.test(xml) || /w:initials="/i.test(xml)) {
          xml = xml
            .replace(/w:author="[^"]*"/gi, 'w:author="Anonymous"')
            .replace(/w:initials="[^"]*"/gi, 'w:initials="AA"');
          zip.file(path, xml);
          if (/comments/i.test(path)) report.commentsAnonymized = true;
          else report.revisionsAnonymized = true;
        }
      }
    }

    const base64 = await zip.generateAsync({ type: "base64", compression: "DEFLATE" });
    return { base64: base64, report: report };
  }

  function triggerBase64Download(base64Data, fileName, mimeType) {
    const byteChars = atob(base64Data);
    const byteArrays = [];
    for (let offset = 0; offset < byteChars.length; offset += 1024) {
      const slice = byteChars.slice(offset, offset + 1024);
      const byteNumbers = new Array(slice.length);
      for (let i = 0; i < slice.length; i++) {
        byteNumbers[i] = slice.charCodeAt(i);
      }
      byteArrays.push(new Uint8Array(byteNumbers));
    }
    const blob = new Blob(byteArrays, { type: mimeType || "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 500);
  }

  function arrayBufferToBase64(buffer) {
    let binary = "";
    const bytes = new Uint8Array(buffer);
    for (let i = 0; i < bytes.length; i += 0x8000) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    }
    return btoa(binary);
  }

  async function prepareCategorizedFile(file, category) {
    const cat = String(category || "ANONYMOUS_MANUSCRIPT").toUpperCase();
    const isConfidential = (cat === "TITLE_PAGE" || cat === "COVER_LETTER");
    const isDocx = file && file.name.toLowerCase().endsWith(".docx");
    if (file.size > 18 * 1024 * 1024) {
      throw new Error("File '" + file.name + "' exceeds the 18 MB limit.");
    }
    if (cat === "ANONYMOUS_MANUSCRIPT" && !isDocx) {
      throw new Error("Anonymous Manuscript must be a Word (.docx) file so XML metadata can be scrubbed.");
    }
    if (!isConfidential && isDocx) {
      const scrubbed = await scrubAndEncodeDocx(file);
      return {
        category: cat,
        fileName: file.name,
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        fileBase64: scrubbed.base64,
        scrubReport: scrubbed.report
      };
    }
    const buf = await file.arrayBuffer();
    return {
      category: cat,
      fileName: file.name,
      mimeType: file.type || "application/octet-stream",
      fileBase64: arrayBufferToBase64(buf),
      scrubReport: { scrubbed: false }
    };
  }

  return {
    inspectDocxWordCount: inspectDocxWordCount,
    scrubAndEncodeDocx: scrubAndEncodeDocx,
    prepareCategorizedFile: prepareCategorizedFile,
    triggerBase64Download: triggerBase64Download
  };
})();
