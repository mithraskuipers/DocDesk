// Builds the final combined document from an ordered list of timeline
// sections. Each section is { fileId, start, end } where start/end are
// null for whole-file sections (always the case for txt/md).
window.Combiner = window.Combiner || {};

window.Combiner.Combine = (function () {

  function rangeOrFull(section, fileEntry) {
    if (section.start == null) return { start: 1, end: fileEntry.totalPages || 1 };
    return { start: section.start, end: section.end };
  }

  // The standard PDF fonts (Helvetica etc.) only support the WinAnsi
  // (Western/Latin) character set. Text pulled from .txt/.doc files can
  // contain other scripts (Cyrillic, CJK, Devanagari, emoji, ...) that
  // this font simply cannot draw, which would otherwise throw and abort
  // the whole build. We swap anything unsupported for "?" and let the
  // caller know so it can surface a note to the user.
  function makeFontSanitizer(font) {
    const cache = new Map();
    let hadUnsupported = false;
    function supported(ch) {
      let ok = cache.get(ch);
      if (ok === undefined) {
        try { font.widthOfTextAtSize(ch, 10); ok = true; }
        catch (e) { ok = false; }
        cache.set(ch, ok);
      }
      return ok;
    }
    function sanitize(text) {
      let out = '';
      for (const ch of String(text || '')) {
        if (supported(ch)) { out += ch; }
        else { out += '?'; hadUnsupported = true; }
      }
      return out;
    }
    sanitize.hadUnsupported = () => hadUnsupported;
    return sanitize;
  }

  function wrapLine(line, font, fontSize, maxWidth) {
    if (!line) return [''];
    const words = line.split(/\s+/).filter(Boolean);
    const lines = [];
    let current = '';
    words.forEach(word => {
      const trial = current ? current + ' ' + word : word;
      if (font.widthOfTextAtSize(trial, fontSize) > maxWidth && current) {
        lines.push(current);
        current = word;
      } else {
        current = trial;
      }
    });
    if (current) lines.push(current);
    return lines.length ? lines : [''];
  }

  function drawTextPages(outDoc, font, text) {
    const pageW = 612, pageH = 792, margin = 54, fontSize = 11, lineHeight = 15;
    const maxWidth = pageW - margin * 2;
    const linesPerPage = Math.floor((pageH - margin * 2) / lineHeight);

    const allLines = [];
    (text || '').split(/\n{2,}/).forEach((block, bi) => {
      if (bi > 0) allLines.push('');
      block.split('\n').forEach(paraLine => {
        allLines.push(...wrapLine(paraLine, font, fontSize, maxWidth));
      });
    });
    if (!allLines.length) allLines.push('');

    for (let i = 0; i < allLines.length; i += linesPerPage) {
      const page = outDoc.addPage([pageW, pageH]);
      const chunk = allLines.slice(i, i + linesPerPage);
      let y = pageH - margin;
      chunk.forEach(line => {
        if (line) page.drawText(line, { x: margin, y, size: fontSize, font });
        y -= lineHeight;
      });
    }
  }

  async function buildPdf(sections, files, onStatus) {
    const { PDFDocument, StandardFonts } = PDFLib;
    const outDoc = await PDFDocument.create();
    const font = await outDoc.embedFont(StandardFonts.Helvetica);
    const sanitize = makeFontSanitizer(font);
    for (let i = 0; i < sections.length; i++) {
      const section = sections[i];
      const fileEntry = files.get(section.fileId);
      onStatus(`Adding ${fileEntry.name} (${i + 1}/${sections.length})…`);
      if (fileEntry.ext === 'pdf' || fileEntry.ext === 'docx') {
        const { start, end } = rangeOrFull(section, fileEntry);
        const srcDoc = await PDFDocument.load(fileEntry.previewBytes);
        const indices = [];
        for (let p = start - 1; p <= end - 1; p++) indices.push(p);
        const copied = await outDoc.copyPages(srcDoc, indices);
        copied.forEach(p => outDoc.addPage(p));
      } else {
        const text = await window.Combiner.Extract.plainText(fileEntry, null, null);
        drawTextPages(outDoc, font, sanitize(text));
      }
    }
    const bytes = await outDoc.save();
    return { bytes, warning: sanitize.hadUnsupported() ? 'Some characters could not be shown in the PDF font and were replaced with "?".' : null };
  }

  async function buildDocx(sections, files, onStatus) {
    const { Document, Packer, Paragraph, PageBreak } = docx;
    const { RichText, Extract } = window.Combiner;
    const children = [];
    for (let i = 0; i < sections.length; i++) {
      const section = sections[i];
      const fileEntry = files.get(section.fileId);
      onStatus(`Adding ${fileEntry.name} (${i + 1}/${sections.length})…`);
      if (i > 0) children.push(new Paragraph({ children: [new PageBreak()] }));

      if (fileEntry.ext === 'docx') {
        const { start, end } = rangeOrFull(section, fileEntry);
        const blocks = Extract.htmlBlocks(fileEntry, start, end);
        children.push(...RichText.fromHtmlBlocks(blocks));
      } else {
        const { start, end } = rangeOrFull(section, fileEntry);
        const text = await Extract.plainText(fileEntry, start, end);
        children.push(...RichText.fromPlainText(text));
      }
    }
    const doc = new Document({ sections: [{ children }] });
    return await Packer.toBlob(doc);
  }

  async function buildTxt(sections, files, onStatus) {
    const parts = [];
    for (let i = 0; i < sections.length; i++) {
      const section = sections[i];
      const fileEntry = files.get(section.fileId);
      onStatus(`Adding ${fileEntry.name} (${i + 1}/${sections.length})…`);
      const { start, end } = rangeOrFull(section, fileEntry);
      const text = await window.Combiner.Extract.plainText(fileEntry, start, end);
      parts.push(text);
    }
    return parts.join('\n\n');
  }

  async function run(format, sections, files, onStatus) {
    onStatus = onStatus || function () {};
    if (format === 'pdf') {
      const { bytes, warning } = await buildPdf(sections, files, onStatus);
      return { data: bytes, mime: 'application/pdf', warning };
    }
    if (format === 'docx') {
      const blob = await buildDocx(sections, files, onStatus);
      return { data: blob, mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
    }
    if (format === 'txt') {
      const text = await buildTxt(sections, files, onStatus);
      return { data: text, mime: 'text/plain' };
    }
    throw new Error('Unknown format: ' + format);
  }

  return { run };
})();
