// Reads a dropped/picked file and normalizes it into a common shape:
//   { id, name, ext, status, error,
//     pdfjsDoc, previewBytes, totalPages,   // pdf & docx
//     pageBlocksHtml,                        // docx only - HTML blocks grouped per page
//     textContent }                          // txt & md only
//
// For .docx we reuse the same trick as the original splitter app: convert
// to HTML with mammoth, paginate it against a Letter-size box, then
// rasterize each page with html2canvas so it can be previewed/paged
// exactly like a PDF. The underlying HTML blocks are kept alongside so a
// combine step can later produce real text/formatting instead of images.
window.Combiner = window.Combiner || {};

window.Combiner.FileLoader = (function () {
  const PAGE_W = 816, PAGE_H = 1056, MARGIN = 72; // 8.5x11in @ 96dpi, 0.75in margins
  const CONTENT_W = PAGE_W - MARGIN * 2;
  const CONTENT_H = PAGE_H - MARGIN * 2;
  let uidCounter = 0;

  function nextId() { return 'f' + (++uidCounter) + '_' + Date.now().toString(36); }

  function extOf(name) {
    const i = name.lastIndexOf('.');
    return i >= 0 ? name.slice(i + 1).toLowerCase() : '';
  }

  // Best-effort text recovery for legacy binary .doc files. Word's old
  // format stores the document body as UTF-16LE text mixed in with binary
  // structure/formatting records. We decode the whole buffer as UTF-16LE,
  // keep only runs of "readable" characters above a minimum length (to
  // filter out binary noise), and join what's left into paragraphs.
  function extractDocText(buffer) {
    const bytes = new Uint8Array(buffer);
    const len = bytes.length - (bytes.length % 2);
    let raw = '';
    for (let i = 0; i < len; i += 2) {
      const code = bytes[i] | (bytes[i + 1] << 8);
      // Word uses 0x0d for paragraph marks in this stream.
      if (code === 0x0d || code === 0x07) raw += '\n';
      else if (code === 0x0a) raw += '\n';
      else if (code >= 0x20 && code <= 0xd7ff) raw += String.fromCharCode(code);
      else raw += '\u0000'; // placeholder for "not readable"
    }

    // Split on the placeholder and keep runs that look like real text.
    const candidates = raw.split('\u0000');
    const goodRunLetters = /[A-Za-z]{2,}/;
    const kept = candidates
      .map(s => s.replace(/[ \t]{2,}/g, ' '))
      .filter(s => s.trim().length >= 2 && goodRunLetters.test(s));

    let text = kept.join('');
    text = text
      .split('\n')
      .map(l => l.replace(/[ \t]+/g, ' ').trim())
      .filter((l, i, arr) => l.length || (i > 0 && arr[i - 1].length))
      .join('\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();

    return text || '(No readable text could be recovered from this .doc file.)';
  }

  async function load(file, onStatus) {
    onStatus = onStatus || function () {};
    const ext = extOf(file.name);
    const entry = { id: nextId(), name: file.name, ext, status: 'loading', error: null };

    try {
      if (ext === 'pdf') {
        const bytes = new Uint8Array(await file.arrayBuffer());
        onStatus('Reading PDF…');
        const doc = await pdfjsLib.getDocument({ data: bytes.slice(0) }).promise;
        entry.pdfjsDoc = doc;
        entry.previewBytes = bytes;
        entry.totalPages = doc.numPages;
      } else if (ext === 'docx') {
        onStatus('Reading document text…');
        const arrayBuffer = await file.arrayBuffer();
        const { value: html } = await mammoth.convertToHtml({ arrayBuffer });

        onStatus('Laying out pages…');
        const pageBlocksHtml = paginate(html);

        const { PDFDocument } = PDFLib;
        const pdfDoc = await PDFDocument.create();
        for (let i = 0; i < pageBlocksHtml.length; i++) {
          onStatus(`Rendering page ${i + 1} of ${pageBlocksHtml.length}…`);
          const imgData = await renderPageToImage(pageBlocksHtml[i]);
          const pngImage = await pdfDoc.embedPng(imgData);
          const page = pdfDoc.addPage([PAGE_W, PAGE_H]);
          page.drawImage(pngImage, { x: 0, y: 0, width: PAGE_W, height: PAGE_H });
        }
        const bytes = await pdfDoc.save();
        const doc = await pdfjsLib.getDocument({ data: bytes.slice(0) }).promise;

        entry.pdfjsDoc = doc;
        entry.previewBytes = bytes;
        entry.totalPages = pageBlocksHtml.length;
        entry.pageBlocksHtml = pageBlocksHtml;
      } else if (ext === 'doc') {
        // Legacy binary Word format. There is no reliable pure-browser
        // parser for the old OLE/CFB .doc structure, so we fall back to a
        // best-effort heuristic: scan the raw bytes for runs of readable
        // text (the format stores most of its text as UTF-16LE) and stitch
        // them back together. This recovers the words in most simple
        // documents but drops all formatting/tables/images, and can be
        // noisy on complex files. We treat it like .txt from here on
        // (whole-file only, no page ranges).
        onStatus('Extracting text (basic .doc support)…');
        const buffer = await file.arrayBuffer();
        entry.textContent = extractDocText(buffer);
        entry.note = 'Basic text extraction - formatting not preserved';
      } else if (ext === 'txt' || ext === 'md') {
        // Markdown is treated as plain text end-to-end - no special
        // parsing, same "whole file only" handling as .txt.
        onStatus('Reading text…');
        entry.textContent = await file.text();
      } else {
        throw new Error('Unsupported file type: .' + ext);
      }
      entry.status = 'ready';
    } catch (err) {
      console.error(err);
      entry.status = 'error';
      entry.error = err.message;
    }
    return entry;
  }

  // Greedily groups the document's block-level elements into pages by
  // measuring their rendered height against the available content height.
  function paginate(html) {
    const measure = document.createElement('div');
    measure.style.cssText = `position:fixed;left:-9999px;top:0;width:${CONTENT_W}px;font-family:Georgia,serif;font-size:15px;line-height:1.6;`;
    measure.innerHTML = html || '<p></p>';
    document.body.appendChild(measure);
    const blocks = Array.from(measure.children.length ? measure.children : [measure]);
    const heights = blocks.map(b => b.getBoundingClientRect().height);
    document.body.removeChild(measure);

    const pages = [];
    let current = [], currentH = 0;
    blocks.forEach((b, i) => {
      const h = heights[i] || 0;
      if (currentH + h > CONTENT_H && current.length) {
        pages.push(current);
        current = [];
        currentH = 0;
      }
      current.push(b.outerHTML);
      currentH += h;
    });
    if (current.length) pages.push(current);
    if (!pages.length) pages.push(['<p></p>']);
    return pages;
  }

  async function renderPageToImage(blocksHtml) {
    const pageDiv = document.createElement('div');
    pageDiv.style.cssText = `position:fixed;left:-9999px;top:0;width:${PAGE_W}px;height:${PAGE_H}px;box-sizing:border-box;padding:${MARGIN}px;background:#fff;font-family:Georgia,serif;font-size:15px;line-height:1.6;color:#111;`;
    pageDiv.innerHTML = blocksHtml.join('');
    document.body.appendChild(pageDiv);
    const canvas = await html2canvas(pageDiv, { width: PAGE_W, height: PAGE_H, scale: 2, useCORS: true });
    document.body.removeChild(pageDiv);
    return canvas.toDataURL('image/png');
  }

  return { load, extOf };
})();
