// Owns the thumbnail rail and main page preview for whichever file/pdf is
// currently selected. Takes an already-loaded FileLoader entry (which
// carries its own pdfjsDoc), so switching between files never re-parses.
window.Combiner = window.Combiner || {};

window.Combiner.Viewer = (function () {
  if (typeof pdfjsLib !== 'undefined') {
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/legacy/build/pdf.worker.min.js';
  }

  let pdfjsDoc = null;
  let totalPages = 0;
  let currentPage = 1;
  let loadVersion = 0;
  let renderVersion = 0;
  let railEl, canvasEl, indicatorEl;

  function init({ rail, canvas, indicator }) {
    railEl = rail;
    canvasEl = canvas;
    indicatorEl = indicator;
  }

  async function load(fileEntry) {
    const version = ++loadVersion;
    ++renderVersion;
    pdfjsDoc = fileEntry.pdfjsDoc;
    totalPages = fileEntry.totalPages;
    currentPage = 1;
    const doc = pdfjsDoc;
    const pages = totalPages;
    await buildThumbnails(doc, pages, version);
    if (version === loadVersion) await renderMainPage(1);
  }

  async function buildThumbnails(doc, pages, version) {
    railEl.innerHTML = '';
    for (let n = 1; n <= pages; n++) {
      if (version !== loadVersion) return;
      const wrap = document.createElement('div');
      wrap.className = 'thumb';
      wrap.dataset.page = n;
      const canvas = document.createElement('canvas');
      const label = document.createElement('div');
      label.className = 'num';
      label.textContent = n;
      wrap.appendChild(canvas);
      wrap.appendChild(label);
      wrap.addEventListener('click', () => renderMainPage(n));
      railEl.appendChild(wrap);

      const page = await doc.getPage(n);
      const vp1 = page.getViewport({ scale: 1 });
      const scale = 100 / vp1.width;
      const viewport = page.getViewport({ scale });
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
    }
  }

  async function renderMainPage(num) {
    const doc = pdfjsDoc;
    const version = loadVersion;
    const renderId = ++renderVersion;
    if (!doc) return;
    currentPage = num;
    const page = await doc.getPage(num);
    if (version !== loadVersion || renderId !== renderVersion) return;
    const naturalVp = page.getViewport({ scale: 1 });
    const scrollWrap = canvasEl.parentElement;
    const wrapWidth = scrollWrap.clientWidth - 40;
    const wrapHeight = scrollWrap.clientHeight - 20;
    const scale = Math.max(0.2, Math.min(wrapWidth / naturalVp.width, wrapHeight / naturalVp.height, 2.2));
    const viewport = page.getViewport({ scale });
    const staging = document.createElement('canvas');
    staging.width = viewport.width;
    staging.height = viewport.height;
    await page.render({ canvasContext: staging.getContext('2d'), viewport }).promise;
    if (version !== loadVersion || renderId !== renderVersion) return;
    canvasEl.width = staging.width;
    canvasEl.height = staging.height;
    canvasEl.getContext('2d').drawImage(staging, 0, 0);

    indicatorEl.textContent = `Page ${num} of ${totalPages}`;
    railEl.querySelectorAll('.thumb').forEach(t => {
      t.classList.toggle('current', Number(t.dataset.page) === num);
    });
    const target = railEl.querySelector(`.thumb[data-page="${num}"]`);
    if (target) target.scrollIntoView({ block: 'nearest' });
  }

  function next() { if (currentPage < totalPages) renderMainPage(currentPage + 1); }
  function prev() { if (currentPage > 1) renderMainPage(currentPage - 1); }

  function highlightRange(start, end) {
    if (!railEl) return;
    const s = Math.min(start, end), e = Math.max(start, end);
    railEl.querySelectorAll('.thumb').forEach(t => {
      const n = Number(t.dataset.page);
      t.classList.toggle('in-range', !!start && !!end && n >= s && n <= e);
    });
  }

  function reset() {
    ++loadVersion;
    ++renderVersion;
    pdfjsDoc = null; totalPages = 0; currentPage = 1;
    if (railEl) railEl.innerHTML = '';
    if (indicatorEl) indicatorEl.textContent = 'Page 0 of 0';
  }

  return {
    init, load, next, prev, highlightRange, reset,
    get totalPages() { return totalPages; },
    get currentPage() { return currentPage; },
  };
})();
