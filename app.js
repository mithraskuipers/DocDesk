(function () {
  const dropStatus = document.getElementById('appNotice');

  const combineModeBtn = document.getElementById('combineModeBtn');
  const splitModeBtn = document.getElementById('splitModeBtn');
  const workspaceTitle = document.getElementById('workspaceTitle');
  const outputControls = document.getElementById('outputControls');
  const splitControls = document.getElementById('splitControls');

  function setDropStatus(msg, isError) {
    dropStatus.textContent = msg || '';
    dropStatus.style.color = isError ? 'var(--danger)' : 'var(--text-dim)';
    dropStatus.classList.toggle('visible', !!msg);
    dropStatus.classList.toggle('error', !!isError);
  }

  // ---------- required library check ----------
  const missingLibs = [];
  if (typeof pdfjsLib === 'undefined') missingLibs.push('pdf.js');
  if (typeof PDFLib === 'undefined') missingLibs.push('pdf-lib');
  if (typeof mammoth === 'undefined') missingLibs.push('mammoth');
  if (typeof html2canvas === 'undefined') missingLibs.push('html2canvas');
  if (typeof docx === 'undefined') missingLibs.push('docx');
  if (typeof JSZip === 'undefined') missingLibs.push('JSZip');
  if (missingLibs.length) {
    setDropStatus(
      'Could not load required library/libraries: ' + missingLibs.join(', ') +
      '. Check your internet connection, firewall/proxy, ' +
      'or ad-blocker, then reload the page.',
      true
    );
    return; // nothing else in this file will work without these libs
  }

  const { FileLoader, Viewer, Extract, Combine, FileSave } = window.Combiner;

  const files = new Map();      // fileId -> loaded file entry
  const timeline = [];          // ordered { id, fileId, start, end }
  const splitQueue = [];        // ordered { id, fileId, start, end, name }
  let selectedFileId = null;
  let idCounter = 0;
  let exportingSplits = false;

  // ---------- app screen elements ----------
  const addMoreBtn = document.getElementById('addMoreBtn');
  const addMoreInput = document.getElementById('addMoreInput');
  const libraryAddBtn = document.getElementById('libraryAddBtn');
  const libraryEmptyAddBtn = document.getElementById('libraryEmptyAddBtn');
  const previewAddBtn = document.getElementById('previewAddBtn');

  const library = document.getElementById('library');
  const libraryList = document.getElementById('libraryList');

  // Allow dragging files straight into the Library panel once inside the app.
  ['dragenter', 'dragover'].forEach(ev => library.addEventListener(ev, (e) => {
    e.preventDefault();
    e.stopPropagation();
    library.classList.add('drag');
  }));
  ['dragleave', 'drop'].forEach(ev => library.addEventListener(ev, (e) => {
    e.preventDefault();
    e.stopPropagation();
    library.classList.remove('drag');
  }));
  library.addEventListener('drop', (e) => handleFiles(e.dataTransfer.files));

  const previewFileName = document.getElementById('previewFileName');
  const previewPlaceholder = document.getElementById('previewPlaceholder');
  const viewerBlock = document.getElementById('viewerBlock');
  const textBlock = document.getElementById('textBlock');
  const textContentEl = document.getElementById('textContentEl');

  const rail = document.getElementById('rail');
  const mainCanvas = document.getElementById('mainCanvas');
  const pageIndicator = document.getElementById('pageIndicator');
  const prevBtn = document.getElementById('prevBtn');
  const nextBtn = document.getElementById('nextBtn');
  const startInput = document.getElementById('startInput');
  const endInput = document.getElementById('endInput');
  const startCurBtn = document.getElementById('startCurBtn');
  const endCurBtn = document.getElementById('endCurBtn');
  const addRangeBtn = document.getElementById('addRangeBtn');
  const addWholeBtn = document.getElementById('addWholeBtn');
  const addWholeTextBtn = document.getElementById('addWholeTextBtn');

  const timelineList = document.getElementById('timelineList');
  const timelineEmpty = document.getElementById('timelineEmpty');
  const clearTimelineBtn = document.getElementById('clearTimelineBtn');
  const formatSelect = document.getElementById('formatSelect');
  const outNameInput = document.getElementById('outNameInput');
  const outNamePreview = document.getElementById('outNamePreview');
  const combineBtn = document.getElementById('combineBtn');
  const combineStatus = document.getElementById('combineStatus');

  const previewTimelineBtn = document.getElementById('previewTimelineBtn');
  const splitStartInput = document.getElementById('splitStartInput');
  const splitEndInput = document.getElementById('splitEndInput');
  const splitStartCurBtn = document.getElementById('splitStartCurBtn');
  const splitEndCurBtn = document.getElementById('splitEndCurBtn');
  const splitNameInput = document.getElementById('splitNameInput');
  const splitNamePreview = document.getElementById('splitNamePreview');
  const splitBtn = document.getElementById('splitBtn');
  const splitStatus = document.getElementById('splitStatus');
  const splitNeedFile = document.getElementById('splitNeedFile');
  const splitRangeArea = document.getElementById('splitRangeArea');
  const splitQueueList = document.getElementById('splitQueueList');
  const splitQueueEmpty = document.getElementById('splitQueueEmpty');
  const splitQueueCount = document.getElementById('splitQueueCount');
  const exportSplitQueueBtn = document.getElementById('exportSplitQueueBtn');
  const sendRangesToCombineBtn = document.getElementById('sendRangesToCombineBtn');
  const splitAddFileBtn = document.getElementById('splitAddFileBtn');
  let splitNameEdited = false;
  const previewOverlay = document.getElementById('previewOverlay');
  const previewCloseBtn = document.getElementById('previewCloseBtn');
  const previewModalStatus = document.getElementById('previewModalStatus');
  const previewNav = document.getElementById('previewNav');
  const previewCanvas = document.getElementById('previewCanvas');
  const previewPageIndicator = document.getElementById('previewPageIndicator');
  const previewPrevBtn = document.getElementById('previewPrevBtn');
  const previewNextBtn = document.getElementById('previewNextBtn');

  Viewer.init({ rail, canvas: mainCanvas, indicator: pageIndicator });
  combineModeBtn.addEventListener('click', () => setMode('combine'));
  splitModeBtn.addEventListener('click', () => setMode('split'));
  addMoreBtn.addEventListener('click', () => addMoreInput.click());
  [libraryAddBtn, libraryEmptyAddBtn, previewAddBtn].forEach(button => button.addEventListener('click', () => addMoreInput.click()));
  splitAddFileBtn.addEventListener('click', () => addMoreInput.click());
  addMoreInput.addEventListener('change', () => { handleFiles(addMoreInput.files); addMoreInput.value = ''; });

  // ---------- ingest ----------
  async function handleFiles(fileList) {
    const arr = Array.from(fileList || []);
    if (!arr.length) return;
    setDropStatus('');
    let unsupported = 0;
    for (const f of arr) {
      const ext = FileLoader.extOf(f.name);
      if (!['pdf', 'docx', 'doc', 'txt', 'md'].includes(ext)) { unsupported++; continue; }
      const domId = 'lib_pending_' + (++idCounter);
      addLibraryPlaceholder(domId, f.name);
      updateLibraryEmpty();
      let entry;
      try {
        entry = await FileLoader.load(f, (msg) => updateLibraryStatus(domId, msg));
      } catch (err) {
        entry = { id: 'load_error_' + idCounter, name: f.name, ext, status: 'error', error: err.message };
      }
      entry.domId = domId;
      files.set(entry.id, entry);
      renderLibraryItem(entry);
      updateLibraryEmpty();
      if (!selectedFileId && entry.status === 'ready') selectFile(entry.id);
    }
    if (unsupported) setDropStatus(`${unsupported} unsupported file${unsupported === 1 ? '' : 's'} skipped. Choose PDF, DOCX, DOC, TXT, or MD files.`, true);
  }

  // ---------- library ----------
  function addLibraryPlaceholder(domId, name) {
    const div = document.createElement('div');
    div.className = 'libItem loading';
    div.id = domId;
    div.innerHTML = `<div class="libInfo"><div class="libName">${escapeHtml(name)}</div><div class="libMeta">Loading…</div></div>`;
    libraryList.appendChild(div);
  }
  function updateLibraryStatus(domId, msg) {
    const div = document.getElementById(domId);
    if (div) div.querySelector('.libMeta').textContent = msg;
  }
  function renderLibraryItem(entry) {
    const div = document.getElementById(entry.domId);
    if (!div) return;
    div.classList.remove('loading');
    div.id = 'lib_' + entry.id;
    div.dataset.fileId = entry.id;

    if (entry.status === 'error') {
      div.classList.add('error');
      div.innerHTML = `<div class="libInfo"><div class="libName">${escapeHtml(entry.name)}</div><div class="libMeta">Error: ${escapeHtml(entry.error)}</div></div>`;
      return;
    }
    let metaText;
    if (entry.ext === 'pdf' || entry.ext === 'docx') {
      metaText = entry.totalPages + (entry.totalPages === 1 ? ' page' : ' pages');
    } else if (entry.note) {
      metaText = entry.note;
    } else {
      metaText = 'Text file';
    }
    div.innerHTML = `
      <div class="libBadge">${entry.ext}</div>
      <div class="libInfo">
        <div class="libName">${escapeHtml(entry.name)}</div>
        <div class="libMeta">${metaText}</div>
      </div>
      <button class="libRemove" title="Remove file">×</button>
    `;
    div.addEventListener('click', (e) => { if (e.target.classList.contains('libRemove')) return; selectFile(entry.id); });
    div.querySelector('.libRemove').addEventListener('click', (e) => { e.stopPropagation(); removeFile(entry.id); });
  }
  function updateLibraryEmpty() {
    document.getElementById('libraryEmpty').hidden = libraryList.children.length > 0;
  }

  function removeFile(fileId) {
    if (exportingSplits) { setSplitStatus('Wait for the current export to finish before removing a source file.'); return; }
    const usedCount = timeline.filter(s => s.fileId === fileId).length;
    const queuedCount = splitQueue.filter(s => s.fileId === fileId).length;
    if ((usedCount || queuedCount) && !confirm(`This file is used in ${usedCount} combine section(s) and ${queuedCount} extracted range(s). Remove the file and those items too?`)) return;
    for (let i = timeline.length - 1; i >= 0; i--) if (timeline[i].fileId === fileId) timeline.splice(i, 1);
    for (let i = splitQueue.length - 1; i >= 0; i--) if (splitQueue[i].fileId === fileId) splitQueue.splice(i, 1);
    files.delete(fileId);
    const div = document.getElementById('lib_' + fileId);
    if (div) div.remove();
    if (selectedFileId === fileId) { selectedFileId = null; showPlaceholder(); }
    renderTimeline();
    updateLibraryEmpty();
    renderSplitQueue();
    updateSplitEnabled();
  }

  function escapeHtml(s) {
    return String(s || '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  // ---------- preview ----------
  function selectFile(fileId) {
    const entry = files.get(fileId);
    if (!entry || entry.status !== 'ready') return;
    selectedFileId = fileId;
    libraryList.querySelectorAll('.libItem').forEach(div => div.classList.toggle('selected', div.dataset.fileId === fileId));
    previewFileName.textContent = entry.name;
    previewPlaceholder.style.display = 'none';

    if (entry.ext === 'pdf' || entry.ext === 'docx') {
      textBlock.style.display = 'none';
      viewerBlock.style.display = 'flex';
      startInput.max = entry.totalPages; endInput.max = entry.totalPages;
      startInput.value = 1; endInput.value = entry.totalPages;
      splitStartInput.max = entry.totalPages; splitEndInput.max = entry.totalPages;
      splitStartInput.value = 1; splitEndInput.value = entry.totalPages;
      splitNameEdited = false;
      updateSplitFilename();
      updateSplitPreview();
      updateSplitSource();
      Viewer.load(entry).then(() => { if (selectedFileId === fileId) highlightRange(); }).catch(err => setSplitStatus('Could not preview file: ' + err.message, true));
    } else {
      viewerBlock.style.display = 'none';
      textBlock.style.display = 'flex';
      textContentEl.textContent = entry.textContent || '';
      splitBtn.disabled = true;
      splitStatus.textContent = 'Page splitting is available for PDF and DOCX files.';
      updateSplitSource();
    }
    updateSplitEnabled();
  }
  function showPlaceholder() {
    viewerBlock.style.display = 'none';
    textBlock.style.display = 'none';
    previewPlaceholder.style.display = 'flex';
    previewFileName.textContent = '';
    Viewer.reset();
    updateSplitSource();
  }
  showPlaceholder();
  setMode('combine');

  prevBtn.addEventListener('click', () => Viewer.prev());
  nextBtn.addEventListener('click', () => Viewer.next());
  function highlightRange() { Viewer.highlightRange(parseInt(startInput.value), parseInt(endInput.value)); }
  startInput.addEventListener('input', highlightRange);
  endInput.addEventListener('input', highlightRange);
  startCurBtn.addEventListener('click', () => { startInput.value = Viewer.currentPage; highlightRange(); });
  endCurBtn.addEventListener('click', () => { endInput.value = Viewer.currentPage; highlightRange(); });

  function setMode(mode) {
    const splitting = mode === 'split';
    combineModeBtn.classList.toggle('active', !splitting);
    splitModeBtn.classList.toggle('active', splitting);
    combineModeBtn.setAttribute('aria-pressed', String(!splitting));
    splitModeBtn.setAttribute('aria-pressed', String(splitting));
    timelineList.hidden = splitting;
    timelineEmpty.hidden = splitting;
    clearTimelineBtn.hidden = splitting;
    previewTimelineBtn.hidden = splitting;
    outputControls.hidden = splitting;
    splitControls.hidden = !splitting;
    workspaceTitle.textContent = splitting ? 'Extract pages' : 'Combine order';
    if (splitting) Viewer.highlightRange(Number(splitStartInput.value), Number(splitEndInput.value));
    else highlightRange();
    updateSplitEnabled();
  }

  function sanitizeFilename(s) { return (s || '').replace(/[\\/:*?"<>|]/g, '').trim().replace(/\s+/g, '-'); }
  function setSplitStatus(message, isError) {
    splitStatus.textContent = message || '';
    splitStatus.classList.toggle('error', !!isError);
  }
  function updateSplitPreview() {
    const name = splitBaseName() || '…';
    splitNamePreview.textContent = '→ ' + name + '.pdf';
    updateSplitEnabled();
  }
  function splitBaseName() { return sanitizeFilename(splitNameInput.value).replace(/\.pdf$/i, ''); }
  function updateSplitEnabled() {
    const entry = files.get(selectedFileId);
    const start = Number(splitStartInput.value), end = Number(splitEndInput.value);
    splitBtn.disabled = exportingSplits || !(entry && entry.status === 'ready' && ['pdf', 'docx'].includes(entry.ext) && Number.isInteger(start) && Number.isInteger(end) && start >= 1 && end >= start && end <= entry.totalPages && splitBaseName());
    exportSplitQueueBtn.disabled = exportingSplits || splitQueue.length === 0;
    sendRangesToCombineBtn.disabled = exportingSplits;
    exportSplitQueueBtn.textContent = splitQueue.length > 1 ? `Download ${splitQueue.length} PDFs (.zip)` : 'Download PDF';
  }
  function updateSplitSource() {
    const entry = files.get(selectedFileId);
    const supported = !!(entry && entry.status === 'ready' && ['pdf', 'docx'].includes(entry.ext));
    splitNeedFile.hidden = supported;
    splitRangeArea.hidden = !supported;
    splitNeedFile.querySelector('span').textContent = entry
      ? 'This file type cannot be split. Select a PDF or DOCX in the Library.'
      : 'Select one in the Library, or add a new file to begin.';
    updateSplitEnabled();
  }
  [splitStartInput, splitEndInput].forEach(input => input.addEventListener('input', () => {
    const start = Number(splitStartInput.value), end = Number(splitEndInput.value);
    Viewer.highlightRange(start, end);
    updateSplitFilename();
    updateSplitEnabled();
  }));
  splitStartCurBtn.addEventListener('click', () => { splitStartInput.value = Viewer.currentPage; splitStartInput.dispatchEvent(new Event('input')); });
  splitEndCurBtn.addEventListener('click', () => { splitEndInput.value = Viewer.currentPage; splitEndInput.dispatchEvent(new Event('input')); });
  splitNameInput.addEventListener('input', () => { splitNameEdited = true; updateSplitPreview(); });
  function updateSplitFilename() {
    const entry = files.get(selectedFileId);
    if (!entry || splitNameEdited) return;
    splitNameInput.value = `${sanitizeFilename(entry.name.replace(/\.[^.]+$/, ''))}-pages-${splitStartInput.value}-${splitEndInput.value}`;
    updateSplitPreview();
  }
  splitBtn.addEventListener('click', async () => {
    const entry = files.get(selectedFileId);
    if (!entry || !['pdf', 'docx'].includes(entry.ext)) return;
    const start = Number(splitStartInput.value), end = Number(splitEndInput.value);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end < start || end > entry.totalPages) {
      setSplitStatus('Choose a page range within this document.', true); return;
    }
    const base = splitBaseName();
    if (!base) { splitNameInput.focus(); return; }
    const filename = uniqueSplitName(base + '.pdf');
    splitQueue.push({ id: 'x' + (++idCounter), fileId: entry.id, start, end, name: filename });
    renderSplitQueue();
    setSplitStatus(`Added pages ${start}–${end} from ${entry.name} to the export list.`);
  });

  function uniqueSplitName(filename) {
    const names = new Set(splitQueue.map(item => item.name.toLowerCase()));
    if (!names.has(filename.toLowerCase())) return filename;
    const dot = filename.lastIndexOf('.');
    const stem = dot >= 0 ? filename.slice(0, dot) : filename;
    const ext = dot >= 0 ? filename.slice(dot) : '';
    let n = 2;
    while (names.has(`${stem}-${n}${ext}`.toLowerCase())) n++;
    return `${stem}-${n}${ext}`;
  }

  function renderSplitQueue() {
    splitQueueList.innerHTML = '';
    splitQueueEmpty.hidden = splitQueue.length > 0;
    splitQueueCount.textContent = String(splitQueue.length);
    sendRangesToCombineBtn.hidden = splitQueue.length === 0;
    splitQueue.forEach((item, index) => {
      const entry = files.get(item.fileId);
      const row = document.createElement('div');
      row.className = 'splitQueueItem';
      row.innerHTML = `<span class="queueIndex">${index + 1}</span><div class="queueInfo"><strong>${escapeHtml(item.name)}</strong><span>${escapeHtml(entry ? entry.name : 'Source removed')} · pages ${item.start}–${item.end}</span></div><button class="queueRemove" type="button" title="Remove from export list" aria-label="Remove ${escapeHtml(item.name)}">×</button>`;
      const removeButton = row.querySelector('.queueRemove');
      removeButton.disabled = exportingSplits;
      removeButton.addEventListener('click', () => {
        splitQueue.splice(splitQueue.findIndex(x => x.id === item.id), 1);
        renderSplitQueue();
      });
      splitQueueList.appendChild(row);
    });
    updateSplitEnabled();
  }

  exportSplitQueueBtn.addEventListener('click', async () => {
    if (!splitQueue.length) return;
    exportingSplits = true;
    updateSplitEnabled();
    try {
      const archive = new JSZip();
      for (let index = 0; index < splitQueue.length; index++) {
        const item = splitQueue[index];
        const entry = files.get(item.fileId);
        if (!entry) throw new Error('A source file was removed. Remove its range and try again.');
        setSplitStatus(`Creating ${item.name} (${index + 1} of ${splitQueue.length})…`);
        const source = await PDFLib.PDFDocument.load(entry.previewBytes);
        const output = await PDFLib.PDFDocument.create();
        const indices = Array.from({ length: item.end - item.start + 1 }, (_, i) => item.start - 1 + i);
        const pages = await output.copyPages(source, indices);
        pages.forEach(page => output.addPage(page));
        archive.file(item.name, await output.save());
      }
      if (splitQueue.length === 1) {
        const item = splitQueue[0];
        const bytes = await archive.file(item.name).async('uint8array');
        setSplitStatus(await FileSave.saveFile(item.name, bytes, 'application/pdf'));
      } else {
        const zip = await archive.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
        const note = await FileSave.saveFile('docdesk-extracted-pages.zip', zip, 'application/zip');
        setSplitStatus(`${note} · ${splitQueue.length} separate PDFs`);
      }
    } catch (err) {
      console.error(err);
      setSplitStatus('Export failed: ' + err.message, true);
    } finally {
      exportingSplits = false;
      renderSplitQueue();
    }
  });
  sendRangesToCombineBtn.addEventListener('click', () => {
    splitQueue.forEach(item => addSection({ fileId: item.fileId, start: item.start, end: item.end }));
    setMode('combine');
    combineStatus.classList.remove('error');
    combineStatus.textContent = `${splitQueue.length} range${splitQueue.length === 1 ? '' : 's'} added to Combine order.`;
  });

  addRangeBtn.addEventListener('click', () => {
    const entry = files.get(selectedFileId);
    if (!entry) return;
    const start = Number(startInput.value), end = Number(endInput.value);
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end > entry.totalPages || start > end) {
      combineStatus.textContent = 'Choose whole page numbers within the selected document; the start page must come first.';
      combineStatus.classList.add('error');
      startInput.focus();
      return;
    }
    addSection({ fileId: entry.id, start, end });
  });
  addWholeBtn.addEventListener('click', () => {
    const entry = files.get(selectedFileId);
    if (!entry) return;
    addSection({ fileId: entry.id, start: null, end: null });
  });
  addWholeTextBtn.addEventListener('click', () => {
    const entry = files.get(selectedFileId);
    if (!entry) return;
    addSection({ fileId: entry.id, start: null, end: null });
  });

  // ---------- timeline ----------
  function addSection(partial) {
    timeline.push(Object.assign({ id: 't' + (++idCounter) }, partial));
    renderTimeline();
  }
  function removeSection(id) {
    const idx = timeline.findIndex(s => s.id === id);
    if (idx >= 0) timeline.splice(idx, 1);
    renderTimeline();
  }
  function moveSection(id, dir) {
    const idx = timeline.findIndex(s => s.id === id);
    const newIdx = idx + dir;
    if (idx < 0 || newIdx < 0 || newIdx >= timeline.length) return;
    const [item] = timeline.splice(idx, 1);
    timeline.splice(newIdx, 0, item);
    renderTimeline();
  }

  function renderTimeline() {
    timelineList.innerHTML = '';
    timelineEmpty.style.display = timeline.length ? 'none' : 'block';
    timeline.forEach((section, idx) => {
      const entry = files.get(section.fileId);
      const card = document.createElement('div');
      card.className = 'timelineCard';
      card.draggable = true;
      card.dataset.id = section.id;
      const rangeLabel = section.start == null ? 'Entire document' : `Pages ${section.start}–${section.end}`;
      card.innerHTML = `
        <div class="dragHandle">⠿</div>
        <div class="cardOrder">${idx + 1}</div>
        <div class="cardInfo">
          <div class="cardName">${escapeHtml(entry ? entry.name : '(removed file)')}</div>
          <div class="cardRange">${rangeLabel}</div>
        </div>
        <div class="cardActions">
          <button class="upBtn" title="Move up">↑</button>
          <button class="downBtn" title="Move down">↓</button>
          <button class="removeBtn" title="Remove">×</button>
        </div>
      `;
      card.querySelector('.upBtn').addEventListener('click', () => moveSection(section.id, -1));
      card.querySelector('.downBtn').addEventListener('click', () => moveSection(section.id, 1));
      card.querySelector('.removeBtn').addEventListener('click', () => removeSection(section.id));

      card.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/plain', section.id); card.classList.add('dragging'); });
      card.addEventListener('dragend', () => card.classList.remove('dragging'));
      card.addEventListener('dragover', (e) => e.preventDefault());
      card.addEventListener('drop', (e) => {
        e.preventDefault();
        const draggedId = e.dataTransfer.getData('text/plain');
        if (!draggedId || draggedId === section.id) return;
        const fromIdx = timeline.findIndex(s => s.id === draggedId);
        const toIdx = timeline.findIndex(s => s.id === section.id);
        if (fromIdx < 0 || toIdx < 0) return;
        const [item] = timeline.splice(fromIdx, 1);
        timeline.splice(toIdx, 0, item);
        renderTimeline();
      });

      timelineList.appendChild(card);
    });
    updateCombineEnabled();
  }

  clearTimelineBtn.addEventListener('click', () => {
    if (!timeline.length) return;
    if (confirm('Remove every section from Combine order?')) { timeline.length = 0; renderTimeline(); }
  });

  // ---------- output ----------
  function sanitizeFilename(s) { return (s || '').replace(/[\\/:*?"<>|]/g, '').trim(); }
  function extFor(format) { return { pdf: '.pdf', docx: '.docx', txt: '.txt' }[format]; }
  function outputBaseName() {
    const name = sanitizeFilename(outNameInput.value);
    const extension = extFor(formatSelect.value);
    return extension && name.toLowerCase().endsWith(extension) ? name.slice(0, -extension.length).trim() : name;
  }
  function updateOutNamePreview() {
    const name = outputBaseName() || '…';
    outNamePreview.textContent = `→ ${name}${extFor(formatSelect.value)}`;
    updateCombineEnabled();
  }
  formatSelect.addEventListener('change', updateOutNamePreview);
  outNameInput.addEventListener('input', updateOutNamePreview);
  updateOutNamePreview();

  function updateCombineEnabled() {
    combineBtn.disabled = !(timeline.length && outputBaseName());
    previewTimelineBtn.disabled = !timeline.length;
  }

  // ---------- timeline preview ----------
  // The preview always assembles the timeline as a PDF, regardless of the
  // chosen output format, since that's the one format we can page through
  // visually with pdf.js. For a Word or plain-text output the real export
  // will carry over actual formatting (headings, bold, etc.) rather than
  // the flattened text layout shown here.
  let previewPdfDoc = null;
  let previewPage = 1;
  let previewTotalPages = 1;

  function closePreview() {
    previewOverlay.style.display = 'none';
    if (previewPdfDoc) { previewPdfDoc.destroy(); previewPdfDoc = null; }
  }
  previewCloseBtn.addEventListener('click', closePreview);
  previewOverlay.addEventListener('click', (e) => { if (e.target === previewOverlay) closePreview(); });

  async function renderPreviewPage(num) {
    const page = await previewPdfDoc.getPage(num);
    const naturalVp = page.getViewport({ scale: 1 });
    const scrollWrap = previewCanvas.parentElement;
    const wrapWidth = scrollWrap.clientWidth - 40;
    const wrapHeight = scrollWrap.clientHeight - 20;
    const scale = Math.max(0.2, Math.min(wrapWidth / naturalVp.width, wrapHeight / naturalVp.height, 2.2));
    const viewport = page.getViewport({ scale });
    previewCanvas.width = viewport.width;
    previewCanvas.height = viewport.height;
    await page.render({ canvasContext: previewCanvas.getContext('2d'), viewport }).promise;
    previewPage = num;
    previewPageIndicator.textContent = `Page ${num} of ${previewTotalPages}`;
  }
  previewPrevBtn.addEventListener('click', () => { if (previewPage > 1) renderPreviewPage(previewPage - 1); });
  previewNextBtn.addEventListener('click', () => { if (previewPage < previewTotalPages) renderPreviewPage(previewPage + 1); });

  previewTimelineBtn.addEventListener('click', async () => {
    if (!timeline.length) return;
    previewOverlay.style.display = 'flex';
    previewNav.style.display = 'none';
    previewCanvas.style.display = 'none';
    previewModalStatus.classList.remove('error');
    previewModalStatus.textContent = 'Building preview…';
    previewTimelineBtn.disabled = true;
    try {
      const result = await window.Combiner.Combine.run('pdf', timeline, files, (msg) => { previewModalStatus.textContent = msg; });
      if (previewPdfDoc) { previewPdfDoc.destroy(); previewPdfDoc = null; }
      previewPdfDoc = await pdfjsLib.getDocument({ data: result.data.slice(0) }).promise;
      previewTotalPages = previewPdfDoc.numPages;
      previewModalStatus.textContent = result.warning || '';
      previewNav.style.display = 'flex';
      previewCanvas.style.display = 'block';
      await renderPreviewPage(1);
    } catch (err) {
      console.error(err);
      previewModalStatus.textContent = 'Could not build preview: ' + err.message;
      previewModalStatus.classList.add('error');
    } finally {
      updateCombineEnabled();
    }
  });

  combineBtn.addEventListener('click', async () => {
    const name = outputBaseName();
    if (!name) { outNameInput.focus(); return; }
    if (!timeline.length) return;

    combineBtn.disabled = true;
    combineStatus.classList.remove('error');
    combineStatus.textContent = 'Combining…';
    try {
      const format = formatSelect.value;
      const result = await Combine.run(format, timeline, files, (msg) => { combineStatus.textContent = msg; });
      const filename = name + extFor(format);
      const note = await FileSave.saveFile(filename, result.data, result.mime);
      combineStatus.textContent = result.warning ? `${note}. ${result.warning}` : note;
    } catch (err) {
      console.error(err);
      combineStatus.textContent = 'Combine failed: ' + err.message;
      combineStatus.classList.add('error');
    } finally {
      updateCombineEnabled();
    }
  });
})();
