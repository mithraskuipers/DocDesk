// Pulls text/HTML content out of a loaded file entry for a given page
// range, regardless of source type. Used both for previewing and for
// building the combined output.
window.Combiner = window.Combiner || {};

window.Combiner.Extract = (function () {

  async function plainText(fileEntry, start, end) {
    if (fileEntry.ext === 'txt' || fileEntry.ext === 'md' || fileEntry.ext === 'doc') {
      return fileEntry.textContent || '';
    }
    if (fileEntry.ext === 'pdf') {
      let out = '';
      for (let n = start; n <= end; n++) {
        const page = await fileEntry.pdfjsDoc.getPage(n);
        const content = await page.getTextContent();
        let line = '';
        content.items.forEach(item => {
          line += item.str;
          if (item.hasEOL) { out += line + '\n'; line = ''; }
          else { line += ' '; }
        });
        if (line.trim()) out += line + '\n';
        out += '\n';
      }
      return out.trim();
    }
    if (fileEntry.ext === 'docx') {
      let out = '';
      for (let n = start; n <= end; n++) {
        const blocks = (fileEntry.pageBlocksHtml && fileEntry.pageBlocksHtml[n - 1]) || [];
        const div = document.createElement('div');
        div.innerHTML = blocks.join('');
        out += (div.textContent || '').trim() + '\n\n';
      }
      return out.trim();
    }
    return '';
  }

  function htmlBlocks(fileEntry, start, end) {
    if (fileEntry.ext !== 'docx') return [];
    let blocks = [];
    for (let n = start; n <= end; n++) {
      blocks = blocks.concat((fileEntry.pageBlocksHtml && fileEntry.pageBlocksHtml[n - 1]) || []);
    }
    return blocks;
  }

  return { plainText, htmlBlocks };
})();
