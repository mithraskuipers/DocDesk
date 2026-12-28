// Saves generated output as a regular browser download into the
// default Downloads folder.
window.Combiner = window.Combiner || {};

window.Combiner.FileSave = (function () {
  async function saveFile(filename, data, mime) {
    const blob = (data instanceof Blob) ? data : new Blob([data], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    // Let the browser begin reading the blob before releasing its URL.
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return `Saved ${filename} to your Downloads folder`;
  }
  return { saveFile };
})();
