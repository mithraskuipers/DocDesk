// Converts content pulled from a section (docx HTML blocks or plain text)
// into arrays of docx.js Paragraph objects for building a combined .docx
// output.
window.Combiner = window.Combiner || {};

window.Combiner.RichText = (function () {
  if (typeof docx === 'undefined') return { fromHtmlBlocks() { return []; }, fromPlainText() { return []; } };

  const { Paragraph, TextRun, HeadingLevel } = docx;

  const HEADING_MAP = {
    h1: HeadingLevel.HEADING_1, h2: HeadingLevel.HEADING_2, h3: HeadingLevel.HEADING_3,
    h4: HeadingLevel.HEADING_4, h5: HeadingLevel.HEADING_5, h6: HeadingLevel.HEADING_6,
  };

  function runsFromNode(node, style) {
    style = style || {};
    let runs = [];
    node.childNodes.forEach(child => {
      if (child.nodeType === Node.TEXT_NODE) {
        const text = child.textContent;
        if (text) runs.push(new TextRun({ text, bold: !!style.bold, italics: !!style.italic, underline: style.underline ? {} : undefined }));
      } else if (child.nodeType === Node.ELEMENT_NODE) {
        const tag = child.tagName.toLowerCase();
        if (tag === 'br') { runs.push(new TextRun({ text: '', break: 1 })); return; }
        const childStyle = Object.assign({}, style);
        if (tag === 'strong' || tag === 'b') childStyle.bold = true;
        if (tag === 'em' || tag === 'i') childStyle.italic = true;
        if (tag === 'u') childStyle.underline = true;
        runs = runs.concat(runsFromNode(child, childStyle));
      }
    });
    return runs;
  }

  // blocksHtml: array of top-level block HTML strings (<p>, <h1-6>, <ul>, <ol>, ...)
  function fromHtmlBlocks(blocksHtml) {
    if (!blocksHtml || !blocksHtml.length) return [new Paragraph('')];
    const container = document.createElement('div');
    container.innerHTML = blocksHtml.join('');
    const paragraphs = [];
    Array.from(container.children).forEach(el => {
      const tag = el.tagName.toLowerCase();
      if (tag === 'ul' || tag === 'ol') {
        Array.from(el.children).forEach((li, idx) => {
          const runs = runsFromNode(li, {});
          const prefix = tag === 'ol' ? `${idx + 1}. ` : '• ';
          paragraphs.push(new Paragraph({ children: [new TextRun({ text: prefix }), ...runs] }));
        });
      } else if (HEADING_MAP[tag]) {
        paragraphs.push(new Paragraph({ heading: HEADING_MAP[tag], children: runsFromNode(el, {}) }));
      } else {
        const runs = runsFromNode(el, {});
        paragraphs.push(new Paragraph({ children: runs.length ? runs : [new TextRun('')] }));
      }
    });
    return paragraphs.length ? paragraphs : [new Paragraph('')];
  }

  function fromPlainText(text) {
    const paragraphs = [];
    const blocks = (text || '').split(/\n{2,}/);
    blocks.forEach(block => {
      const lines = block.split('\n');
      const runs = [];
      lines.forEach((line, i) => {
        if (i > 0) runs.push(new TextRun({ text: '', break: 1 }));
        runs.push(new TextRun({ text: line }));
      });
      paragraphs.push(new Paragraph({ children: runs }));
    });
    return paragraphs.length ? paragraphs : [new Paragraph('')];
  }

  return { fromHtmlBlocks, fromPlainText };
})();
