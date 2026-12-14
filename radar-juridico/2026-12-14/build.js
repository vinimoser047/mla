// Gera os .docx do Radar Jurídico de 14/12/2026.
// Uso: node build.js  (a partir desta pasta)
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, LevelFormat, BorderStyle,
} = require('docx');

const LINK_MLA = 'https://www.manasseslopes.com/post/creditos-pis-cofins-cbs';
const LINK_TM = 'https://otributaristaminucioso.blogspot.com/2026/12/creditos-de-pis-e-cofins-viram-cbs.html';

function runs(text, base = {}) {
  // **negrito** e _itálico_ simples
  const out = [];
  const re = /(\*\*[^*]+\*\*|_[^_]+_)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith('**')) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...base }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}

function build(blocks, font, accent) {
  const children = [];
  let olRef = 0;
  for (const [type, val] of blocks) {
    if (type === 't') children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: runs(val) }));
    else if (type === 'sub') children.push(new Paragraph({ spacing: { after: 120 }, children: runs(val, { italics: true, color: '555555', size: 24 }) }));
    else if (type === 'meta') children.push(new Paragraph({
      spacing: { after: 240 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: accent, space: 6 } },
      children: runs(val, { color: '777777', size: 20 }),
    }));
    else if (type === 'h') children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: runs(val) }));
    else if (type === 'h2') children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(val) }));
    else if (type === 'p') children.push(new Paragraph({ spacing: { after: 160, line: 300 }, children: runs(val) }));
    else if (type === 'q') children.push(new Paragraph({
      indent: { left: 567 }, spacing: { after: 160, line: 300 },
      border: { left: { style: BorderStyle.SINGLE, size: 18, color: accent, space: 10 } },
      children: runs(val, { italics: true }),
    }));
    else if (type === 'small') children.push(new Paragraph({ spacing: { before: 240, after: 120 }, children: runs(val, { size: 18, color: '666666', italics: true }) }));
    else if (type === 'ul') for (const it of val) children.push(new Paragraph({ numbering: { reference: 'bul', level: 0 }, spacing: { after: 80, line: 300 }, children: runs(it) }));
    else if (type === 'ol') { olRef++; for (const it of val) children.push(new Paragraph({ numbering: { reference: 'num', level: 0, instance: olRef }, spacing: { after: 80, line: 300 }, children: runs(it) })); }
  }
  return new Document({
    creator: 'Radar Jurídico',
    styles: {
      default: { document: { run: { font, size: 23 } } },
      paragraphStyles: [
        { id: 'Title', name: 'Title', basedOn: 'Normal', next: 'Normal', run: { font, size: 40, bold: true, color: '1F1F1F' }, paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font, size: 28, bold: true, color: accent }, paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, outlineLevel: 0 } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font, size: 24, bold: true, color: '333333' }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
      ],
    },
    numbering: {
      config: [
        { reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 567, hanging: 283 } } } }] },
        { reference: 'num', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 567, hanging: 340 } } } }] },
      ],
    },
    sections: [{ properties: { page: { margin: { top: 1418, bottom: 1418, left: 1418, right: 1418 } } }, children }],
  });
}

const articles = require('./conteudo.js')(LINK_MLA, LINK_TM);
(async () => {
  for (const a of articles) {
    const buf = await Packer.toBuffer(build(a.blocks, a.font, a.accent));
    fs.writeFileSync(path.join(__dirname, a.file), buf);
    console.log('gerado', a.file);
  }
})();
