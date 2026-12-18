const fs = require('fs');

const xml = fs.readFileSync('E:/05_Tool/Report/tmp/unz/word/document.xml', 'utf8');
const body = xml.slice(xml.indexOf('<w:body>') + 8, xml.lastIndexOf('</w:body>'));

// tokenize top-level elements of body
const out = [];
function textOf(chunk) {
  const t = [...chunk.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(m => m[1]).join('');
  return t.replace(/&/g, '&').replace(/</g, '<').replace(/>/g, '>').replace(/"/g, '"').replace(/'/g, "'");
}
function walk(chunk, depth, name) {
  // find direct children elements
  const re = /<(\/?)w:([A-Za-z]+)((?:"[^"]*"|[^>"])*)(\/?)>/g;
  let m, i = 0;
  const indices = [];
  while ((m = re.exec(chunk))) indices.push({ idx: m.index, len: m[0].length, tag: m[2], close: m[1] === '/', self: m[4] === '/' });
  // compute matching pairs at level 0
  let pos = 0;
  const res = [];
  for (let k = 0; k < indices.length; ) {
    const cur = indices[k];
    if (cur.close) { k++; continue; }
    if (cur.self) {
      res.push({ tag: cur.tag, start: cur.idx, end: cur.idx + cur.len, inner: '' });
      k++;
      continue;
    }
    let depth2 = 1, j = k + 1, endIdx = chunk.length;
    for (; j < indices.length; j++) {
      if (indices[j].tag !== cur.tag) continue;
      if (indices[j].close) depth2--; else if (!indices[j].self) depth2++;
      if (depth2 === 0) { endIdx = indices[j].idx + indices[j].len; break; }
    }
    res.push({ tag: cur.tag, start: cur.idx, end: endIdx, inner: chunk.slice(cur.idx + cur.len, endIdx - (indices[j] ? indices[j].len : 0)) });
    k = j + 1;
  }
  return res;
}

function describeParagraph(p) {
  const style = /<w:pStyle w:val="([^"]+)"/.exec(p);
  const jc = /<w:jc w:val="([^"]+)"/.exec(p);
  const sz = /<w:sz w:val="([^"]+)"/.exec(p);
  const bold = /<w:b\/>/.test(p);
  const cell = /<w:tcPr>/.test(p);
  return { text: textOf(p), style: style && style[1], jc: jc && jc[1], sz: sz && sz[1], bold, cell };
}

const top = walk(body, 0, 'body');
for (const el of top) {
  if (el.tag === 'p') {
    const d = describeParagraph(el.inner);
    out.push(`[P] style=${d.style || ''} jc=${d.jc || ''} sz=${d.sz || ''} bold=${d.bold} :: ${JSON.stringify(d.text)}`);
  } else if (el.tag === 'tbl') {
    out.push('---- TABLE START ----');
    const grid = [...el.inner.matchAll(/<w:gridCol w:w="(\d+)"/g)].map(m => m[1]);
    out.push(`gridCols: ${grid.join(', ')}`);
    const tblPr = el.inner.slice(0, 600).replace(/></g, '>\n<');
    const rows = walk(el.inner, 1, 'tbl');
    rows.filter(r => r.tag === 'tr').forEach((tr, ri) => {
      const cells = walk(tr.inner, 2, 'tr').filter(c => c.tag === 'tc');
      const line = cells.map((tc, ci) => {
        const span = /<w:gridSpan w:val="(\d+)"/.exec(tc.inner);
        const vm = /<w:vMerge(?: w:val="([^"]+)")?\s*\/>/.exec(tc.inner);
        const w = /<w:tcW w:w="(\d+)"/.exec(tc.inner);
        const paras = walk(tc.inner, 3, 'tc').filter(p => p.tag === 'p').map(p => describeParagraph(p.inner));
        const txt = paras.map(p => p.text).filter(Boolean).join(' ¶ ');
        return `{w=${w ? w[1] : '?'}${span ? ' span=' + span[1] : ''}${vm ? ' vmerge' + (vm[1] ? '=' + vm[1] : '') : ''}} ${JSON.stringify(txt)}`;
      });
      out.push(`ROW${ri}(${cells.length}): ${line.join(' | ')}`);
    });
    out.push('---- TABLE END ----');
  } else {
    out.push(`[${el.tag}]`);
  }
}

out.push('=== SECTPR ===');
out.push(xml.slice(xml.lastIndexOf('<w:sectPr'), xml.lastIndexOf('</w:sectPr>') + 10).replace(/></g, '>\n<'));

fs.writeFileSync('E:/05_Tool/Report/tmp/structure.txt', out.join('\n'), 'utf8');
console.log('written', out.length);
