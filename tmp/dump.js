const fs = require('fs');
const xml = fs.readFileSync('E:/05_Tool/Report/tmp/unz/word/document.xml', 'utf8');
const body = xml.slice(xml.indexOf('<w:body>') + 8, xml.lastIndexOf('</w:body>'));

function topBlocks(chunk) {
  const re = /<(\/?)w:(p|tbl|sectPr)(?:[ >])/g;
  let m;
  while ((m = re.exec(chunk))) {
    if (m[1] === '/') continue;
    const tag = m[2];
    if (tag === 'sectPr') return;
    const start = m.index;
    const closeTag = `</w:${tag}>`;
    const end = chunk.indexOf(closeTag, start) + closeTag.length;
    return { tag, start, end };
  }
}
// simple: find all tables by scanning
function findTables(s) {
  const res = [];
  let i = 0;
  while (true) {
    const st = s.indexOf('<w:tbl>', i);
    if (st < 0) break;
    const en = s.indexOf('</w:tbl>', st) + 8;
    res.push([st, en]);
    i = en;
  }
  return res;
}
const tables = findTables(body);
const p2 = body.slice(tables[1][0], tables[1][1]);
const rows = [];
let i = 0;
while (true) {
  const st = p2.indexOf('<w:tr ', i) >= 0 && (p2.indexOf('<w:tr ', i) < p2.indexOf('<w:tr>', i) || p2.indexOf('<w:tr>', i) === -1) ? p2.indexOf('<w:tr ', i) : p2.indexOf('<w:tr>', i);
  if (st < 0) break;
  const en = p2.indexOf('</w:tr>', st) + 7;
  rows.push(p2.slice(st, en));
  i = en;
}
console.log('rows', rows.length, 'lengths', rows.map(r => r.length).join(','));
fs.writeFileSync('E:/05_Tool/Report/tmp/row0.xml', rows[0].replace(/></g, '>\n<'), 'utf8');
fs.writeFileSync('E:/05_Tool/Report/tmp/row1.xml', rows[1].replace(/></g, '>\n<'), 'utf8');
fs.writeFileSync('E:/05_Tool/Report/tmp/row2.xml', rows[2].replace(/></g, '>\n<'), 'utf8');
fs.writeFileSync('E:/05_Tool/Report/tmp/row3.xml', rows[3].replace(/></g, '>\n<'), 'utf8');
fs.writeFileSync('E:/05_Tool/Report/tmp/row12.xml', rows[12].replace(/></g, '>\n<'), 'utf8');
fs.writeFileSync('E:/05_Tool/Report/tmp/tblpr.xml', p2.slice(0, p2.indexOf('<w:tr')).replace(/></g, '>\n<'), 'utf8');
// info table
fs.writeFileSync('E:/05_Tool/Report/tmp/info_tbl.xml', body.slice(tables[0][0], tables[0][1]).replace(/></g, '>\n<'), 'utf8');
// paragraphs after tables
fs.writeFileSync('E:/05_Tool/Report/tmp/tail.xml', body.slice(tables[2][1]).replace(/></g, '>\n<'), 'utf8');
console.log('ok');
