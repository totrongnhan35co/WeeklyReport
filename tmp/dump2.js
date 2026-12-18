const fs = require('fs');
const xml = fs.readFileSync('E:/05_Tool/Report/tmp/unz/word/document.xml', 'utf8');
const body = xml.slice(xml.indexOf('<w:body>') + 8, xml.lastIndexOf('</w:body>'));

function findTables(s) {
  const res = []; let i = 0;
  while (true) {
    const st = s.indexOf('<w:tbl>', i);
    if (st < 0) break;
    const en = s.indexOf('</w:tbl>', st) + 8;
    res.push([st, en]); i = en;
  }
  return res;
}
const tables = findTables(body);
const p2 = body.slice(tables[1][0], tables[1][1]);
const rows = []; let i = 0;
while (true) {
  const a = p2.indexOf('<w:tr ', i), b = p2.indexOf('<w:tr>', i);
  let st;
  if (a < 0) st = b; else if (b < 0) st = a; else st = Math.min(a, b);
  if (st < 0) break;
  const en = p2.indexOf('</w:tr>', st) + 7;
  rows.push(p2.slice(st, en)); i = en;
}
for (const n of [7, 8, 9, 10, 11, 13]) {
  fs.writeFileSync(`E:/05_Tool/Report/tmp/row${n}.xml`, rows[n].replace(/></g, '>\n<'), 'utf8');
}
// info table rows
const info = body.slice(tables[0][0], tables[0][1]);
fs.writeFileSync('E:/05_Tool/Report/tmp/info_full.xml', info.replace(/></g, '>\n<'), 'utf8');
// everything before first table
fs.writeFileSync('E:/05_Tool/Report/tmp/prefix.xml', body.slice(0, tables[0][0]).replace(/></g, '>\n<'), 'utf8');
console.log('done');
