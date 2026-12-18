'use strict';
const JSZip = require('jszip');
const fs = require('fs');
const path = require('path');

(async () => {
  const file = path.join(__dirname, '..', 'output', 'verify.docx');
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  console.log('--- Files ---');
  Object.keys(zip.files).forEach((f) => console.log(' ', f));

  const doc = await zip.file('word/document.xml').async('string');
  console.log('\n--- document.xml length:', doc.length);

  const sect = doc.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/);
  console.log('\n--- sectPr ---\n', sect ? sect[0] : 'NOT FOUND');

  // Dem bang va so dong
  const tables = doc.match(/<w:tbl>/g) || [];
  const rows = doc.match(/<w:tr[\s>]/g) || [];
  console.log(`\n--- Tables: ${tables.length}, Rows: ${rows.length}`);

  // Grid cua tung bang
  const grids = [...doc.matchAll(/<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/g)].map((m) =>
    [...m[1].matchAll(/w:w="(\d+)"/g)].map((x) => x[1]).join(',')
  );
  grids.forEach((g, i) => console.log(`Grid[${i}]:`, g));

  // Header / footer
  for (const name of Object.keys(zip.files)) {
    if (/word\/(header|footer)\d*\.xml$/.test(name)) {
      const x = await zip.file(name).async('string');
      const hasImg = /r:embed|v:imagedata/.test(x);
      const text = [...x.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('|');
      console.log(`\n${name}: img=${hasImg} text="${text}"`);
      if (hasImg) {
        const style = x.match(/style="([^"]*)"/);
        console.log('  style=', style ? style[1] : '');
      }
    }
  }

  // Text tho (de so sanh noi dung)
  const plain = doc
    .replace(/<w:p[ >]/g, '\n<w:p ')
    .replace(/<[^>]+>/g, '\t')
    .replace(/\t+/g, '\t')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean)
    .join('\n');
  fs.writeFileSync(path.join(__dirname, 'verify-text.txt'), plain, 'utf8');
  console.log('\n--- first 3000 chars of text ---\n', plain.slice(0, 3000));
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
