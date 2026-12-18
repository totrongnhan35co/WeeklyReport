const fs = require('fs');
const dir = 'E:/05_Tool/Report/tmp/unz/word/';
for (const f of ['header1.xml', 'footer1.xml', 'footer2.xml']) {
  const x = fs.readFileSync(dir + f, 'utf8');
  fs.writeFileSync('E:/05_Tool/Report/tmp/' + f, x.replace(/></g, '>\n<'), 'utf8');
}
const rels = fs.readFileSync('E:/05_Tool/Report/tmp/unz/word/_rels/document.xml.rels', 'utf8');
console.log(rels.replace(/></g, '>\n<'));
const doc = fs.readFileSync(dir + 'document.xml', 'utf8');
console.log('--- embeds ---');
console.log([...doc.matchAll(/r:embed="([^"]+)"/g)].map(m => m[1]).join(','));
console.log('--- media ---');
console.log(fs.readdirSync(dir + 'media').join(','));
console.log('--- styles used ---');
console.log([...new Set([...doc.matchAll(/<w:pStyle w:val="([^"]+)"/g)].map(m => m[1]))].join(','));
console.log('--- fonts used ---');
console.log([...new Set([...doc.matchAll(/w:ascii="([^"]+)"/g)].map(m => m[1]))].join(','));
