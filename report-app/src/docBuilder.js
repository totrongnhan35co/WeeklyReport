'use strict';

/**
 * Sinh file .docx theo dung template MDS.PED.WI27-FM01 (Weekly Report).
 *
 * Layout goc (trich tu template .doc):
 *  - A3 landscape: 23814 x 16839 twips
 *  - Margins: top 1077, right 1080, bottom 1077, left 680
 *  - Font: UTM Avo, 12pt
 *  - Header (trang dau): letterhead image 841.55pt x 80.4pt
 *  - Footer: CONFIDENTIAL / Ref: MDS.PED.WI27-FM01 v1.2 / Eff: 30/07/2025 / Page x/y
 */

const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const JSZip = require('jszip');
const { buildPaintOleBin } = require('./olePaint');
const {
  Document, Packer, Paragraph, TextRun, Tab, Table, TableRow, TableCell,
  WidthType, BorderStyle, TableBorders, AlignmentType, VerticalAlign, TableLayoutType,
  HeightRule, LevelFormat, Header, Footer, PageNumber, ImageRun, PageOrientation,
} = require('docx');

const FONT = process.env.DOCX_FONT || 'UTM Avo';
const FONT_FALLBACK = 'Arial';
const FONT_SYMBOL = 'Segoe UI Symbol';

const PAGE = {
  width: 23814,
  height: 16839,
};
const MARGIN = { top: 1077, right: 1080, bottom: 1077, left: 680, header: 0, footer: 340 };
const PRINTABLE_WIDTH = PAGE.width - MARGIN.left - MARGIN.right; // 22054 twips

// gridCols cua bang chinh (10 cot)
const GRID = [1458, 3420, 1936, 3917, 2247, 402, 1100, 838, 1845, 4635];
const TABLE_WIDTH = GRID.reduce((a, b) => a + b, 0); // 21798

// gridCols cua bang thong tin dau bao cao (4 cot)
const INFO_GRID = [2358, 10350, 2814, 6748];
const INFO_WIDTH = INFO_GRID.reduce((a, b) => a + b, 0); // 22270

const CELL_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 4, color: 'auto' },
  left: { style: BorderStyle.SINGLE, size: 4, color: 'auto' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: 'auto' },
  right: { style: BorderStyle.SINGLE, size: 4, color: 'auto' },
};

const NO_CELL_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'auto' },
  left: { style: BorderStyle.NONE, size: 0, color: 'auto' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'auto' },
  right: { style: BorderStyle.NONE, size: 0, color: 'auto' },
};

const SPACING = { line: 360, lineRule: 'auto' };
const INFO_SPACING = { before: 240, after: 60 };

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function run(text, opts = {}) {
  const fontName = opts.font || FONT;
  return new TextRun({
    text: text == null ? '' : String(text),
    font: { ascii: fontName, hAnsi: fontName, cs: opts.csFont || FONT_FALLBACK },
    size: opts.size || 24,
    bold: !!opts.bold,
    italics: !!opts.italics,
    underline: opts.underline ? {} : undefined,
    color: opts.color,
    break: opts.break || 0,
  });
}

function tabRun(size = 18) {
  return new TextRun({
    children: [new Tab()],
    font: { ascii: FONT, hAnsi: FONT, cs: FONT_FALLBACK },
    size,
  });
}

/** Tach text theo newline thanh nhieu Paragraph. */
function paragraphsFromText(text, opts = {}) {
  const lines = (text == null ? '' : String(text)).split(/\r?\n/);
  return lines.map(line => new Paragraph({
    spacing: opts.spacing || SPACING,
    alignment: opts.alignment,
    children: [run(line, opts)],
  }));
}

/** Bullet dung numbering config cua Document (khop voi <w:numPr> trong template). */
function bulletParagraphs(text, opts = {}) {
  const lines = (text == null ? '' : String(text)).split(/\r?\n/).filter(l => l.trim() !== '');
  return lines.map(line => new Paragraph({
    spacing: SPACING,
    numbering: { reference: 'bullet-list', level: 0 },
    children: [run(line, opts)],
  }));
}

function cell(children, width, opts = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    columnSpan: opts.columnSpan,
    rowSpan: opts.rowSpan,
    verticalAlign: opts.verticalAlign !== undefined ? opts.verticalAlign : VerticalAlign.CENTER,
    borders: opts.borders === null ? NO_CELL_BORDERS : (opts.borders || CELL_BORDERS),
    margins: opts.margins,
    children,
  });
}

function textCell(text, width, opts = {}) {
  return cell(paragraphsFromText(text, opts), width, opts);
}

function labelParagraph(vn, en, opts = {}) {
  const children = [run(vn, { bold: true, ...opts })];
  if (en) children.push(run(en, { bold: true, italics: true, ...opts }));
  return new Paragraph({
    spacing: opts.spacing || SPACING,
    children,
  });
}

/* ------------------------------------------------------------------ */
/* Bang thong tin dau bao cao                                          */
/* ------------------------------------------------------------------ */

function infoTable(report) {
  const rows = [
    { h: 382, data: ['Ngày/', 'Date: ', report.report_date_display, 'Người gửi/ ', 'From: ', report.sender] },
    { h: 396, data: ['Người nhận/ ', 'To: ', report.recipient, 'Nhóm/ ', 'Group: ', report.group_name] },
    { h: null, data: ['Đồng gửi/ ', 'Cc:', report.cc, 'Về việc/ ', 'Subject: ', report.subject] },
  ];

  return new Table({
    width: { size: INFO_WIDTH, type: WidthType.DXA },
    columnWidths: INFO_GRID,
    layout: TableLayoutType.FIXED,
    borders: TableBorders.NONE,
    rows: rows.map(({ h, data: r }) => new TableRow({
      height: h ? { value: h, rule: HeightRule.ATLEAST } : undefined,
      children: [
        cell([labelParagraph(r[0], r[1], { spacing: INFO_SPACING })], INFO_GRID[0], { borders: null, verticalAlign: VerticalAlign.TOP }),
        textCell(r[2], INFO_GRID[1], { borders: null, spacing: INFO_SPACING, verticalAlign: VerticalAlign.TOP }),
        cell([labelParagraph(r[3], r[4], { spacing: INFO_SPACING })], INFO_GRID[2], { borders: null, verticalAlign: VerticalAlign.TOP }),
        textCell(r[5], INFO_GRID[3], { borders: null, spacing: INFO_SPACING, verticalAlign: VerticalAlign.TOP }),
      ],
    })),
  });
}

/* ------------------------------------------------------------------ */
/* Bang chinh                                                          */
/* ------------------------------------------------------------------ */

function checkBox(checked, label) {
  return [
    run(checked ? '☑' : '☐', { bold: true, font: FONT_SYMBOL, csFont: FONT_SYMBOL }),
    run(' ' + label, { bold: true }),
  ];
}

function projectHeaderRow(project) {
  const titleRuns = [
    run('Project name:', { bold: true, underline: true }),
    run(project.code ? ' ' + project.code : '', { bold: true, underline: true }),
  ];
  if (project.name) {
    titleRuns.push(run(' ' + project.name, { bold: true, underline: true }));
  }

  return new TableRow({
    height: { value: 484, rule: HeightRule.ATLEAST },
    children: [
      cell(
        [new Paragraph({ spacing: SPACING, children: titleRuns })],
        GRID[0] + GRID[1],
        { columnSpan: 2, verticalAlign: VerticalAlign.BOTTOM },
      ),
      cell([new Paragraph({ spacing: SPACING, children: checkBox(!!project.is_saas, 'SaaS') })],
        GRID[2], { verticalAlign: VerticalAlign.BOTTOM }),
      cell([new Paragraph({ spacing: SPACING, children: checkBox(!!project.is_desktop, 'Desktop app') })],
        GRID[3], { verticalAlign: VerticalAlign.BOTTOM }),
      cell([new Paragraph({ spacing: SPACING, children: checkBox(!!project.is_mobile, 'Mobile') })],
        GRID[4], { verticalAlign: VerticalAlign.BOTTOM }),
      cell([new Paragraph({ spacing: SPACING, children: checkBox(!!project.is_rlink, 'R -Link') })],
        GRID[5] + GRID[6], { columnSpan: 2, verticalAlign: VerticalAlign.BOTTOM }),
      cell([new Paragraph({
        spacing: SPACING,
        children: [
          ...checkBox(!!(project.other_text && project.other_text.trim()), 'Other: '),
          run(project.other_text || '', { bold: true }),
        ],
      })], GRID[7] + GRID[8], { columnSpan: 2, verticalAlign: VerticalAlign.BOTTOM }),
      cell([new Paragraph({
        spacing: SPACING,
        children: [
          run('Version: ', { bold: true }),
          run(project.version || ''),
        ],
      })], GRID[9], { verticalAlign: VerticalAlign.BOTTOM }),
    ],
  });
}

function widthOf(indexes) {
  return indexes.reduce((sum, i) => sum + GRID[i], 0);
}

function taskHeaderRow() {
  return new TableRow({
    tableHeader: true,
    height: { value: 704, rule: HeightRule.ATLEAST },
    children: [
      textCell('Mã CV', GRID[0], { bold: true }),
      textCell('Công việc', GRID[1], { bold: true }),
      textCell('Chi tiết công việc', widthOf([2, 3, 4]), { bold: true, columnSpan: 3 }),
      cell(
        [
          new Paragraph({ spacing: SPACING, children: [run('Thời gian thực ', { bold: true })] }),
          new Paragraph({ spacing: SPACING, children: [run('hiện', { bold: true })] }),
        ],
        widthOf([5, 6, 7]),
        { columnSpan: 3, verticalAlign: VerticalAlign.TOP },
      ),
      textCell('Tiến độ (% hoàn thành)', GRID[8], { bold: true }),
      textCell('Vấn đề cần hỗ trợ (nếu có)', GRID[9], { bold: true }),
    ],
  });
}

function sectionRow(label, height, vAlign = VerticalAlign.TOP) {
  const hasColon = label.includes(':');
  const headText = hasColon ? label.slice(0, label.indexOf(':')) : label;
  const tailText = hasColon ? label.slice(label.indexOf(':')) : '';
  return new TableRow({
    height: height ? { value: height, rule: HeightRule.ATLEAST } : undefined,
    children: [
      cell([new Paragraph({
        spacing: SPACING,
        children: [
          run(headText, { bold: true, underline: true }),
          ...(tailText ? [run(tailText, { bold: true })] : []),
        ],
      })], TABLE_WIDTH, { columnSpan: 10, verticalAlign: vAlign }),
    ],
  });
}

function taskRow(task, oleCollector) {
  const detailChildren = [];
  if (task.detail_content && task.detail_content.trim()) {
    detailChildren.push(new Paragraph({ spacing: SPACING, children: [run('Nội dung:', { bold: true })] }));
    detailChildren.push(...paragraphsFromText(task.detail_content));
  }
  detailChildren.push(new Paragraph({ spacing: SPACING, children: [run('Tài liệu:', { bold: true })] }));
  if (task.detail_docs && task.detail_docs.trim()) {
    detailChildren.push(...paragraphsFromText(task.detail_docs));
  }
  const imgs = Array.isArray(task.detail_images) ? task.detail_images : [];
  imgs.forEach(img => {
    if (!img || !img.png_b64 || !img.bmp_gz_b64) return;
    const idx = oleCollector.length;
    oleCollector.push(img);
    detailChildren.push(new Paragraph({
      spacing: SPACING,
      children: [run(`__OLE_IMG_${idx}__`)],
    }));
  });

  return new TableRow({
    height: { value: 560, rule: HeightRule.ATLEAST },
    children: [
      textCell(task.ma_cv || '', GRID[0], { alignment: AlignmentType.CENTER, verticalAlign: VerticalAlign.CENTER }),
      textCell(task.title || '', GRID[1], { verticalAlign: VerticalAlign.CENTER }),
      cell(detailChildren, widthOf([2, 3, 4]), { columnSpan: 3, verticalAlign: VerticalAlign.TOP }),
      textCell(task.time_period || '', widthOf([5, 6, 7]), { columnSpan: 3, alignment: AlignmentType.CENTER, verticalAlign: VerticalAlign.CENTER }),
      textCell(task.progress || '', GRID[8], { alignment: AlignmentType.CENTER, verticalAlign: VerticalAlign.CENTER }),
      textCell(task.issues || '', GRID[9], { verticalAlign: VerticalAlign.CENTER }),
    ],
  });
}

function pendingHeaderRow() {
  return new TableRow({
    tableHeader: true,
    height: { value: 355, rule: HeightRule.ATLEAST },
    children: [
      textCell('Mã CV', GRID[0], { bold: true }),
      textCell('Công việc', GRID[1], { bold: true }),
      textCell('Hiện trạng công việc', widthOf([2, 3, 4]), { bold: true, columnSpan: 3 }),
      textCell('Bước tiếp theo', widthOf([5, 6, 7, 8]), { bold: true, columnSpan: 4 }),
      textCell('Thời gian kết thúc công việc theo yêu cầu', GRID[9], { bold: true, verticalAlign: VerticalAlign.TOP }),
    ],
  });
}

function pendingRow(item) {
  return new TableRow({
    height: { value: 354, rule: HeightRule.ATLEAST },
    children: [
      textCell(item.ma_cv || '', GRID[0], { alignment: AlignmentType.CENTER, verticalAlign: VerticalAlign.CENTER }),
      textCell(item.title || '', GRID[1], { verticalAlign: VerticalAlign.TOP }),
      textCell(item.status_now || '', widthOf([2, 3, 4]), { columnSpan: 3, verticalAlign: VerticalAlign.TOP }),
      textCell(item.next_step || '', widthOf([5, 6, 7, 8]), { columnSpan: 4, verticalAlign: VerticalAlign.TOP }),
      textCell(item.due_date || '', GRID[9], { verticalAlign: VerticalAlign.TOP }),
    ],
  });
}

function nextActionsRow(actions) {
  const children = [new Paragraph({
    spacing: SPACING,
    children: [run('Next Actions', { bold: true, underline: true }), run(':', { bold: true })],
  })];
  const list = (actions || []).filter(a => a.content && a.content.trim());
  if (list.length) {
    list.forEach(a => children.push(...bulletParagraphs(a.content)));
  } else {
    children.push(new Paragraph({ spacing: SPACING, children: [] }));
  }
  return new TableRow({
    height: { value: 1055, rule: HeightRule.ATLEAST },
    children: [cell(children, TABLE_WIDTH, { columnSpan: 10, verticalAlign: VerticalAlign.TOP })],
  });
}

function processHeaderRow() {
  return new TableRow({
    tableHeader: true,
    height: { value: 131, rule: HeightRule.ATLEAST },
    children: [
      textCell('Công việc (Nội dung bên dưới có thể thay đổi)', widthOf([0, 1, 2, 3, 4, 5]), { bold: true, columnSpan: 6, verticalAlign: VerticalAlign.TOP }),
      textCell('Trạng Thái', widthOf([6, 7, 8, 9]), { bold: true, columnSpan: 4, verticalAlign: VerticalAlign.TOP }),
    ],
  });
}

function processRow(item) {
  const children = (item.task_name || '').split(/\r?\n/).map(line => new Paragraph({
    spacing: SPACING,
    children: [run(line)],
  }));
  return new TableRow({
    height: { value: 130, rule: HeightRule.ATLEAST },
    children: [
      cell(children, widthOf([0, 1, 2, 3, 4, 5]), { columnSpan: 6, verticalAlign: VerticalAlign.CENTER }),
      textCell(item.status || '', widthOf([6, 7, 8, 9]), { columnSpan: 4, verticalAlign: VerticalAlign.CENTER }),
    ],
  });
}

function projectTable(project, oleCollector) {
  const rows = [];
  rows.push(projectHeaderRow(project));
  rows.push(taskHeaderRow());
  rows.push(sectionRow('Công việc', 704, VerticalAlign.CENTER));
  (project.tasks || []).forEach(t => rows.push(taskRow(t, oleCollector)));
  if (!project.tasks || project.tasks.length === 0) {
    rows.push(taskRow({ title: '', detail_content: '', detail_docs: '', detail_images: [], time_period: '', progress: '', issues: '' }, oleCollector));
  }

  rows.push(sectionRow('Pending Tasks from Previous Weeks:', 308, VerticalAlign.TOP));
  rows.push(pendingHeaderRow());
  (project.pending_tasks || []).forEach(p => rows.push(pendingRow(p)));
  if (!project.pending_tasks || project.pending_tasks.length === 0) {
    rows.push(pendingRow({}));
  }

  rows.push(nextActionsRow(project.next_actions));

  rows.push(sectionRow('Process Management: ', 704, VerticalAlign.TOP));
  rows.push(processHeaderRow());
  (project.process_status || []).forEach(p => rows.push(processRow(p)));

  return new Table({
    width: { size: TABLE_WIDTH, type: WidthType.DXA },
    columnWidths: GRID,
    layout: TableLayoutType.FIXED,
    rows,
  });
}

/* ------------------------------------------------------------------ */
/* Header / Footer                                                     */
/* ------------------------------------------------------------------ */

function buildHeader() {
  const letterhead = process.env.LETTERHEAD_PATH
    ? path.resolve(process.cwd(), process.env.LETTERHEAD_PATH)
    : path.resolve(__dirname, '..', 'assets', 'letterhead.png');

  const children = [];
  if (fs.existsSync(letterhead)) {
    // 841.55pt x 80.4pt  ->  px = pt * 4/3
    children.push(new Paragraph({
      children: [new ImageRun({
        type: 'png',
        data: fs.readFileSync(letterhead),
        transformation: { width: 1122, height: 107 },
      })],
    }));
  } else {
    children.push(new Paragraph({ spacing: SPACING, children: [run('')] }));
  }
  return new Header({ children });
}

function buildFooter() {
  const small = { size: 18 };
  const fontSpec = { ascii: FONT, hAnsi: FONT, cs: FONT_FALLBACK };
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: SPACING,
        children: [run('CONFIDENTIAL', { bold: true, color: '999999', size: 24 })],
      }),
      new Paragraph({
        spacing: SPACING,
        tabStops: [
          { type: 'center', position: Math.round(PRINTABLE_WIDTH / 2) },
          { type: 'right', position: PRINTABLE_WIDTH },
        ],
        children: [
          run('Ref: MDS.PED.WI27-FM01 v1.2', small),
          tabRun(18),
          run('Eff: 30/07/2025', small),
          tabRun(18),
          run('Page ', small),
          new TextRun({ children: [PageNumber.CURRENT], font: fontSpec, size: 18 }),
          run('/', small),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], font: fontSpec, size: 18 }),
        ],
      }),
    ],
  });
}

/* ------------------------------------------------------------------ */
/* Build                                                               */
/* ------------------------------------------------------------------ */

async function injectPaintOleObjects(docxBuffer, oleImages) {
  if (!oleImages.length) return docxBuffer;

  const zip = await JSZip.loadAsync(docxBuffer);
  let docXml = await zip.file('word/document.xml').async('string');
  let relsXml = await zip.file('word/_rels/document.xml.rels').async('string');
  let ctXml = await zip.file('[Content_Types].xml').async('string');

  // Dam bao namespaces VML & Office co tren <w:document>
  if (!docXml.includes('xmlns:v=')) {
    docXml = docXml.replace('<w:document ', '<w:document xmlns:v="urn:schemas-microsoft-com:vml" ');
  }
  if (!docXml.includes('xmlns:o=')) {
    docXml = docXml.replace('<w:document ', '<w:document xmlns:o="urn:schemas-microsoft-com:office:office" ');
  }

  // Dam bao [Content_Types].xml co extension bin & png
  if (!ctXml.includes('Extension="bin"')) {
    ctXml = ctXml.replace(
      '</Types>',
      '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>',
    );
  }
  if (!ctXml.includes('Extension="png"')) {
    ctXml = ctXml.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>');
  }

  // Tim max rId hien co trong document.xml.rels
  let maxRid = 0;
  for (const m of relsXml.matchAll(/Id="rId(\d+)"/g)) {
    const n = Number(m[1]);
    if (n > maxRid) maxRid = n;
  }

  const newRels = [];
  for (let idx = 0; idx < oleImages.length; idx++) {
    const img = oleImages[idx];
    const rIdImg = `rId${++maxRid}`;
    const rIdOle = `rId${++maxRid}`;
    const imgFile = `media/ole_img_${idx + 1}.png`;
    const oleFile = `embeddings/oleObject_${idx + 1}.bin`;

    const pngBuf = Buffer.from(img.png_b64, 'base64');
    const bmpBuf = zlib.gunzipSync(Buffer.from(img.bmp_gz_b64, 'base64'));
    const oleBin = buildPaintOleBin(bmpBuf);

    zip.file(`word/${imgFile}`, pngBuf);
    zip.file(`word/${oleFile}`, oleBin);

    newRels.push(
      `<Relationship Id="${rIdImg}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${imgFile}"/>`,
      `<Relationship Id="${rIdOle}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="${oleFile}"/>`,
    );

    const wPx = Math.max(40, Number(img.width) || 400);
    const hPx = Math.max(40, Number(img.height) || 300);
    const maxWpt = 160; // kich thuoc nho gon trong o Tai lieu
    const maxHpt = 110;
    const rawWpt = wPx * 0.75;
    const rawHpt = hPx * 0.75;
    const scale = Math.min(1, maxWpt / rawWpt, maxHpt / rawHpt);
    const wPt = +(rawWpt * scale).toFixed(2);
    const hPt = +(rawHpt * scale).toFixed(2);
    const dxaOrig = Math.round(wPt * 20);
    const dyaOrig = Math.round(hPt * 20);
    const shapeId = `_x0000_i${1030 + idx}`;
    const objId = `_${1700000000 + idx}`;

    const oleRunXml = `<w:r><w:object w:dxaOrig="${dxaOrig}" w:dyaOrig="${dyaOrig}">` +
      '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">' +
      '<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/>' +
      '<v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/>' +
      '<v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/>' +
      '<v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>' +
      `<v:shape id="${shapeId}" type="#_x0000_t75" style="width:${wPt}pt;height:${hPt}pt" o:ole="">` +
      `<v:imagedata r:id="${rIdImg}" o:title=""/></v:shape>` +
      `<o:OLEObject Type="Embed" ProgID="Paint.Picture" ShapeID="${shapeId}" DrawAspect="Content" ObjectID="${objId}" r:id="${rIdOle}"/>` +
      '</w:object></w:r>';

    const marker = `__OLE_IMG_${idx}__`;
    const mPos = docXml.indexOf(marker);
    if (mPos !== -1) {
      const rStart = docXml.lastIndexOf('<w:r>', mPos);
      const rEnd = docXml.indexOf('</w:r>', mPos);
      if (rStart !== -1 && rEnd !== -1) {
        docXml = docXml.slice(0, rStart) + oleRunXml + docXml.slice(rEnd + '</w:r>'.length);
      }
    }
  }

  relsXml = relsXml.replace('</Relationships>', newRels.join('') + '</Relationships>');
  zip.file('word/document.xml', docXml);
  zip.file('word/_rels/document.xml.rels', relsXml);
  zip.file('[Content_Types].xml', ctXml);

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function buildReportDocx(report) {
  const children = [];
  const oleCollector = [];

  children.push(infoTable(report));
  children.push(new Paragraph({ spacing: SPACING, children: [] }));
  children.push(new Paragraph({ spacing: SPACING, children: [run('Nội dung/ Contents:')] }));

  const projects = report.projects || [];
  if (projects.length === 0) {
    children.push(new Paragraph({ spacing: SPACING, children: [run('(chưa có dự án nào)')] }));
  }
  projects.forEach((p, i) => {
    children.push(projectTable(p, oleCollector));
    if (i < projects.length - 1) {
      children.push(new Paragraph({ spacing: SPACING, children: [] }));
    }
  });

  children.push(new Paragraph({ spacing: SPACING, children: [] }));
  children.push(new Paragraph({ spacing: SPACING, children: [] }));
  children.push(new Paragraph({
    spacing: SPACING,
    children: [run('Ký tên/ ', {}), run('Signature', { italics: true })],
  }));
  children.push(new Paragraph({ spacing: SPACING, children: [run(report.signer || '')] }));

  const doc = new Document({
    creator: report.sender || 'Weekly Report Generator',
    title: `Weekly Report - ${report.report_date_display || ''}`,
    styles: {
      default: {
        document: {
          run: {
            font: { ascii: FONT, hAnsi: FONT, cs: FONT_FALLBACK },
            size: 24,
          },
        },
      },
    },
    numbering: {
      config: [{
        reference: 'bullet-list',
        levels: [{
          level: 0,
          format: LevelFormat.BULLET,
          text: '•',
          alignment: AlignmentType.LEFT,
          style: {
            paragraph: {
              indent: { left: 540, hanging: 360 },
            },
            run: {
              font: { ascii: FONT_FALLBACK, hAnsi: FONT_FALLBACK, cs: FONT_FALLBACK },
            },
          },
        }],
      }],
    },
    sections: [{
      properties: {
        titlePage: true,
        page: {
          // docx v9 tu dong doi width/height khi orientation = LANDSCAPE,
          // nen truyen height/width de ket qua XML la w=23814, h=16839.
          size: { width: PAGE.height, height: PAGE.width, orientation: PageOrientation.LANDSCAPE },
          margin: MARGIN,
        },
      },
      headers: { first: buildHeader() },
      footers: { default: buildFooter(), first: buildFooter() },
      children,
    }],
  });

  const rawBuf = await Packer.toBuffer(doc);
  return injectPaintOleObjects(rawBuf, oleCollector);
}

module.exports = { buildReportDocx };
