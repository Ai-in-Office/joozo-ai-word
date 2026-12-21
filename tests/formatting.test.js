const test = require('node:test');
const assert = require('node:assert/strict');
const formatting = require('../public/formatting');
function paragraph(text, styleBuiltIn = 'Normal', extra = {}) {
  return { text, styleBuiltIn, isListItem: false, font: { bold: false, italic: true, color: '#123456' }, load() {}, parentTableOrNullObject: { isNullObject: true, load() {} }, ...extra };
}
function host(items, selected = items, supportMargins = false) {
  const collection = items => ({ items, load() {} });
  const sections = [ { pageSetup: {} }, { pageSetup: {} } ];
  let syncs = 0;
  return { sections, supports: (set) => set === 'WordApi' || supportMargins,
    Word: { run: async action => action({ document: { body: { paragraphs: collection(items) }, sections: collection(sections), getSelection: () => ({ text: selected.map(p => p.text).join('\n'), load() {}, paragraphs: collection(selected) }) }, sync: async () => { syncs++; } }) }, get syncs() { return syncs; } };
}
function makeBorder() {
  return { type: null, width: null, color: null };
}
function makeTable(rowCount = 3, nested = false, isUniform = true) {
  const borders = {};
  const rows = Array.from({ length: rowCount }, (_, i) => {
    const rowBorders = {};
    const paddings = {};
    return {
      index: i,
      font: {},
      shadingColor: undefined,
      verticalAlignment: undefined,
      getBorder(loc) { rowBorders[loc] = rowBorders[loc] || makeBorder(); return rowBorders[loc]; },
      setCellPadding(loc, value) { paddings[loc] = value; },
      _borders: rowBorders,
      _paddings: paddings
    };
  });
  return {
    rowCount,
    isUniform,
    headerRowCount: 0,
    autoFitted: false,
    font: {},
    parentTableOrNullObject: { isNullObject: !nested, load() {} },
    rows: { items: rows, load() {} },
    autoFitWindow() { this.autoFitted = true; },
    getBorder(loc) { borders[loc] = borders[loc] || makeBorder(); return borders[loc]; },
    _borders: borders
  };
}
function makePicture(width, height, inTable = false, isListItem = false) {
  return {
    width,
    height,
    lockAspectRatio: false,
    parentTableOrNullObject: { isNullObject: !inTable, load() {} },
    paragraph: { isListItem, alignment: 'Justified', firstLineIndent: 24, leftIndent: 12, rightIndent: 6, spaceBefore: 0, spaceAfter: 0, load() {} }
  };
}
function richHost({ paragraphs = [], tables = [], inlinePictures = [], supportMargins = false, supportApi12 = true } = {}) {
  const collection = items => ({ items, load() {} });
  const sections = [{ pageSetup: {} }, { pageSetup: {} }];
  const supports = (set, version) => {
    if (set === 'WordApi' && version === '1.2') return supportApi12;
    if (set === 'WordApi') return true;
    return set === 'WordApiDesktop' && supportMargins;
  };
  return {
    sections,
    supports,
    Word: {
      run: async action => action({
        document: {
          body: {
            paragraphs: collection(paragraphs),
            tables: collection(tables),
            inlinePictures: collection(inlinePictures)
          },
          sections: collection(sections),
          getSelection: () => ({
            text: paragraphs.map(p => p.text).join('\n'),
            load() {},
            paragraphs: collection(paragraphs),
            tables: collection(tables),
            inlinePictures: collection(inlinePictures)
          })
        },
        sync: async () => {}
      })
    }
  };
}
test('formats headings and body without changing text, emphasis, tables or TOC', async () => {
  const body = paragraph('正文保留重要内容', 'Normal'); body.font.bold = true;
  const heading = paragraph('一、现有标题', 'Heading1');
  const table = paragraph('表格中的字', 'Normal', { parentTableOrNullObject: { isNullObject: false, load() {} } });
  const toc = paragraph('目录项目', 'TOC1');
  const list = paragraph('列表内容', 'Normal', { isListItem: true, firstLineIndent: -18, leftIndent: 36, alignment: 'Left' });
  const items = [body, heading, table, toc, list, paragraph('')]; const texts = items.map(p => p.text);
  const result = await formatting.apply({ preset: 'business' }, host(items));
  assert.equal(result.formatted, 3); assert.equal(result.headings, 1); assert.equal(result.skipped, 3);
  assert.deepEqual(items.map(p => p.text), texts);
  assert.equal(body.font.name, '宋体'); assert.equal(body.font.bold, true); assert.equal(body.font.italic, true); assert.equal(body.font.color, '#123456');
  assert.equal(body.firstLineIndent, 24); assert.equal(body.lineSpacing, 18); assert.equal(heading.font.size, 18);
  assert.equal(table.font.name, undefined); assert.equal(toc.font.name, undefined); assert.equal(list.firstLineIndent, -18); assert.equal(list.leftIndent, 36);
});
test('title recognition is opt-in and excludes list items and long prose', () => {
  const p = paragraph('一、主要工作'); assert.equal(formatting.classify(p, {}).kind, 'body');
  assert.equal(formatting.classify(p, { detectHeadings: true }).level, 1);
  assert.equal(formatting.classify(paragraph('（一）下一阶段'), { detectHeadings: true }).level, 2);
  assert.equal(formatting.classify(paragraph('1.2.3 测试目标'), { detectHeadings: true }).level, 3);
  assert.equal(formatting.classify(paragraph('一、' + '长文'.repeat(40)), { detectHeadings: true }).kind, 'body');
  assert.equal(formatting.classify(paragraph('一、列表', 'Normal', { isListItem: true }), { detectHeadings: true }).kind, 'list');
});
test('selection changes only selected paragraphs and rejects empty selection', async () => {
  const outside = paragraph('外部'); const selected = paragraph('选区');
  await formatting.apply({ scope: 'selection' }, host([outside, selected], [selected]));
  assert.equal(outside.font.name, undefined); assert.equal(selected.font.name, '宋体');
  await assert.rejects(formatting.apply({ scope: 'selection' }, host([outside], [])), /选中/);
});
test('unsupported margins and invalid inputs fail before any formatting', async () => {
  const p = paragraph('原文');
  await assert.rejects(formatting.apply({ margins: true }, host([p])), /不支持页边距/);
  assert.equal(p.font.name, undefined);
  for (const input of [{ size: NaN }, { size: 100 }, { marginCm: 0 }, { preset: 'unknown' }, { preset: '__proto__' }, { margins: true, scope: 'selection' }]) assert.throws(() => formatting.options(input));
  await assert.rejects(formatting.apply({}, { supports: () => false }), /WordApi 1.3/);
});
test('margins apply to all sections only when explicitly enabled and supported', async () => {
  const h = host([paragraph('文档')], undefined, true);
  await formatting.apply({ margins: true, marginCm: 2.54 }, h);
  for (const section of h.sections) assert.deepEqual(section.pageSetup, { topMargin: 72, bottomMargin: 72, leftMargin: 72, rightMargin: 72 });
});
test('inspection reports categories and proposed headings without mutating any paragraph or margin', async () => {
  const items = [paragraph('第一章 项目概况'), paragraph('第一节 实施范围'), paragraph('一、这是一句正文。'), paragraph('正文'), paragraph('列表', 'Normal', { isListItem: true }), paragraph('目录', 'TOC1'), paragraph('')];
  const h = host(items, undefined, true);
  const before = JSON.stringify(items);
  const result = await formatting.inspect({ detectHeadings: true, margins: true }, h);
  assert.equal(JSON.stringify(items), before);
  assert.deepEqual(h.sections.map(s => s.pageSetup), [{}, {}]);
  assert.equal(result.formatted, 5); assert.equal(result.headings, 2); assert.equal(result.detected, 2);
  assert.deepEqual(result.samples.map(s => s.level), [1, 2]);
  assert.equal(result.counts.body, 2); assert.equal(result.counts.list, 1); assert.equal(result.counts.style, 1); assert.equal(result.counts.empty, 1);
});
test('automatic numbered headings retain numbering alignment and hanging indents', async () => {
  const p = paragraph('编号标题', 'Heading2', { isListItem: true, firstLineIndent: -18, leftIndent: 36, rightIndent: 6, alignment: 'Right' });
  await formatting.apply({}, host([p]));
  assert.equal(p.firstLineIndent, -18); assert.equal(p.leftIndent, 36); assert.equal(p.rightIndent, 6); assert.equal(p.alignment, 'Right');
  assert.equal(p.styleBuiltIn, 'Heading2'); assert.equal(p.font.size, 16);
});
test('custom heading font and sizes apply to existing and newly detected headings', async () => {
  const items = [paragraph('主标题', 'Title'), paragraph('二级', 'Heading2'), paragraph('三级', 'Heading3'), paragraph('第一节 范围')];
  await formatting.apply({ headingFont: '宋体', headingSizes: ['24', '20', '18'], detectHeadings: true }, host(items));
  assert.deepEqual(items.map(p => p.font.size), [24, 20, 18, 20]);
  assert.ok(items.every(p => p.font.name === '宋体')); assert.equal(items[3].styleBuiltIn, 'Heading2');
});
test('empty numeric values and malformed heading sizes cannot silently reset formatting', () => {
  for (const options of [{ before: '' }, { after: ' ' }, { indentChars: null }, { headingSizes: [20, '', 12] }, { headingSizes: [20, 16] }, { headingFont: '' }]) assert.throws(() => formatting.options(options));
});
test('academic preset formats body and headings with standard thesis rules', async () => {
  const h1 = paragraph('第一章 引言');
  const body = paragraph('这是学术论文正文。');
  const res = await formatting.apply({ preset: 'academic', detectHeadings: true }, host([h1, body]));
  assert.equal(res.formatted, 2);
  assert.equal(res.headings, 1);
  assert.equal(h1.font.name, '黑体');
  assert.equal(h1.font.size, 16);
  assert.equal(h1.alignment, 'Centered');
  assert.equal(body.font.name, '宋体');
  assert.equal(body.font.size, 12);
  assert.equal(body.firstLineIndent, 24);
  assert.equal(body.spaceAfter, 0);
});
test('supports up to 4 heading levels for both existing styles and auto-detection', async () => {
  const items = [
    paragraph('第一章 概述'),
    paragraph('1.1 背景分析'),
    paragraph('1.1.1 现状问题'),
    paragraph('1.1.1.1 关键瓶颈'),
    paragraph('（1）补充说明'),
    paragraph('现有四级', 'Heading4'),
    paragraph('1. 总体原则'),
    paragraph('1. 这是一句正文。')
  ];
  const res = await formatting.apply({ preset: 'proposal', detectHeadings: true }, richHost({ paragraphs: items }));
  assert.equal(res.headings, 7);
  assert.equal(res.detected, 6);
  assert.deepEqual(res.headingLevels, { 1: 1, 2: 1, 3: 2, 4: 3 });
  assert.deepEqual(items.slice(0, 4).map(p => p.styleBuiltIn), ['Heading1', 'Heading2', 'Heading3', 'Heading4']);
  assert.deepEqual(items.slice(0, 4).map(p => p.font.size), [18, 15, 13, 11.5]);
  assert.equal(items[4].styleBuiltIn, 'Heading4');
  assert.equal(items[5].font.size, 11.5);
  assert.equal(items[6].styleBuiltIn, 'Heading3');
  assert.equal(items[7].styleBuiltIn, 'Normal');
});
test('backward-compatible 3-element headingSizes and new table/image option validation', () => {
  const migrated = formatting.options({ preset: 'business', headingSizes: [20, 16, 14] });
  assert.deepEqual(migrated.headingSizes, [20, 16, 14, 12]);
  for (const invalid of [{ tableStyle: 'bad' }, { tableHeaderBg: 'red' }, { tableSize: 30 }, { imageMaxWidthCm: 2 }, { imageAlignment: 'Justified' }]) {
    assert.throws(() => formatting.options(invalid));
  }
});
test('standard official preset applies 4-level fonts and asymmetric GB/T 9704 margins', async () => {
  const h = [paragraph('一、总体要求'), paragraph('（一）工作目标'), paragraph('1. 重点任务'), paragraph('（1）责任分工')];
  const rh = richHost({ paragraphs: h, supportMargins: true });
  await formatting.apply({ preset: 'report', detectHeadings: true, margins: true }, rh);
  assert.deepEqual(h.map(p => p.font.name), ['黑体', '楷体', '仿宋', '仿宋']);
  assert.deepEqual(h.map(p => p.font.bold), [false, false, true, false]);
  const expectedTop = 3.7 * 72 / 2.54;
  const expectedLeft = 2.8 * 72 / 2.54;
  assert.ok(Math.abs(rh.sections[0].pageSetup.topMargin - expectedTop) < 0.01);
  assert.ok(Math.abs(rh.sections[0].pageSetup.leftMargin - expectedLeft) < 0.01);
  const overridden = formatting.options({ preset: 'report', headingFont: '宋体', marginCm: 2.5 });
  assert.equal(overridden.headingFonts, null);
  assert.equal(overridden.marginsBox, null);
});
test('formats three-line academic tables, header styling, cell paragraphs, and skips nested tables', async () => {
  const cellText = paragraph('单元格正文', 'Normal', { parentTableOrNullObject: { isNullObject: false, load() {} }, firstLineIndent: 24, leftIndent: 8 });
  cellText.font.bold = true;
  const topTable = makeTable(3, false, true);
  const nestedTable = makeTable(2, true, true);
  const res = await formatting.apply({ preset: 'academic', formatTables: true }, richHost({ paragraphs: [cellText], tables: [topTable, nestedTable] }));
  assert.equal(res.tables, 1);
  assert.equal(res.nestedTables, 1);
  assert.equal(topTable.autoFitted, true);
  assert.equal(topTable.headerRowCount, 1);
  assert.equal(topTable._borders.Top.width, 1.5);
  assert.equal(topTable._borders.Bottom.width, 1.5);
  assert.equal(topTable._borders.InsideVertical.type, 'None');
  assert.equal(topTable._borders.InsideHorizontal.type, 'None');
  assert.equal(topTable.rows.items[0]._borders.Bottom.width, 0.75);
  assert.equal(topTable.rows.items[0].font.bold, true);
  assert.equal(topTable.rows.items[0]._paddings.Left, 6);
  assert.equal(cellText.font.name, '宋体');
  assert.equal(cellText.font.size, 10.5);
  assert.equal(cellText.font.bold, true);
  assert.equal(cellText.firstLineIndent, 0);
  assert.equal(nestedTable.autoFitted, false);
});
test('formats grid tables with header shading and proposal colors without changing nested tables', async () => {
  const table = makeTable(2, false, true);
  await formatting.apply({ preset: 'proposal', formatTables: true }, richHost({ tables: [table] }));
  assert.equal(table._borders.Top.color, '#1E3A5F');
  assert.equal(table._borders.InsideVertical.type, 'Single');
  assert.equal(table.rows.items[0].shadingColor, '#E8EEF5');
  assert.equal(table.rows.items[0].font.name, '微软雅黑');
  assert.equal(table.rows.items[0].font.size, 10);
});
test('formats inline pictures with aspect ratio lock, max width cap, centering, and icon/table skipping', async () => {
  const widePic = makePicture(600, 300, false);
  const smallPic = makePicture(200, 150, false);
  const iconPic = makePicture(18, 18, false);
  const tablePic = makePicture(500, 200, true);
  const res = await formatting.apply({ preset: 'academic', formatImages: true }, richHost({ inlinePictures: [widePic, smallPic, iconPic, tablePic] }));
  assert.equal(res.images, 2);
  assert.equal(res.resizedImages, 1);
  assert.equal(res.skippedImages, 2);
  assert.equal(widePic.lockAspectRatio, true);
  assert.ok(Math.abs(widePic.width - 13.5 * 72 / 2.54) < 0.01);
  assert.equal(widePic.paragraph.alignment, 'Centered');
  assert.equal(widePic.paragraph.firstLineIndent, 0);
  assert.equal(smallPic.width, 200);
  assert.equal(smallPic.paragraph.alignment, 'Centered');
  assert.equal(iconPic.paragraph.alignment, 'Justified');
  assert.equal(tablePic.paragraph.alignment, 'Justified');
});
test('formats figure and table captions centered with reduced size', async () => {
  const fig = paragraph('图 1 系统总体架构图');
  const tbl = paragraph('表 2.1 性能对比结果');
  const sentence = paragraph('图 1 展示了当前系统的整体运行流程。');
  const res = await formatting.apply({ preset: 'academic', formatCaptions: true }, richHost({ paragraphs: [fig, tbl, sentence] }));
  assert.equal(res.captions, 2);
  assert.equal(fig.alignment, 'Centered');
  assert.equal(fig.firstLineIndent, 0);
  assert.equal(fig.font.size, 10.5);
  assert.equal(tbl.alignment, 'Centered');
  assert.equal(sentence.alignment, 'Justified');
});
test('inspect summarizes 4-level headings, tables, images and captions without mutating anything', async () => {
  const items = [paragraph('1.1.1.1 指标'), paragraph('图 1 示意图')];
  const table = makeTable(2, false);
  const pic = makePicture(600, 300, false);
  const res = await formatting.inspect({ preset: 'academic', detectHeadings: true, formatTables: true, formatImages: true, formatCaptions: true }, richHost({ paragraphs: items, tables: [table], inlinePictures: [pic] }));
  assert.equal(res.headingLevels[4], 1);
  assert.equal(res.captions, 1);
  assert.equal(res.tables, 1);
  assert.equal(res.images, 1);
  assert.equal(res.resizedImages, 1);
  assert.equal(table.autoFitted, false);
  assert.equal(pic.width, 600);
  assert.equal(items[0].font.name, undefined);
});
test('warns and skips inline pictures gracefully when WordApi 1.2 is unavailable', async () => {
  const pic = makePicture(600, 300, false);
  const res = await formatting.apply({ formatImages: true }, richHost({ inlinePictures: [pic], supportApi12: false }));
  assert.equal(res.images, 0);
  assert.equal(res.warnings.length, 1);
  assert.equal(pic.width, 600);
});
