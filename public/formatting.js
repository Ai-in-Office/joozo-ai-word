(function (global) {
  'use strict';
  const CM_TO_PT = 72 / 2.54;
  const MIN_IMAGE_ICON_PT = 36;
  const MAX_TABLES = 200;
  const MAX_TABLE_ROWS = 200;
  const MAX_IMAGES = 500;
  const TABLE_STYLES = ['grid', 'threeLine', 'clean'];
  const PRESETS = {
    business: {
      label: '通用办公',
      tag: '推荐',
      summary: '宋体12pt · 4级标题 · 网格表',
      font: '宋体', size: 12,
      headingFont: '黑体', headingSizes: [18, 16, 14, 12],
      lineMultiple: 1.5, indentChars: 2, before: 0, after: 6, alignment: 'Justified',
      marginCm: 2.54,
      tableStyle: 'grid', tableFont: '宋体', tableSize: 10.5, tableHeaderBg: '#F1F5F9', tableBorderColor: '#94A3B8', tableInnerBorderColor: '#CBD5E1',
      imageMaxWidthCm: 14.5, imageAlignment: 'Centered'
    },
    report: {
      label: '标准公文',
      tag: 'GB/T 9704',
      summary: '仿宋16pt · 4级标准 · 黑框表',
      font: '仿宋', size: 16,
      headingFont: '黑体', headingSizes: [16, 16, 16, 16],
      headingFonts: ['黑体', '楷体', '仿宋', '仿宋'],
      headingBolds: [false, false, true, false],
      lineMultiple: 1.81, indentChars: 2, before: 0, after: 0, alignment: 'Justified',
      marginCm: 2.8, marginsBox: { top: 3.7, bottom: 3.5, left: 2.8, right: 2.6 },
      tableStyle: 'grid', tableFont: '仿宋', tableSize: 10.5, tableHeaderBg: '#F3F4F6', tableBorderColor: '#111827', tableInnerBorderColor: '#374151',
      imageMaxWidthCm: 15, imageAlignment: 'Centered'
    },
    academic: {
      label: '学术论文',
      tag: '三线表',
      summary: '宋体12pt · 4级标题 · 题注居中',
      font: '宋体', size: 12,
      headingFont: '黑体', headingSizes: [16, 14, 13, 12], centerH1: true,
      lineMultiple: 1.5, indentChars: 2, before: 0, after: 0, alignment: 'Justified',
      marginCm: 2.54,
      tableStyle: 'threeLine', tableFont: '宋体', tableSize: 10.5, tableHeaderBg: '', tableBorderColor: '#111827', tableInnerBorderColor: '#111827',
      imageMaxWidthCm: 13.5, imageAlignment: 'Centered'
    },
    proposal: {
      label: '方案 / 标书',
      tag: '商务蓝灰',
      summary: '微软雅黑10.5pt · 4级标题 · 蓝灰表',
      font: '微软雅黑', size: 10.5,
      headingFont: '微软雅黑', headingSizes: [18, 15, 13, 11.5],
      lineMultiple: 1.4, indentChars: 2, before: 0, after: 4, alignment: 'Justified',
      marginCm: 2.54,
      tableStyle: 'grid', tableFont: '微软雅黑', tableSize: 10, tableHeaderBg: '#E8EEF5', tableBorderColor: '#1E3A5F', tableInnerBorderColor: '#CBD5E1',
      imageMaxWidthCm: 14.8, imageAlignment: 'Centered'
    },
    contract: {
      label: '合同 / 协议',
      tag: '紧凑条文',
      summary: '宋体11pt · 无缩进 · 黑白网格表',
      font: '宋体', size: 11,
      headingFont: '黑体', headingSizes: [16, 13, 11.5, 11],
      lineMultiple: 1.4, indentChars: 0, before: 0, after: 4, alignment: 'Justified',
      marginCm: 2.2,
      tableStyle: 'grid', tableFont: '宋体', tableSize: 10, tableHeaderBg: '#F3F4F6', tableBorderColor: '#1F2937', tableInnerBorderColor: '#9CA3AF',
      imageMaxWidthCm: 14.5, imageAlignment: 'Centered'
    },
    reading: {
      label: '简洁阅读',
      tag: '清爽',
      summary: '微软雅黑11pt · 无缩进 · 横线表',
      font: '微软雅黑', size: 11,
      headingFont: '微软雅黑', headingSizes: [20, 16, 13, 11.5],
      lineMultiple: 1.5, indentChars: 0, before: 0, after: 8, alignment: 'Left',
      marginCm: 2.54,
      tableStyle: 'clean', tableFont: '微软雅黑', tableSize: 10, tableHeaderBg: '#F8FAFC', tableBorderColor: '#1E293B', tableInnerBorderColor: '#E2E8F0',
      imageMaxWidthCm: 15, imageAlignment: 'Centered'
    }
  };
  function parseColor(value, fallback) {
    if (value === '' || value === null || typeof value === 'undefined') return '';
    if (typeof value !== 'string' || !/^#[0-9a-fA-F]{6}$/.test(value.trim())) {
      throw new Error('请填写有效的 6 位十六进制颜色值（如 #F1F5F9）');
    }
    return value.trim().toUpperCase();
  }
  function options(input = {}) {
    const presetKey = input.preset || 'business';
    if (!Object.prototype.hasOwnProperty.call(PRESETS, presetKey)) throw new Error('请选择有效的排版预设');
    const preset = PRESETS[presetKey];
    const value = {
      ...preset,
      detectHeadings: false,
      margins: false,
      formatTables: false,
      formatImages: false,
      formatCaptions: false,
      ...input,
      preset: presetKey
    };
    // Preserve custom marginsBox from preset only when caller did not override marginCm.
    if (Object.prototype.hasOwnProperty.call(input, 'marginCm') && Number(input.marginCm) !== preset.marginCm && !input.marginsBox) {
      value.marginsBox = null;
    }
    // When caller changes headingFont away from preset default without specifying headingFonts, unify all 4 levels.
    if (Object.prototype.hasOwnProperty.call(input, 'headingFont') && input.headingFont !== preset.headingFont && !input.headingFonts) {
      value.headingFonts = null;
    }
    const labels = { size: '正文字号', lineMultiple: '行距', indentChars: '首行缩进', before: '段前间距', after: '段后间距', marginCm: '页边距', tableSize: '表格字号', imageMaxWidthCm: '图片最大宽度' };
    for (const [key, min, max] of [['size', 8, 36], ['lineMultiple', 1, 3], ['indentChars', 0, 4], ['before', 0, 36], ['after', 0, 36], ['marginCm', 1, 5], ['tableSize', 7, 24], ['imageMaxWidthCm', 4, 18]]) {
      if ((typeof value[key] === 'string' && !value[key].trim()) || value[key] === null || typeof value[key] === 'boolean') throw new Error('请填写' + labels[key]);
      value[key] = Number(value[key]);
      if (!Number.isFinite(value[key]) || value[key] < min || value[key] > max) throw new Error(labels[key] + '需在 ' + min + '–' + max + ' 之间');
    }
    if (!['Left', 'Justified', 'Centered', 'Right'].includes(value.alignment)) throw new Error('对齐方式无效');
    if (!['Centered', 'Left', 'Right'].includes(value.imageAlignment)) throw new Error('图片对齐方式无效');
    if (!['document', 'selection'].includes(value.scope || 'document')) throw new Error('应用范围无效');
    if (!TABLE_STYLES.includes(value.tableStyle)) throw new Error('表格样式无效');
    if (typeof value.font !== 'string' || !value.font.trim() || value.font.length > 60) throw new Error('请填写有效字体名称');
    if (typeof value.headingFont !== 'string' || !value.headingFont.trim() || value.headingFont.length > 60) throw new Error('请填写有效标题字体');
    if (typeof value.tableFont !== 'string' || !value.tableFont.trim() || value.tableFont.length > 60) throw new Error('请填写有效表格字体');
    value.tableHeaderBg = parseColor(value.tableHeaderBg, '');
    value.tableBorderColor = parseColor(value.tableBorderColor, '#94A3B8') || '#94A3B8';
    value.tableInnerBorderColor = parseColor(value.tableInnerBorderColor, '#CBD5E1') || '#CBD5E1';
    if (!Array.isArray(value.headingSizes) || (value.headingSizes.length !== 3 && value.headingSizes.length !== 4)) {
      throw new Error('请填写四级标题字号');
    }
    value.headingSizes = value.headingSizes.map(size => {
      if (size === '' || size === null || typeof size === 'boolean' || !Number.isFinite(Number(size)) || Number(size) < 8 || Number(size) > 48) throw new Error('标题字号需在 8–48 磅之间');
      return Number(size);
    });
    if (value.headingSizes.length === 3) {
      // Backward compatibility for saved 3-level preferences from older versions.
      const fallbackH4 = preset.headingSizes[3] || Math.max(8, Math.min(value.headingSizes[2], value.size));
      value.headingSizes = [...value.headingSizes, fallbackH4];
    }
    if (value.marginsBox) {
      const normalized = {};
      for (const side of ['top', 'bottom', 'left', 'right']) {
        const num = Number(value.marginsBox[side]);
        if (!Number.isFinite(num) || num < 1 || num > 5) throw new Error('页边距需在 1–5 之间');
        normalized[side] = num;
      }
      value.marginsBox = normalized;
    }
    value.scope = value.scope || 'document';
    value.detectHeadings = !!value.detectHeadings;
    value.margins = !!value.margins;
    value.formatTables = !!value.formatTables;
    value.formatImages = !!value.formatImages;
    value.formatCaptions = !!value.formatCaptions;
    if (value.margins && value.scope === 'selection') throw new Error('页边距只能应用于整篇文档');
    return value;
  }
  function classify(paragraph, settings) {
    if (!paragraph.text.trim()) return { skip: 'empty' };
    if (!paragraph.parentTableOrNullObject.isNullObject) return { skip: 'table' };
    const style = paragraph.styleBuiltIn || '';
    const heading = /^Heading([1-9])$/i.exec(style);
    if (heading) return { kind: 'heading', level: Number(heading[1]) };
    if (style === 'Title' || style === 'Subtitle') return { kind: style === 'Title' ? 'title' : 'subtitle', level: style === 'Title' ? 1 : 3 };
    if (paragraph.isListItem) return { kind: 'list' };
    // Preserve TOCs, captions, quotes and custom styles instead of flattening them.
    if (!['Normal', 'BodyText', 'BodyText2', 'BodyText3', 'NormalIndent', ''].includes(style)) return { skip: 'style' };
    const text = paragraph.text.trim();
    const isSentence = /[。！？；.!?;]$/.test(text);
    if (settings.formatCaptions && text.length <= 50 && !isSentence && /^(?:图|表|Figure|Table)\s*\d+(?:[.\-]\d+)*(?:\s+|[:：])\S/i.test(text)) {
      return { kind: 'caption' };
    }
    if (settings.detectHeadings && text.length <= 60 && !isSentence) {
      // Match deepest numbered levels first to avoid truncating 1.1.1.1 into 1.1.1 or 1.1.
      if (/^\d+\.\d+\.\d+\.\d+\s+\S/.test(text)) return { kind: 'heading', level: 4, detected: true };
      if (text.length <= 30 && /^[（(]\d{1,2}[）)]\s*\S/.test(text)) return { kind: 'heading', level: 4, detected: true };
      if (/^\d+\.\d+\.\d+\s+\S/.test(text)) return { kind: 'heading', level: 3, detected: true };
      if (/^第[一二三四五六七八九十百零〇\d]+节\s*\S/.test(text)) return { kind: 'heading', level: 2, detected: true };
      if (/^[（(][一二三四五六七八九十百]+[）)]\s*\S/.test(text)) return { kind: 'heading', level: 2, detected: true };
      if (/^\d+\.\d+\s+\S/.test(text)) return { kind: 'heading', level: 2, detected: true };
      if (text.length <= 35 && /^\d{1,2}(?:\.(?!\d)\s*|、\s*)\S/.test(text)) return { kind: 'heading', level: 3, detected: true };
      if (/^(第[一二三四五六七八九十百零〇\d]+[章篇部]|[一二三四五六七八九十百]+、)\s*\S/.test(text)) return { kind: 'heading', level: 1, detected: true };
    }
    return { kind: 'body' };
  }
  function setBorder(target, location, type, width, color) {
    if (!target || typeof target.getBorder !== 'function') return;
    const border = target.getBorder(location);
    if (!border) return;
    border.type = type;
    if (type !== 'None') {
      if (typeof width === 'number') border.width = width;
      if (color) border.color = color;
    }
  }
  function applyTableBorders(table, headerRow, settings) {
    const outer = settings.tableBorderColor;
    const inner = settings.tableInnerBorderColor;
    if (settings.tableStyle === 'threeLine') {
      setBorder(table, 'Top', 'Single', 1.5, outer);
      setBorder(table, 'Bottom', 'Single', 1.5, outer);
      setBorder(table, 'Left', 'None');
      setBorder(table, 'Right', 'None');
      setBorder(table, 'InsideVertical', 'None');
      setBorder(table, 'InsideHorizontal', 'None');
      if (headerRow) setBorder(headerRow, 'Bottom', 'Single', 0.75, outer);
      return;
    }
    if (settings.tableStyle === 'clean') {
      setBorder(table, 'Top', 'Single', 1, outer);
      setBorder(table, 'Bottom', 'Single', 1, outer);
      setBorder(table, 'Left', 'None');
      setBorder(table, 'Right', 'None');
      setBorder(table, 'InsideVertical', 'None');
      setBorder(table, 'InsideHorizontal', 'Single', 0.5, inner);
      if (headerRow) setBorder(headerRow, 'Bottom', 'Single', 0.75, outer);
      return;
    }
    setBorder(table, 'Top', 'Single', 0.75, outer);
    setBorder(table, 'Bottom', 'Single', 0.75, outer);
    setBorder(table, 'Left', 'Single', 0.75, outer);
    setBorder(table, 'Right', 'Single', 0.75, outer);
    setBorder(table, 'InsideHorizontal', 'Single', 0.5, inner);
    setBorder(table, 'InsideVertical', 'Single', 0.5, inner);
  }
  function applyTableStyle(table, rows, settings) {
    if (typeof table.autoFitWindow === 'function') table.autoFitWindow();
    const rowCount = typeof table.rowCount === 'number' ? table.rowCount : rows.length;
    const hasHeader = rowCount >= 2;
    if (hasHeader && table.isUniform !== false) {
      table.headerRowCount = 1;
    }
    const headerRow = hasHeader && rows.length > 0 ? rows[0] : null;
    applyTableBorders(table, headerRow, settings);
    if (rows.length > MAX_TABLE_ROWS) {
      if (table.font) {
        table.font.name = settings.tableFont;
        table.font.size = settings.tableSize;
      }
      return;
    }
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (row.font) {
        row.font.name = settings.tableFont;
        row.font.size = settings.tableSize;
      }
      row.verticalAlignment = 'Center';
      if (typeof row.setCellPadding === 'function') {
        row.setCellPadding('Top', 4);
        row.setCellPadding('Bottom', 4);
        row.setCellPadding('Left', 6);
        row.setCellPadding('Right', 6);
      }
      if (i === 0 && hasHeader) {
        if (row.font) row.font.bold = true;
        if (settings.tableHeaderBg) row.shadingColor = settings.tableHeaderBg;
      }
    }
  }
  function computeImageMaxWidthPt(settings) {
    let maxPt = settings.imageMaxWidthCm * CM_TO_PT;
    if (settings.margins) {
      const leftCm = settings.marginsBox ? settings.marginsBox.left : settings.marginCm;
      const rightCm = settings.marginsBox ? settings.marginsBox.right : settings.marginCm;
      const printableCm = Math.max(4, 21 - leftCm - rightCm - 0.2);
      maxPt = Math.min(maxPt, printableCm * CM_TO_PT);
    }
    return maxPt;
  }
  function headingStyleForLevel(level, settings) {
    const idx = Math.min(Math.max(level, 1), 4) - 1;
    const font = (Array.isArray(settings.headingFonts) && settings.headingFonts[idx]) || settings.headingFont;
    const bold = Array.isArray(settings.headingBolds) && typeof settings.headingBolds[idx] === 'boolean'
      ? settings.headingBolds[idx]
      : true;
    return { font, size: settings.headingSizes[idx], bold };
  }
  async function run(input, host, dryRun) {
    const settings = options(input);
    const supports = host.supports || (() => false);
    if (!supports('WordApi', '1.3')) throw new Error('文档排版需要支持 WordApi 1.3 的 Word 客户端');
    if (settings.margins && !supports('WordApiDesktop', '1.3')) throw new Error('此客户端不支持页边距设置，请取消该选项');
    const result = {
      formatted: 0, headings: 0, skipped: 0, sections: 0, detected: 0,
      tables: 0, nestedTables: 0,
      images: 0, resizedImages: 0, skippedImages: 0,
      captions: 0,
      counts: { body: 0, list: 0, heading: 0, caption: 0, table: 0, style: 0, empty: 0 },
      headingLevels: { 1: 0, 2: 0, 3: 0, 4: 0 },
      samples: [],
      warnings: []
    };
    await host.Word.run(async ctx => {
      const selection = settings.scope === 'selection' ? ctx.document.getSelection() : null;
      if (selection) { selection.load('text'); await ctx.sync(); if (!selection.text.trim()) throw new Error('请先在 Word 中选中需要排版的文字'); }
      const targetRange = selection || ctx.document.body;
      const paragraphs = targetRange.paragraphs;
      paragraphs.load('items/text,items/styleBuiltIn,items/isListItem');
      const sections = settings.margins ? ctx.document.sections : null;
      if (sections) sections.load('items');
      const tables = settings.formatTables && targetRange.tables ? targetRange.tables : null;
      if (settings.formatTables && !tables) result.warnings.push('当前环境不支持读取表格集合，已跳过表格格式化。');
      if (tables) tables.load('items/rowCount,items/isUniform');
      const canReadImages = settings.formatImages && supports('WordApi', '1.2') && !!targetRange.inlinePictures;
      if (settings.formatImages && !canReadImages) result.warnings.push('当前环境不支持读取内联图片，已跳过图片格式化。');
      const inlinePictures = canReadImages ? targetRange.inlinePictures : null;
      if (inlinePictures) inlinePictures.load('items/width,items/height,items/lockAspectRatio');
      await ctx.sync();
      if (paragraphs.items.length > 5000) throw new Error('文档超过 5,000 段，请分批选择段落排版');
      for (const p of paragraphs.items) p.parentTableOrNullObject.load('isNullObject');
      const tableItems = tables ? tables.items : [];
      if (tableItems.length > MAX_TABLES) {
        result.warnings.push(`表格超过 ${MAX_TABLES} 个，仅处理前 ${MAX_TABLES} 个顶层表格。`);
      }
      const scopedTables = tableItems.slice(0, MAX_TABLES);
      for (const table of scopedTables) {
        if (table.parentTableOrNullObject) table.parentTableOrNullObject.load('isNullObject');
        if (table.rows) table.rows.load('items');
      }
      const pictureItems = inlinePictures ? inlinePictures.items : [];
      if (pictureItems.length > MAX_IMAGES) {
        result.warnings.push(`图片超过 ${MAX_IMAGES} 张，仅处理前 ${MAX_IMAGES} 张内联图片。`);
      }
      const scopedPictures = pictureItems.slice(0, MAX_IMAGES);
      for (const pic of scopedPictures) {
        if (pic.parentTableOrNullObject) pic.parentTableOrNullObject.load('isNullObject');
        if (pic.paragraph) pic.paragraph.load('isListItem');
      }
      await ctx.sync();
      // Read all host data and build the plan before queuing any mutation.
      const plan = paragraphs.items.map(p => ({ p, ...classify(p, settings) }));
      for (const item of plan) {
        if (item.skip) { result.skipped++; result.counts[item.skip]++; continue; }
        result.formatted++;
        const heading = ['heading', 'title', 'subtitle'].includes(item.kind);
        if (item.kind === 'caption') {
          result.captions++;
          result.counts.caption++;
        } else {
          result.counts[heading ? 'heading' : item.kind]++;
        }
        if (heading) {
          result.headings++;
          const levelKey = Math.min(Math.max(item.level, 1), 4);
          result.headingLevels[levelKey]++;
          if (item.detected) result.detected++;
          if (result.samples.length < 8) result.samples.push({ text: item.p.text.slice(0, 100), level: item.level, detected: !!item.detected });
        }
      }
      const topTables = [];
      for (const table of scopedTables) {
        if (table.parentTableOrNullObject && !table.parentTableOrNullObject.isNullObject) {
          result.nestedTables++;
          continue;
        }
        topTables.push(table);
      }
      result.tables = topTables.length;
      const maxWidthPt = computeImageMaxWidthPt(settings);
      const imagePlan = [];
      for (const pic of scopedPictures) {
        const inTable = pic.parentTableOrNullObject && !pic.parentTableOrNullObject.isNullObject;
        const isTinyIcon = typeof pic.width === 'number' && pic.width > 0 && pic.width < MIN_IMAGE_ICON_PT &&
          typeof pic.height === 'number' && pic.height > 0 && pic.height < MIN_IMAGE_ICON_PT;
        if (inTable || isTinyIcon) {
          result.skippedImages++;
          continue;
        }
        const needsResize = typeof pic.width === 'number' && pic.width > maxWidthPt;
        result.images++;
        if (needsResize) result.resizedImages++;
        imagePlan.push({ pic, needsResize });
      }
      if (sections) result.sections = sections.items.length;
      if (dryRun) return;
      // 1. Format body, heading, list, caption and (when enabled) table cell paragraphs.
      for (const item of plan) {
        const { p, kind, level, detected } = item;
        if (item.skip) {
          if (item.skip === 'table' && settings.formatTables) {
            p.font.name = settings.tableFont;
            p.font.size = settings.tableSize;
            p.firstLineIndent = 0; p.leftIndent = 0; p.rightIndent = 0;
            p.spaceBefore = 2; p.spaceAfter = 2;
            p.lineSpacing = settings.tableSize * 1.15;
          }
          continue;
        }
        if (kind === 'caption') {
          const captionSize = Math.max(9, Math.min(settings.tableSize, settings.size - 1));
          p.font.name = settings.font;
          p.font.size = captionSize;
          p.alignment = 'Centered';
          p.firstLineIndent = 0; p.leftIndent = 0; p.rightIndent = 0;
          p.spaceBefore = 4; p.spaceAfter = 6;
          p.lineSpacing = captionSize * 1.25;
          continue;
        }
        const heading = ['heading', 'title', 'subtitle'].includes(kind);
        if (heading) {
          const style = headingStyleForLevel(level, settings);
          if (detected) p.styleBuiltIn = 'Heading' + Math.min(level, 4);
          p.font.name = style.font;
          p.font.size = style.size;
          p.font.bold = style.bold;
          if (!p.isListItem) {
            p.alignment = (kind === 'title' || (settings.centerH1 && level === 1)) ? 'Centered' : 'Left';
            p.firstLineIndent = 0; p.leftIndent = 0; p.rightIndent = 0;
          }
          const spaceBeforeMap = [14, 10, 8, 6];
          const spaceAfterMap = [8, 6, 4, 3];
          const idx = Math.min(Math.max(level, 1), 4) - 1;
          p.spaceBefore = spaceBeforeMap[idx];
          p.spaceAfter = spaceAfterMap[idx];
          p.lineSpacing = Math.max(18, style.size * 1.4);
        } else {
          p.font.name = settings.font;
          p.font.size = settings.size;
          p.spaceBefore = settings.before; p.spaceAfter = settings.after;
          p.lineSpacing = 12 * settings.lineMultiple;
          if (kind !== 'list') {
            p.alignment = settings.alignment;
            p.firstLineIndent = settings.indentChars * settings.size;
            p.leftIndent = 0; p.rightIndent = 0;
          }
        }
      }
      // 2. Format top-level tables (borders, header row, shading, padding, autofit).
      for (const table of topTables) {
        const rows = table.rows && Array.isArray(table.rows.items) ? table.rows.items : [];
        applyTableStyle(table, rows, settings);
      }
      // 3. Format inline pictures (lock aspect ratio, cap max width, center paragraph without indent).
      for (const { pic, needsResize } of imagePlan) {
        pic.lockAspectRatio = true;
        if (needsResize) pic.width = maxWidthPt;
        if (pic.paragraph && !pic.paragraph.isListItem) {
          pic.paragraph.alignment = settings.imageAlignment;
          pic.paragraph.firstLineIndent = 0;
          pic.paragraph.leftIndent = 0;
          pic.paragraph.rightIndent = 0;
          pic.paragraph.spaceBefore = 6;
          pic.paragraph.spaceAfter = 4;
        }
      }
      // 4. Apply page margins when explicitly enabled and supported.
      if (sections) for (const section of sections.items) {
        if (settings.marginsBox) {
          section.pageSetup.topMargin = settings.marginsBox.top * CM_TO_PT;
          section.pageSetup.bottomMargin = settings.marginsBox.bottom * CM_TO_PT;
          section.pageSetup.leftMargin = settings.marginsBox.left * CM_TO_PT;
          section.pageSetup.rightMargin = settings.marginsBox.right * CM_TO_PT;
        } else {
          const points = settings.marginCm * CM_TO_PT;
          section.pageSetup.topMargin = points; section.pageSetup.bottomMargin = points;
          section.pageSetup.leftMargin = points; section.pageSetup.rightMargin = points;
        }
      }
      await ctx.sync();
    });
    return result;
  }
  const apply = (input, host) => run(input, host, false);
  const inspect = (input, host) => run(input, host, true);
  global.WordFormatting = { PRESETS, options, classify, apply, inspect };
  if (typeof module !== 'undefined' && module.exports) module.exports = global.WordFormatting;
})(typeof window !== 'undefined' ? window : globalThis);
