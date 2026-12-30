(function (global) {
  'use strict';
  const CM_TO_PT = 72 / 2.54;
  const MIN_IMAGE_ICON_PT = 36;
  const MAX_TABLES = 200;
  const MAX_TABLE_ROWS = 200;
  const MAX_IMAGES = 500;
  // 从投标源文件 word/media/image1.png 原样内嵌，避免网络受限时页眉 Logo 丢失。
  const WEINET_HEADER_LOGO = 'data:image/png;base64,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';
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
    },
    // 从北京微网通联投标上海浦发的《技术文件》《商务文件》实测提取：
    // 正文内容 / 1–4 级标题 / 页面设置 / 页眉页脚 / 表格
    weinetBid: {
      label: '微网投标',
      tag: '实测提取',
      summary: '宋体12pt · 1.5倍行距 · 4级标题 · 页眉页脚',
      font: '宋体', size: 12,
      headingFont: '宋体', headingSizes: [22, 16, 14, 12],
      headingFonts: ['宋体', '宋体', '宋体', '宋体'],
      headingBolds: [true, true, true, true],
      headingAlignments: ['Centered', 'Left', 'Left', 'Left'],
      headingSpaceBefore: [6, 6, 6, 6],
      headingSpaceAfter: [6, 6, 6, 6],
      headingLineMultiple: 1.5,
      lineMultiple: 1.5, indentChars: 2, before: 6, after: 6, alignment: 'Justified',
      marginCm: 2.54,
      defaultMargins: true,
      formatHeaderFooter: true,
      marginsBox: { top: 3.17, bottom: 3.17, left: 2.54, right: 2.54 },
      landscapeMarginsBox: { top: 2.54, bottom: 2.54, left: 3.17, right: 3.17 },
      pageSize: 'A4', headerDistanceCm: 1.5, footerDistanceCm: 2.0,
      repeatHeaderFooter: true,
      headerLeftImage: WEINET_HEADER_LOGO,
      headerLeftWidthCm: 3.0,
      headerText: '北京微网通联股份有限公司',
      headerAlignment: 'Right',
      headerFont: '宋体', headerSize: 9,
      headerBorder: { style: 'single', width: 0.75, color: '#000000' },
      footerLeft: '版权所有©北京微网通联股份有限公司-',
      footerMid: '保密文件',
      footerRight: '-',
      footerFont: '宋体', footerSize: 9,
      footerPageNumber: true,
      tableStyle: 'grid', tableFont: '宋体', tableSize: 12, tableHeaderBg: '#B8CCE4', tableBorderColor: '#A6A6A6', tableInnerBorderColor: '#A6A6A6',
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
    const defaultHeaderFooterFont = ['微软雅黑', '宋体', '仿宋', '楷体', '黑体'].includes(preset.font) ? preset.font : '宋体';
    const value = {
      pageSize: 'A4',
      headerDistanceCm: 1.5,
      footerDistanceCm: 2.0,
      headerText: '',
      headerFont: defaultHeaderFooterFont,
      headerSize: 9,
      footerLeft: '',
      footerMid: '',
      footerRight: '',
      footerFont: defaultHeaderFooterFont,
      footerSize: 9,
      footerPageNumber: false,
      ...preset,
      detectHeadings: false,
      margins: !!preset.defaultMargins,
      formatHeaderFooter: !!preset.formatHeaderFooter,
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
    const alignmentValues = ['Left', 'Justified', 'Centered', 'Right'];
    if (Array.isArray(value.headingAlignments)
      && (value.headingAlignments.length !== 4 || value.headingAlignments.some(align => !alignmentValues.includes(align)))) {
      throw new Error('标题对齐方式需按四级标题分别设置');
    }
    for (const [key, label] of [['headingSpaceBefore', '标题段前'], ['headingSpaceAfter', '标题段后']]) {
      if (!Array.isArray(value[key])) continue;
      if (value[key].length !== 4) throw new Error(label + '需按四级标题分别设置');
      value[key] = value[key].map(num => {
        const parsed = Number(num);
        if (!Number.isFinite(parsed) || parsed < 0 || parsed > 72) throw new Error(label + '需在 0–72 磅之间');
        return parsed;
      });
    }
    if (value.headingLineMultiple !== null && typeof value.headingLineMultiple !== 'undefined') {
      value.headingLineMultiple = Number(value.headingLineMultiple);
      if (!Number.isFinite(value.headingLineMultiple) || value.headingLineMultiple < 1 || value.headingLineMultiple > 3) {
        throw new Error('标题行距需在 1–3 倍之间');
      }
    }
    if (value.pageSize && !['A4', 'A3', 'Letter'].includes(value.pageSize)) throw new Error('纸张规格无效');
    for (const [key, label] of [['headerDistanceCm', '页眉距顶'], ['footerDistanceCm', '页脚距底'], ['headerSize', '页眉字号'], ['footerSize', '页脚字号']]) {
      if (value[key] === null || typeof value[key] === 'undefined') continue;
      if (typeof value[key] === 'string' && !value[key].trim()) throw new Error('请填写' + label);
      if (typeof value[key] === 'boolean') throw new Error('请填写' + label);
      value[key] = Number(value[key]);
      const min = key.endsWith('Size') ? 6 : 0.1;
      const max = key.endsWith('Size') ? 18 : 5;
      if (!Number.isFinite(value[key]) || value[key] < min || value[key] > max) throw new Error(label + '需在 ' + min + '–' + max + ' 之间');
    }
    if (value.headerAlignment && !alignmentValues.includes(value.headerAlignment)) throw new Error('页眉对齐方式无效');
    for (const key of ['headerText', 'headerLeftImage', 'footerLeft', 'footerMid', 'footerRight']) {
      if (value[key] === null || typeof value[key] === 'undefined') continue;
      const maxLength = key === 'headerLeftImage' && value[key].startsWith('data:image/') ? 200000 : 300;
      if (typeof value[key] !== 'string' || value[key].length > maxLength) throw new Error('页眉页脚内容过长');
    }
    if (value.headerBorder) {
      if (!['single', 'double', 'none'].includes(value.headerBorder.style)) throw new Error('页眉底边线样式无效');
      value.headerBorder = {
        ...value.headerBorder,
        width: Number(value.headerBorder.width),
        color: parseColor(value.headerBorder.color, '#000000')
      };
      if (!Number.isFinite(value.headerBorder.width) || value.headerBorder.width < 0.25 || value.headerBorder.width > 6) {
        throw new Error('页眉底边线宽度无效');
      }
    }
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
    for (const key of ['marginsBox', 'landscapeMarginsBox']) {
      if (!value[key]) continue;
      const normalized = {};
      for (const side of ['top', 'bottom', 'left', 'right']) {
        const num = Number(value[key][side]);
        if (!Number.isFinite(num) || num < 1 || num > 5) throw new Error('页边距需在 1–5 之间');
        normalized[side] = num;
      }
      value[key] = normalized;
    }
    value.scope = value.scope || 'document';
    value.detectHeadings = !!value.detectHeadings;
    value.margins = !!value.margins;
    value.formatHeaderFooter = !!value.formatHeaderFooter;
    value.formatTables = !!value.formatTables;
    value.formatImages = !!value.formatImages;
    value.formatCaptions = !!value.formatCaptions;
    if (value.margins && value.scope === 'selection') throw new Error('页边距只能应用于整篇文档');
    if (value.formatHeaderFooter && value.scope === 'selection') throw new Error('页眉页脚只能应用于整篇文档');
    return value;
  }
  function classify(paragraph, settings) {
    if (!paragraph.text.trim()) return { skip: 'empty' };
    if (!paragraph.parentTableOrNullObject.isNullObject) return { skip: 'table' };
    // The source tender documents define 1–6 级标题 styles, where 4/5/6 share the
    // same 12pt bold left-aligned spec. Cap them at the deepest supported level.
    const customHeading = /(?:^|[\s_])([1-6])\s*级标题(?:[\s_].*)?$/i.exec(paragraph.style || '');
    if (customHeading) return { kind: 'heading', level: Math.min(Number(customHeading[1]), 4) };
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
    return {
      font,
      size: settings.headingSizes[idx],
      bold,
      alignment: (Array.isArray(settings.headingAlignments) && settings.headingAlignments[idx]) || null,
      spaceBefore: (Array.isArray(settings.headingSpaceBefore) && settings.headingSpaceBefore[idx]) ?? [14, 10, 8, 6][idx],
      spaceAfter: (Array.isArray(settings.headingSpaceAfter) && settings.headingSpaceAfter[idx]) ?? [8, 6, 4, 3][idx],
      lineMultiple: settings.headingLineMultiple || null
    };
  }
  function pageSizePoints(name) {
    return {
      A4: { width: 21 * CM_TO_PT, height: 29.7 * CM_TO_PT },
      A3: { width: 29.7 * CM_TO_PT, height: 42 * CM_TO_PT },
      Letter: { width: 8.5 * 72, height: 11 * 72 }
    }[name] || { width: 21 * CM_TO_PT, height: 29.7 * CM_TO_PT };
  }
  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    for (let i = 0; i < bytes.length; i += 0x8000) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    }
    return btoa(binary);
  }
  async function loadHeaderImage(url) {
    if (!url) return '';
    if (url.startsWith('data:image/') && url.includes(';base64,')) return url.slice(url.indexOf(';base64,') + 8);
    if (typeof fetch !== 'function') return '';
    const response = await fetch(url, { cache: 'force-cache' });
    if (!response.ok) throw new Error('页眉 Logo 加载失败（HTTP ' + response.status + '）');
    return arrayBufferToBase64(await response.arrayBuffer());
  }
  function removeCellBorders(cell) {
    for (const side of ['Top', 'Bottom', 'Left', 'Right']) setBorder(cell, side, 'None');
  }
  function insertHeaderTable(header, imageBase64, settings) {
    if (typeof header.clear === 'function') header.clear();
    const table = header.insertTable(1, 2, 'Start', [['', settings.headerText || '']]);
    table.alignment = 'Centered';
    if (typeof table.autoFitWindow === 'function') table.autoFitWindow();
    table.headerRowCount = 0;
    const left = table.getCell(0, 0);
    const right = table.getCell(0, 1);
    for (const cell of [left, right]) {
      cell.verticalAlignment = 'Center';
      cell.shadingColor = '#FFFFFF';
      cell.setCellPadding('Top', 0);
      cell.setCellPadding('Bottom', 0);
      cell.setCellPadding('Left', 0);
      cell.setCellPadding('Right', 0);
      removeCellBorders(cell);
    }
    setBorder(table, 'Top', 'None');
    setBorder(table, 'Left', 'None');
    setBorder(table, 'Right', 'None');
    setBorder(table, 'InsideVertical', 'None');
    if (settings.headerBorder && settings.headerBorder.style !== 'none') {
      const borderType = settings.headerBorder.style === 'double' ? 'Double' : 'Single';
      const borderWidth = settings.headerBorder.width || 0.75;
      const borderColor = settings.headerBorder.color || '#000000';
      setBorder(table, 'Bottom', borderType, borderWidth, borderColor);
      for (const cell of [left, right]) setBorder(cell, 'Bottom', borderType, borderWidth, borderColor);
    } else {
      setBorder(table, 'Bottom', 'None');
    }
    if (imageBase64 && typeof left.body.insertInlinePictureFromBase64 === 'function') {
      left.body.clear();
      const paragraph = left.body.insertParagraph('', 'Start');
      const picture = left.body.insertInlinePictureFromBase64(imageBase64, 'Start');
      picture.lockAspectRatio = true;
      picture.width = (Number(settings.headerLeftWidthCm) || 3) * CM_TO_PT;
      paragraph.alignment = 'Left';
      paragraph.firstLineIndent = 0;
      paragraph.leftIndent = 0;
      paragraph.rightIndent = 0;
      paragraph.spaceBefore = 0;
      paragraph.spaceAfter = 0;
    }
    const leftParagraph = left.body.paragraphs.getLast();
    leftParagraph.alignment = 'Left';
    leftParagraph.spaceBefore = 0;
    leftParagraph.spaceAfter = 0;
    leftParagraph.font.name = settings.headerFont || '宋体';
    leftParagraph.font.size = settings.headerSize || 9;
    const rightParagraph = right.body.paragraphs.getLast();
    rightParagraph.alignment = settings.headerAlignment || 'Right';
    rightParagraph.firstLineIndent = 0;
    rightParagraph.leftIndent = 0;
    rightParagraph.rightIndent = 0;
    rightParagraph.spaceBefore = 0;
    rightParagraph.spaceAfter = 0;
    rightParagraph.lineSpacing = (settings.headerSize || 9) * 1.25;
    rightParagraph.font.name = settings.headerFont || '宋体';
    rightParagraph.font.size = settings.headerSize || 9;
    return table;
  }
  function insertFooterTable(footer, settings, supports) {
    if (typeof footer.clear === 'function') footer.clear();
    const table = footer.insertTable(1, 3, 'Start', [[
      settings.footerLeft || '',
      '',
      settings.footerMid || ''
    ]]);
    table.alignment = 'Centered';
    if (typeof table.autoFitWindow === 'function') table.autoFitWindow();
    table.headerRowCount = 0;
    const alignments = ['Left', 'Centered', 'Right'];
    for (let index = 0; index < 3; index++) {
      const cell = table.getCell(0, index);
      cell.body.clear();
      cell.verticalAlignment = 'Center';
      cell.shadingColor = '#FFFFFF';
      cell.setCellPadding('Top', 0);
      cell.setCellPadding('Bottom', 0);
      cell.setCellPadding('Left', 0);
      cell.setCellPadding('Right', 0);
      removeCellBorders(cell);
      const paragraph = cell.body.insertParagraph('', 'Start');
      paragraph.alignment = alignments[index];
      paragraph.firstLineIndent = 0;
      paragraph.leftIndent = 0;
      paragraph.rightIndent = 0;
      paragraph.spaceBefore = 0;
      paragraph.spaceAfter = 0;
      paragraph.lineSpacing = (settings.footerSize || 9) * 1.25;
      paragraph.font.name = settings.footerFont || '宋体';
      paragraph.font.size = settings.footerSize || 9;
    }
    const left = table.getCell(0, 0).body.paragraphs.getLast();
    const middle = table.getCell(0, 1).body.paragraphs.getLast();
    const right = table.getCell(0, 2).body.paragraphs.getLast();
    left.insertText(settings.footerLeft || '', 'Replace');
    if (settings.footerPageNumber) {
      if (supports('WordApi', '1.5')) {
        const start = middle.insertText('-', 'Replace');
        const field = start.insertField('End', 'Page', '', true);
        middle.insertText('-', 'End');
        if (!field) middle.insertText('1', 'End');
      } else {
        middle.insertText('-1-', 'Replace');
      }
    }
    const rightEdge = settings.footerRight || '';
    const rightText = settings.footerMid ? `${rightEdge}${settings.footerMid}${rightEdge}` : '';
    right.insertText(rightText, 'Replace');
    return table;
  }
  function applyPageSetup(section, settings, suppliesDesktop) {
    if (!suppliesDesktop) return false;
    const size = pageSizePoints(settings.pageSize);
    const pageWidth = Number(section.pageSetup.pageWidth);
    const pageHeight = Number(section.pageSetup.pageHeight);
    const landscape = Number.isFinite(pageWidth) && Number.isFinite(pageHeight) && pageWidth > pageHeight;
    section.pageSetup.paperSize = settings.pageSize || 'A4';
    section.pageSetup.pageWidth = landscape ? size.height : size.width;
    section.pageSetup.pageHeight = landscape ? size.width : size.height;
    if (Number.isFinite(settings.headerDistanceCm)) {
      section.pageSetup.headerDistance = settings.headerDistanceCm * CM_TO_PT;
    }
    if (Number.isFinite(settings.footerDistanceCm)) {
      section.pageSetup.footerDistance = settings.footerDistanceCm * CM_TO_PT;
    }
    return true;
  }
  function applySectionMargins(section, settings) {
    if (!settings.margins) return;
    const pageWidth = Number(section.pageSetup.pageWidth);
    const pageHeight = Number(section.pageSetup.pageHeight);
    const landscape = Number.isFinite(pageWidth) && Number.isFinite(pageHeight) && pageWidth > pageHeight;
    const box = landscape && settings.landscapeMarginsBox
      ? settings.landscapeMarginsBox
      : settings.marginsBox;
    const points = box || { top: settings.marginCm, bottom: settings.marginCm, left: settings.marginCm, right: settings.marginCm };
    section.pageSetup.topMargin = points.top * CM_TO_PT;
    section.pageSetup.bottomMargin = points.bottom * CM_TO_PT;
    section.pageSetup.leftMargin = points.left * CM_TO_PT;
    section.pageSetup.rightMargin = points.right * CM_TO_PT;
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
      const canDesktop = supports('WordApiDesktop', '1.3');
      const targetRange = selection || ctx.document.body;
      const paragraphs = targetRange.paragraphs;
      paragraphs.load('items/text,items/style,items/styleBuiltIn,items/isListItem');
      const sections = settings.margins || settings.formatHeaderFooter ? ctx.document.sections : null;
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
      const sectionItems = sections ? sections.items : [];
      if (canDesktop && sectionItems.length) {
        for (const section of sectionItems) {
          const pageSetup = section.pageSetup;
          if (pageSetup && typeof pageSetup.load === 'function') {
            pageSetup.load('pageWidth,pageHeight');
          }
        }
      }
      const tableItems = tables ? tables.items : [];
      if (tableItems.length > MAX_TABLES) {
        result.warnings.push(`表格超过 ${MAX_TABLES} 个，仅处理前 ${MAX_TABLES} 个顶层表格。`);
      }
      const scopedTables = tableItems.slice(0, MAX_TABLES).map(table => {
        const parentTable = table.parentTableOrNullObject || null;
        if (parentTable && typeof parentTable.load === 'function') parentTable.load('isNullObject');
        const rows = !dryRun && table.rows ? table.rows : null;
        if (rows && typeof rows.load === 'function') rows.load('items');
        return { table, parentTable, rows };
      });
      const pictureItems = inlinePictures ? inlinePictures.items : [];
      if (pictureItems.length > MAX_IMAGES) {
        result.warnings.push(`图片超过 ${MAX_IMAGES} 张，仅处理前 ${MAX_IMAGES} 张内联图片。`);
      }
      const scopedPictures = pictureItems.slice(0, MAX_IMAGES).map(pic => {
        const parentTable = pic.parentTableOrNullObject || null;
        if (parentTable && typeof parentTable.load === 'function') parentTable.load('isNullObject');
        const para = pic.paragraph || null;
        if (para && typeof para.load === 'function') para.load('isListItem');
        return { pic, parentTable, para };
      });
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
      for (const entry of scopedTables) {
        if (entry.parentTable && !entry.parentTable.isNullObject) {
          result.nestedTables++;
          continue;
        }
        topTables.push(entry);
      }
      result.tables = topTables.length;
      const maxWidthPt = computeImageMaxWidthPt(settings);
      const imagePlan = [];
      for (const { pic, parentTable, para } of scopedPictures) {
        const inTable = parentTable && !parentTable.isNullObject;
        const isTinyIcon = typeof pic.width === 'number' && pic.width > 0 && pic.width < MIN_IMAGE_ICON_PT &&
          typeof pic.height === 'number' && pic.height > 0 && pic.height < MIN_IMAGE_ICON_PT;
        if (inTable || isTinyIcon) {
          result.skippedImages++;
          continue;
        }
        const needsResize = typeof pic.width === 'number' && pic.width > maxWidthPt;
        result.images++;
        if (needsResize) result.resizedImages++;
        imagePlan.push({ pic, para, needsResize });
      }
      if (sections) {
        result.sections = sectionItems.length;
        if (settings.formatHeaderFooter) {
          result.headers = sectionItems.length;
          result.footers = sectionItems.length;
        }
      }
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
            p.alignment = style.alignment || ((kind === 'title' || (settings.centerH1 && level === 1)) ? 'Centered' : 'Left');
            p.firstLineIndent = 0; p.leftIndent = 0; p.rightIndent = 0;
          }
          p.spaceBefore = style.spaceBefore;
          p.spaceAfter = style.spaceAfter;
          p.lineSpacing = Math.max(18, style.size * (style.lineMultiple || 1.4));
        } else {
          p.font.name = settings.font;
          p.font.size = settings.size;
          p.spaceBefore = settings.before; p.spaceAfter = settings.after;
          p.lineSpacing = settings.size * settings.lineMultiple;
          if (kind !== 'list') {
            p.alignment = settings.alignment;
            p.firstLineIndent = settings.indentChars * settings.size;
            p.leftIndent = 0; p.rightIndent = 0;
          }
        }
      }
      // 2. Format top-level tables (borders, header row, shading, padding, autofit).
      for (const { table, rows: rowCollection } of topTables) {
        const rows = rowCollection && Array.isArray(rowCollection.items) ? rowCollection.items : [];
        applyTableStyle(table, rows, settings);
      }
      // 3. Format inline pictures (lock aspect ratio, cap max width, center paragraph without indent).
      for (const { pic, para, needsResize } of imagePlan) {
        pic.lockAspectRatio = true;
        if (needsResize) pic.width = maxWidthPt;
        if (para && !para.isListItem) {
          para.alignment = settings.imageAlignment;
          para.firstLineIndent = 0;
          para.leftIndent = 0;
          para.rightIndent = 0;
          para.spaceBefore = 6;
          para.spaceAfter = 4;
        }
      }
      // 4. Apply section page setup, margins, headers, and footers.
      if (sections) {
        result.headers = 0;
        result.footers = 0;
        result.pageSettings = 0;
        result.headerBorderApplied = 0;
        const imageBase64 = settings.formatHeaderFooter ? await loadHeaderImage(settings.headerLeftImage) : '';
        for (const section of sectionItems) {
          applySectionMargins(section, settings);
          if (settings.formatHeaderFooter) {
            if (applyPageSetup(section, settings, canDesktop)) result.pageSettings++;
            const header = section.getHeader('Primary');
            const headerTable = insertHeaderTable(header, imageBase64, settings);
            const pageNumberWarning = '当前 Word 不支持自动页码域，页脚已写入占位页码；请在桌面 Word 中重新排版。';
            if (settings.footerPageNumber && !supports('WordApi', '1.5') && !result.warnings.includes(pageNumberWarning)) {
              result.warnings.push(pageNumberWarning);
            }
            insertFooterTable(section.getFooter('Primary'), settings, supports);
            const headerParagraph = header.paragraphs.getLast();
            headerParagraph.spaceBefore = (settings.headerSize || 9) * 2;
            if (settings.headerBorder && settings.headerBorder.style !== 'none' && headerTable && typeof headerTable.getBorder === 'function') {
              result.headerBorderApplied++;
            }
            result.headers++;
            result.footers++;
          }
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
