/**
 * Kimi in Word - 智能文档助手
 * 类似 Claude in Word 的沉浸式 Office Word AI 插件
 */

(function () {
  'use strict';

  // ==========================================
  // 配置与本地存储
  // ==========================================
  const STORAGE_KEY = 'kimi_in_word_config_v1';
  const DEFAULT_CONFIG = {
    apiKey: '',
    baseUrl: 'https://api.moonshot.cn/v1',
    model: 'kimi-k2-0905-preview',
    temperature: 0.3,
    systemPrompt: '你是一位世界顶级的中文文字写作大师、资深编辑与文档分析专家。请给出专业、严谨、文笔优美、结构清晰的内容。'
  };

  let config = { ...DEFAULT_CONFIG };
  let currentSelectionText = '';
  let fullDocText = '';
  let fullDocStats = { chars: 0, paras: 0 };
  let lastGeneratedResult = '';
  let lastAction = null;
  let chatHistory = [];
  let isWordReady = false;

  // ==========================================
  // 初始化与 DOM 绑定
  // ==========================================
  document.addEventListener('DOMContentLoaded', () => {
    loadConfig();
    initTabs();
    initSelectionActions();
    initDocumentActions();
    initChat();
    initSettings();

    // 初始化 Office.js
    if (typeof Office !== 'undefined') {
      Office.onReady((info) => {
        if (info.host === Office.HostType.Word) {
          isWordReady = true;
          updateStatusBadge(true, 'Word 就绪');
          setupSelectionChangeListener();
          fetchSelectionFromWord();
          fetchFullDocumentStats();
        } else {
          updateStatusBadge(false, '浏览器预览模式');
        }
      });
    } else {
      updateStatusBadge(false, '演示模式 (无 Office 环境)');
    }
  });

  function loadConfig() {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        config = { ...DEFAULT_CONFIG, ...JSON.parse(saved) };
      }
    } catch (e) {
      console.warn('读取配置失败:', e);
    }
  }

  function saveConfig() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(config));
    } catch (e) {
      console.warn('保存配置失败:', e);
    }
  }

  function updateStatusBadge(isWord, text) {
    const badge = document.getElementById('selectionBadge');
    if (!badge) return;
    badge.querySelector('.badge-text').textContent = text;
    if (isWord) {
      badge.className = 'status-badge ready';
    } else {
      badge.className = 'status-badge';
    }
  }

  // ==========================================
  // Tab 切换逻辑
  // ==========================================
  function initTabs() {
    const tabs = document.querySelectorAll('.nav-tab');
    tabs.forEach(tab => {
      tab.addEventListener('click', () => {
        const targetId = tab.dataset.tab;
        tabs.forEach(t => t.classList.remove('active'));
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));

        tab.classList.add('active');
        const panel = document.getElementById(targetId);
        if (panel) panel.classList.add('active');

        // 切换到全文 Tab 时自动刷新文档概览
        if (targetId === 'tab-document' && isWordReady) {
          fetchFullDocumentStats();
        }
      });
    });
  }

  // ==========================================
  // Office Word API 交互
  // ==========================================
  function setupSelectionChangeListener() {
    if (!isWordReady || typeof Office === 'undefined' || !Office.context || !Office.context.document) return;
    try {
      Office.context.document.addHandlerAsync(
        Office.EventType.DocumentSelectionChanged,
        () => {
          fetchSelectionFromWord();
        }
      );
    } catch (e) {
      console.log('添加选区监听跳过:', e);
    }
  }

  async function fetchSelectionFromWord() {
    if (!isWordReady || typeof Word === 'undefined') return;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load('text');
        await context.sync();

        const text = (selection.text || '').trim();
        currentSelectionText = text;
        updateSelectionUI(text);
      });
    } catch (e) {
      console.error('抓取选区失败:', e);
    }
  }

  function updateSelectionUI(text) {
    const textarea = document.getElementById('selectionText');
    const charCount = document.getElementById('selectionCharCount');
    const badge = document.getElementById('selectionBadge');

    if (textarea && document.activeElement !== textarea) {
      textarea.value = text;
    }
    if (charCount) {
      charCount.textContent = `${text.length} 字`;
    }

    if (badge) {
      if (text.length > 0) {
        badge.className = 'status-badge has-selection';
        badge.querySelector('.badge-text').textContent = `已选 ${text.length} 字`;
      } else {
        badge.className = 'status-badge ready';
        badge.querySelector('.badge-text').textContent = 'Word 就绪';
      }
    }
  }

  async function fetchFullDocumentStats() {
    if (!isWordReady || typeof Word === 'undefined') return;
    try {
      await Word.run(async (context) => {
        const body = context.document.body;
        body.load('text, paragraphs');
        await context.sync();

        fullDocText = body.text || '';
        fullDocStats.chars = fullDocText.length;
        fullDocStats.paras = body.paragraphs ? body.paragraphs.items.length : 0;

        const charsEl = document.getElementById('docTotalChars');
        const parasEl = document.getElementById('docTotalParas');
        const statusEl = document.getElementById('docContextStatus');

        if (charsEl) charsEl.textContent = fullDocStats.chars.toLocaleString();
        if (parasEl) parasEl.textContent = fullDocStats.paras.toLocaleString();
        if (statusEl) statusEl.textContent = fullDocStats.chars > 0 ? '🟢 已就绪' : '空文档';
      });
    } catch (e) {
      console.error('读取全文失败:', e);
    }
  }

  // 替换 Word 选区文字
  async function wordReplaceSelection(textOrMd) {
    if (!isWordReady || typeof Word === 'undefined') {
      alert('未检测到 Word 宿主环境，已复制内容到剪贴板。');
      navigator.clipboard.writeText(textOrMd);
      return;
    }
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        const html = WordMarkdown.toWordHtml(textOrMd);
        selection.insertHtml(html, Word.InsertLocation.replace);
        await context.sync();
      });
      showToast('✅ 已成功替换 Word 选中文本！');
    } catch (e) {
      console.warn('insertHtml 失败，降级 insertText:', e);
      try {
        await Word.run(async (context) => {
          const selection = context.document.getSelection();
          selection.insertText(textOrMd, Word.InsertLocation.replace);
          await context.sync();
        });
        showToast('✅ 已替换选中文本');
      } catch (err) {
        alert('写入 Word 失败: ' + err.message);
      }
    }
  }

  // 在选区下方插入内容
  async function wordInsertAfterSelection(textOrMd) {
    if (!isWordReady || typeof Word === 'undefined') {
      navigator.clipboard.writeText(textOrMd);
      alert('未检测到 Word 宿主环境，已复制到剪贴板。');
      return;
    }
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        const html = WordMarkdown.toWordHtml(textOrMd);
        selection.insertHtml(html, Word.InsertLocation.after);
        await context.sync();
      });
      showToast('✅ 已在选区下方插入内容！');
    } catch (e) {
      try {
        await Word.run(async (context) => {
          const selection = context.document.getSelection();
          selection.insertParagraph(textOrMd, Word.InsertLocation.after);
          await context.sync();
        });
        showToast('✅ 已在下方插入段落');
      } catch (err) {
        alert('插入失败: ' + err.message);
      }
    }
  }

  // 在文档开头插入
  async function wordInsertDocStart(textOrMd) {
    if (!isWordReady || typeof Word === 'undefined') {
      navigator.clipboard.writeText(textOrMd);
      return;
    }
    try {
      await Word.run(async (context) => {
        const body = context.document.body;
        const html = WordMarkdown.toWordHtml(textOrMd);
        body.insertHtml(html, Word.InsertLocation.start);
        await context.sync();
      });
      showToast('✅ 已插入到文档开头！');
    } catch (e) {
      alert('插入失败: ' + e.message);
    }
  }

  // 在文档末尾追加
  async function wordInsertDocEnd(textOrMd) {
    if (!isWordReady || typeof Word === 'undefined') {
      navigator.clipboard.writeText(textOrMd);
      return;
    }
    try {
      await Word.run(async (context) => {
        const body = context.document.body;
        const html = WordMarkdown.toWordHtml(textOrMd);
        body.insertHtml(html, Word.InsertLocation.end);
        await context.sync();
      });
      showToast('✅ 已追加到文档末尾！');
    } catch (e) {
      alert('插入失败: ' + e.message);
    }
  }

  // 在当前光标处插入
  async function wordInsertAtCursor(textOrMd) {
    await wordReplaceSelection(textOrMd);
  }

  // ==========================================
  // Kimi API 调用引擎
  // ==========================================
  async function callKimi({ messages, onStreamChunk, temperature }) {
    if (!config.apiKey) {
      throw new Error('未配置 Kimi API Key，请先进入「设置」页面填写 API Key。');
    }

    const payload = {
      apiKey: config.apiKey,
      baseUrl: config.baseUrl,
      model: config.model === 'custom' ? (config.customModel || 'kimi-k2-0905-preview') : config.model,
      temperature: typeof temperature === 'number' ? temperature : config.temperature,
      messages: [
        { role: 'system', content: config.systemPrompt || DEFAULT_CONFIG.systemPrompt },
        ...messages
      ],
      stream: typeof onStreamChunk === 'function'
    };

    // 优先调用本地/同源 /api/chat 代理（处理 CORS 和 Kimi Coding User-Agent）
    const res = await fetch('/api/chat', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(errData.error || `请求失败 (${res.status})`);
    }

    // 处理流式
    if (payload.stream && res.body) {
      const reader = res.body.getReader();
      const decoder = new TextDecoder('utf-8');
      let fullContent = '';
      let buffer = '';

      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        buffer += decoder.decode(value, { stream: true });
        const lines = buffer.split('\n');
        buffer = lines.pop(); // 保留未完整的最后一行

        for (const line of lines) {
          const trimmed = line.trim();
          if (trimmed.startsWith('data: ')) {
            const dataStr = trimmed.slice(6);
            if (dataStr === '[DONE]') continue;
            try {
              const parsed = JSON.parse(dataStr);
              const delta = parsed.choices?.[0]?.delta?.content || '';
              if (delta) {
                fullContent += delta;
                onStreamChunk(fullContent, delta);
              }
            } catch (err) {
              // 忽略非 JSON 行
            }
          }
        }
      }
      return fullContent;
    }

    // 非流式
    const data = await res.json();
    return data.content || '';
  }

  // ==========================================
  // Tab 1: 划词精炼 Action 逻辑
  // ==========================================
  function initSelectionActions() {
    const textInput = document.getElementById('selectionText');
    const refreshBtn = document.getElementById('btnRefreshSelection');
    const actionBtns = document.querySelectorAll('.action-btn');
    const customPromptInput = document.getElementById('customPromptInput');
    const runCustomBtn = document.getElementById('btnRunCustomPrompt');
    const toneSelect = document.getElementById('toneSelect');

    const resultCard = document.getElementById('selectionResultCard');
    const loadingState = document.getElementById('selectionLoading');
    const renderView = document.getElementById('resultRenderView');
    const diffView = document.getElementById('resultDiffView');

    const btnViewResult = document.getElementById('btnViewResult');
    const btnViewDiff = document.getElementById('btnViewDiff');
    const btnCopyResult = document.getElementById('btnCopyResult');
    const btnRegenerate = document.getElementById('btnRegenerate');

    const btnReplace = document.getElementById('btnReplaceSelection');
    const btnInsertAfter = document.getElementById('btnInsertAfterSelection');

    // 手动刷新选区
    refreshBtn?.addEventListener('click', () => {
      fetchSelectionFromWord();
      showToast('已从 Word 同步最新选区');
    });

    // 监听输入框手动修改
    textInput?.addEventListener('input', (e) => {
      currentSelectionText = e.target.value;
      updateSelectionUI(e.target.value);
    });

    // 预设动作映射
    const actionPrompts = {
      polish: '请对以下文本进行深度润色优化。提升文笔质量、表达流畅度和专业度，消除语病，保持核心原意不变。直接输出润色后的结果，不要多余寒暄。',
      humanize: '请对以下文本进行去 AI 味改写。消除模板化套话、生硬的排比和机械的用词，使其如同人类经验丰富的写作者手写一样自然通顺、生动地道。直接输出改写结果。',
      expand: '请对以下文本进行深度扩写。在保留原有核心观点的基础上，丰富论据、补充背景阐述、增强逻辑推导与细节展开，使其篇幅更加充实。直接输出扩写结果。',
      shorten: '请对以下文本进行精简浓缩。剔除冗余字句与套话，保留最核心的事实、逻辑与结论，使其精炼干练、一目了然。直接输出精简结果。',
      proofread: '请对以下文本进行严谨的语法纠错与校对。查找并修正错别字、标点误用、语病与表达不当之处。直接输出校对后的干净文本。',
      translate: '请对以下文本进行地道翻译。如果是中文请翻译为地道、专业的英语；如果是外语请翻译为信达雅的优美中文。直接输出翻译结果。'
    };

    const toneDescriptions = {
      business: '请使用商务正式、严谨专业的语气。',
      academic: '请使用学术规范、逻辑严密、客观中立的论文风格。',
      executive: '请使用高管汇报风格，结论先行，要点清晰，极度精炼。',
      official: '请使用机关公文风格，用词准确庄重、结构严密。',
      casual: '请使用亲切通俗、自然生动的交流语气。',
      persuasive: '请使用极具感染力、说服力和行动号召力的语气。'
    };

    // 点击预设动作
    actionBtns.forEach(btn => {
      btn.addEventListener('click', () => {
        const act = btn.dataset.action;
        executeSelectionAction(act);
      });
    });

    // 执行自定义 Prompt
    runCustomBtn?.addEventListener('click', () => {
      const customPrompt = (customPromptInput?.value || '').trim();
      if (!customPrompt) {
        alert('请输入自定义指令');
        return;
      }
      executeSelectionAction('custom', customPrompt);
    });

    customPromptInput?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        runCustomBtn.click();
      }
    });

    async function executeSelectionAction(actType, customPrompt = '') {
      const sourceText = (textInput?.value || currentSelectionText || '').trim();
      if (!sourceText) {
        alert('请先在 Word 中选中文字，或在上方的文本框中输入内容。');
        return;
      }

      let promptInstruct = customPrompt || actionPrompts[actType] || '请优化以下内容：';
      const tone = toneSelect?.value;
      if (tone && tone !== 'keep' && toneDescriptions[tone]) {
        promptInstruct += ' ' + toneDescriptions[tone];
      }

      lastAction = { actType, customPrompt, sourceText };

      // UI 状态切换
      loadingState.style.display = 'flex';
      resultCard.style.display = 'none';
      renderView.innerHTML = '';
      diffView.innerHTML = '';

      try {
        const userPrompt = `${promptInstruct}\n\n【待处理文本】：\n${sourceText}`;

        let generated = '';
        loadingState.style.display = 'none';
        resultCard.style.display = 'block';

        await callKimi({
          messages: [{ role: 'user', content: userPrompt }],
          onStreamChunk: (full) => {
            generated = full;
            renderView.innerHTML = WordMarkdown.render(full);
          }
        });

        lastGeneratedResult = generated;
        updateDiffView(sourceText, generated);
      } catch (err) {
        loadingState.style.display = 'none';
        alert('执行失败: ' + err.message);
      }
    }

    function updateDiffView(oldText, newText) {
      if (typeof WordDiff !== 'undefined') {
        const diffs = WordDiff.compute(oldText, newText);
        diffView.innerHTML = WordDiff.renderHtml(diffs);
      }
    }

    // 视图模式切换 (结果 vs Diff)
    btnViewResult?.addEventListener('click', () => {
      btnViewResult.classList.add('active');
      btnViewDiff.classList.remove('active');
      renderView.style.display = 'block';
      diffView.style.display = 'none';
    });

    btnViewDiff?.addEventListener('click', () => {
      btnViewDiff.classList.add('active');
      btnViewResult.classList.remove('active');
      renderView.style.display = 'none';
      diffView.style.display = 'block';
    });

    // 复制
    btnCopyResult?.addEventListener('click', () => {
      if (!lastGeneratedResult) return;
      navigator.clipboard.writeText(lastGeneratedResult);
      showToast('📋 已复制到剪贴板');
    });

    // 重新生成
    btnRegenerate?.addEventListener('click', () => {
      if (lastAction) {
        executeSelectionAction(lastAction.actType, lastAction.customPrompt);
      }
    });

    // 替换 Word 选区
    btnReplace?.addEventListener('click', () => {
      if (!lastGeneratedResult) return;
      wordReplaceSelection(lastGeneratedResult);
    });

    // 在下方插入
    btnInsertAfter?.addEventListener('click', () => {
      if (!lastGeneratedResult) return;
      wordInsertAfterSelection(lastGeneratedResult);
    });
  }

  // ==========================================
  // Tab 2: 全文处理逻辑
  // ==========================================
  function initDocumentActions() {
    const fetchFullBtn = document.getElementById('btnFetchDocFull');
    const toolBtns = document.querySelectorAll('.doc-tool-btn');
    const qaInput = document.getElementById('docQaInput');
    const runQaBtn = document.getElementById('btnRunDocQa');

    const loading = document.getElementById('docLoading');
    const resultCard = document.getElementById('docResultCard');
    const resultContent = document.getElementById('docResultContent');
    const resultTitle = document.getElementById('docResultTitle');
    const copyBtn = document.getElementById('btnCopyDocResult');

    const insertStartBtn = document.getElementById('btnInsertDocStart');
    const insertEndBtn = document.getElementById('btnInsertDocEnd');

    let currentDocReport = '';

    fetchFullBtn?.addEventListener('click', async () => {
      await fetchFullDocumentStats();
      showToast('已重新抓取全文统计');
    });

    const docPrompts = {
      summary: {
        title: '📌 执行摘要 (Executive Summary)',
        prompt: '请为以下整篇 Word 文档撰写一份高质量的执行摘要（Executive Summary）。包含：1. 文档核心主题与目标；2. 关键要点与结论；3. 后续行动建议。要求条理分明、语言干练专业。'
      },
      outline: {
        title: '🗂️ 结构大纲与逻辑脉络',
        prompt: '请对以下 Word 文档进行全篇结构梳理。列出清晰的章节层级大纲（H1/H2/H3），并对每个章节的核心逻辑与承接关系进行简要提炼，指出逻辑结构是否完备。'
      },
      'proofread-full': {
        title: '🩺 全文深度校对报告',
        prompt: '请对以下 Word 文档进行全面细致的校对排查。列出：1. 疑似错别字与纠正建议；2. 标点符号误用；3. 歧义或语病句子及修改建议；4. 术语一致性检查。请以表格或清单形式清晰展示。'
      },
      'improve-structure': {
        title: '💡 文档结构与表达优化建议',
        prompt: '请作为专业的主编与评审专家，对以下 Word 文档提供全局优化建议。从主题立意、逻辑层级、论据支撑、行文节奏、阅读体验 5 个维度给出具体的修改方向。'
      }
    };

    toolBtns.forEach(btn => {
      btn.addEventListener('click', () => {
        const act = btn.dataset.docAction;
        if (docPrompts[act]) {
          executeDocAction(docPrompts[act].title, docPrompts[act].prompt);
        }
      });
    });

    runQaBtn?.addEventListener('click', () => {
      const q = (qaInput?.value || '').trim();
      if (!q) {
        alert('请输入你想关于本文档提问的问题');
        return;
      }
      executeDocAction(`❓ 问答: ${q}`, `请基于以下整篇文档内容，准确、深入地回答用户的问题：【${q}】。要求引用文档中的事实，严谨客观。如果文档中未提及请明确说明。\n\n`);
    });

    async function executeDocAction(title, promptInstruct) {
      if (!fullDocText) {
        await fetchFullDocumentStats();
      }

      if (!fullDocText) {
        alert('当前 Word 文档内容为空，请先在文档中输入内容。');
        return;
      }

      resultTitle.textContent = title;
      loading.style.display = 'flex';
      resultCard.style.display = 'none';
      resultContent.innerHTML = '';

      try {
        let generated = '';
        const userPrompt = `${promptInstruct}\n\n【整篇文档内容（共 ${fullDocText.length} 字）】：\n${fullDocText}`;

        loading.style.display = 'none';
        resultCard.style.display = 'block';

        await callKimi({
          messages: [{ role: 'user', content: userPrompt }],
          onStreamChunk: (full) => {
            generated = full;
            resultContent.innerHTML = WordMarkdown.render(full);
          }
        });

        currentDocReport = generated;
      } catch (err) {
        loading.style.display = 'none';
        alert('分析失败: ' + err.message);
      }
    }

    copyBtn?.addEventListener('click', () => {
      if (!currentDocReport) return;
      navigator.clipboard.writeText(currentDocReport);
      showToast('📋 已复制分析报告');
    });

    insertStartBtn?.addEventListener('click', () => {
      if (!currentDocReport) return;
      wordInsertDocStart(currentDocReport);
    });

    insertEndBtn?.addEventListener('click', () => {
      if (!currentDocReport) return;
      wordInsertDocEnd(currentDocReport);
    });
  }

  // ==========================================
  // Tab 3: 智能对话逻辑
  // ==========================================
  function initChat() {
    const chatContainer = document.getElementById('chatMessages');
    const input = document.getElementById('chatInput');
    const sendBtn = document.getElementById('btnSendChat');
    const clearBtn = document.getElementById('btnClearChat');
    const incSelectionCb = document.getElementById('chatIncludeSelection');
    const incFullDocCb = document.getElementById('chatIncludeFullDoc');
    const chips = document.querySelectorAll('.chip');

    chips.forEach(chip => {
      chip.addEventListener('click', () => {
        input.value = chip.dataset.prompt;
        input.focus();
      });
    });

    clearBtn?.addEventListener('click', () => {
      chatHistory = [];
      chatContainer.innerHTML = `
        <div class="chat-msg assistant welcome">
          <div class="msg-avatar">K</div>
          <div class="msg-bubble">
            <p>对话已清空。您可以继续提问，或选择上方的创作模板！</p>
          </div>
        </div>
      `;
    });

    sendBtn?.addEventListener('click', sendChatMessage);

    input?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        sendChatMessage();
      }
    });

    async function sendChatMessage() {
      const text = (input?.value || '').trim();
      if (!text) return;

      input.value = '';

      // 构建附加上下文
      let contextPrefix = '';
      if (incSelectionCb?.checked && currentSelectionText) {
        contextPrefix += `【当前选中文本】：\n${currentSelectionText}\n\n`;
      }
      if (incFullDocCb?.checked && fullDocText) {
        contextPrefix += `【文档全文背景（前 20000 字）】：\n${fullDocText.slice(0, 20000)}\n\n`;
      }

      const userFullContent = contextPrefix ? `${contextPrefix}【用户要求】：${text}` : text;

      // 添加用户消息到 UI
      appendMsgUI('user', text);
      chatHistory.push({ role: 'user', content: userFullContent });

      // 创建助手消息气泡
      const assistantBubble = appendMsgUI('assistant', '...', true);

      try {
        let streamText = '';
        await callKimi({
          messages: chatHistory,
          onStreamChunk: (full) => {
            streamText = full;
            assistantBubble.querySelector('.msg-text').innerHTML = WordMarkdown.render(full);
            chatContainer.scrollTop = chatContainer.scrollHeight;
          }
        });

        chatHistory.push({ role: 'assistant', content: streamText });
        attachMessageActions(assistantBubble, streamText);
      } catch (err) {
        assistantBubble.querySelector('.msg-text').innerHTML = `<span style="color:#ef4444;">请求出错: ${err.message}</span>`;
      }
    }

    function appendMsgUI(role, content, isStreaming = false) {
      const msgDiv = document.createElement('div');
      msgDiv.className = `chat-msg ${role}`;

      const avatar = document.createElement('div');
      avatar.className = 'msg-avatar';
      avatar.textContent = role === 'user' ? '我' : 'K';

      const bubble = document.createElement('div');
      bubble.className = 'msg-bubble';

      const textDiv = document.createElement('div');
      textDiv.className = 'msg-text';
      textDiv.innerHTML = isStreaming ? '<div class="spinner" style="width:14px;height:14px;display:inline-block;"></div> 思考中...' : WordMarkdown.render(content);

      bubble.appendChild(textDiv);
      msgDiv.appendChild(avatar);
      msgDiv.appendChild(bubble);
      chatContainer.appendChild(msgDiv);
      chatContainer.scrollTop = chatContainer.scrollHeight;

      return bubble;
    }

    function attachMessageActions(bubble, text) {
      const actionsDiv = document.createElement('div');
      actionsDiv.className = 'msg-actions';

      const btnInsertCursor = document.createElement('button');
      btnInsertCursor.className = 'msg-act-btn';
      btnInsertCursor.innerHTML = '📝 插入光标处';
      btnInsertCursor.addEventListener('click', () => wordInsertAtCursor(text));

      const btnInsertEnd = document.createElement('button');
      btnInsertEnd.className = 'msg-act-btn';
      btnInsertEnd.innerHTML = '📄 追加到文末';
      btnInsertEnd.addEventListener('click', () => wordInsertDocEnd(text));

      const btnCopy = document.createElement('button');
      btnCopy.className = 'msg-act-btn';
      btnCopy.innerHTML = '📋 复制';
      btnCopy.addEventListener('click', () => {
        navigator.clipboard.writeText(text);
        showToast('已复制内容');
      });

      actionsDiv.appendChild(btnInsertCursor);
      actionsDiv.appendChild(btnInsertEnd);
      actionsDiv.appendChild(btnCopy);
      bubble.appendChild(actionsDiv);
    }
  }

  // ==========================================
  // Tab 4: 设置逻辑
  // ==========================================
  function initSettings() {
    const apiKeyInput = document.getElementById('settingApiKey');
    const btnToggleKey = document.getElementById('btnToggleApiKey');
    const baseUrlInput = document.getElementById('settingBaseUrl');
    const modelSelect = document.getElementById('settingModel');
    const customModelInput = document.getElementById('settingCustomModel');
    const tempRange = document.getElementById('settingTemp');
    const tempValDisplay = document.getElementById('tempValue');
    const systemPromptInput = document.getElementById('settingSystemPrompt');

    const btnSetMoonshot = document.getElementById('btnSetMoonshot');
    const btnSetKimiCoding = document.getElementById('btnSetKimiCoding');
    const btnSave = document.getElementById('btnSaveSettings');
    const btnTest = document.getElementById('btnTestConnection');
    const btnFetchModels = document.getElementById('btnFetchModels');
    const statusMsg = document.getElementById('settingsMsg');

    async function fetchAvailableModels(silent = false) {
      const currentKey = (apiKeyInput?.value || '').trim();
      if (!currentKey) return;
      if (!silent) showSettingsStatus('正在根据 Key 查询可用模型列表...', '');
      try {
        const res = await fetch('/api/models', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            apiKey: currentKey,
            baseUrl: (baseUrlInput?.value || '').trim()
          })
        });
        if (!res.ok) {
          const err = await res.json().catch(() => ({}));
          throw new Error(err.error || ('HTTP ' + res.status));
        }
        const result = await res.json();
        const models = result.data || [];
        if (models.length > 0) {
          modelSelect.innerHTML = '';
          let hasCurrent = false;
          models.forEach(m => {
            const opt = document.createElement('option');
            opt.value = m.id;
            opt.textContent = m.id + (m.id.includes('coding') ? ' (Coding专线)' : '');
            if (m.id === config.model) {
              opt.selected = true;
              hasCurrent = true;
            }
            modelSelect.appendChild(opt);
          });
          const customOpt = document.createElement('option');
          customOpt.value = 'custom';
          customOpt.textContent = '自定义模型名称...';
          if (!hasCurrent && config.model !== 'custom') {
            customOpt.selected = true;
            customModelInput.style.display = 'block';
            customModelInput.value = config.model;
          }
          modelSelect.appendChild(customOpt);
          if (!silent) showSettingsStatus('✅ 已成功获取 ' + models.length + ' 个可用模型！', 'success');
        }
      } catch (err) {
        if (!silent) showSettingsStatus('获取模型列表失败: ' + err.message, 'error');
      }
    }

    btnFetchModels?.addEventListener('click', () => fetchAvailableModels(false));
    apiKeyInput?.addEventListener('blur', () => fetchAvailableModels(true));

    // 填充表单
    if (apiKeyInput) apiKeyInput.value = config.apiKey || '';
    if (baseUrlInput) baseUrlInput.value = config.baseUrl || DEFAULT_CONFIG.baseUrl;
    if (tempRange) tempRange.value = config.temperature ?? 0.3;
    if (tempValDisplay) tempValDisplay.textContent = config.temperature ?? 0.3;
    if (systemPromptInput) systemPromptInput.value = config.systemPrompt || DEFAULT_CONFIG.systemPrompt;

    if (modelSelect) {
      const knownModels = ['kimi-k2-0905-preview', 'moonshot-v1-8k', 'moonshot-v1-32k', 'moonshot-v1-128k', 'kimi-for-coding'];
      if (knownModels.includes(config.model)) {
        modelSelect.value = config.model;
        customModelInput.style.display = 'none';
      } else {
        modelSelect.value = 'custom';
        customModelInput.style.display = 'block';
        customModelInput.value = config.model;
      }
    }

    // 密码显隐
    btnToggleKey?.addEventListener('click', () => {
      if (apiKeyInput.type === 'password') {
        apiKeyInput.type = 'text';
        btnToggleKey.textContent = '🔒';
      } else {
        apiKeyInput.type = 'password';
        btnToggleKey.textContent = '👁️';
      }
    });

    // 模型下拉切换
    modelSelect?.addEventListener('change', () => {
      if (modelSelect.value === 'custom') {
        customModelInput.style.display = 'block';
      } else {
        customModelInput.style.display = 'none';
      }
    });

    // 温度滑块
    tempRange?.addEventListener('input', (e) => {
      tempValDisplay.textContent = e.target.value;
    });

    // 快捷端点
    btnSetMoonshot?.addEventListener('click', () => {
      baseUrlInput.value = 'https://api.moonshot.cn/v1';
      modelSelect.value = 'kimi-k2-0905-preview';
      customModelInput.style.display = 'none';
    });

    btnSetKimiCoding?.addEventListener('click', () => {
      baseUrlInput.value = 'https://api.kimi.com/coding/v1';
      modelSelect.value = 'kimi-for-coding';
      customModelInput.style.display = 'none';
    });

    // 保存设置
    btnSave?.addEventListener('click', () => {
      config.apiKey = (apiKeyInput?.value || '').trim();
      config.baseUrl = (baseUrlInput?.value || '').trim() || DEFAULT_CONFIG.baseUrl;
      config.model = modelSelect.value === 'custom' ? (customModelInput.value.trim() || 'kimi-k2-0905-preview') : modelSelect.value;
      config.temperature = parseFloat(tempRange?.value || '0.3');
      config.systemPrompt = (systemPromptInput?.value || '').trim();

      saveConfig();
      showSettingsStatus('✅ 设置已保存到本地！', 'success');
    });

    // 测试连接
    btnTest?.addEventListener('click', async () => {
      const testKey = (apiKeyInput?.value || '').trim();
      if (!testKey) {
        showSettingsStatus('请先输入 API Key 再进行测试', 'error');
        return;
      }

      showSettingsStatus('正在测试与 Kimi API 的连通性...', '');
      try {
        const testModel = modelSelect.value === 'custom' ? (customModelInput.value.trim() || 'kimi-k2-0905-preview') : modelSelect.value;
        const res = await fetch('/api/chat', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            apiKey: testKey,
            baseUrl: baseUrlInput.value.trim(),
            model: testModel,
            stream: false,
            messages: [{ role: 'user', content: '测试：请回复“连接成功”四个字' }]
          })
        });

        if (!res.ok) {
          const err = await res.json().catch(() => ({}));
          throw new Error(err.error || `HTTP ${res.status}`);
        }
        const data = await res.json();
        showSettingsStatus(`🎉 连接成功！Kimi 回复: ${data.content || 'OK'}`, 'success');
      } catch (err) {
        showSettingsStatus(`❌ 连接失败: ${err.message}`, 'error');
      }
    });

    function showSettingsStatus(msg, type) {
      if (!statusMsg) return;
      statusMsg.textContent = msg;
      statusMsg.className = `form-status ${type}`;
      statusMsg.style.display = 'block';
    }

    // 自动初始化拉取模型
    if (config.apiKey) {
      setTimeout(() => fetchAvailableModels(true), 300);
    }
  }

  // ==========================================
  // 通用 Toast 浮层提示
  // ==========================================
  function showToast(msg) {
    let toast = document.getElementById('appToast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'appToast';
      toast.style.cssText = `
        position: fixed;
        bottom: 20px;
        left: 50%;
        transform: translateX(-50%);
        background: rgba(15, 23, 42, 0.9);
        color: #ffffff;
        padding: 8px 16px;
        border-radius: 20px;
        font-size: 12px;
        font-weight: 500;
        z-index: 9999;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
        transition: opacity 0.2s ease;
        pointer-events: none;
      `;
      document.body.appendChild(toast);
    }
    toast.textContent = msg;
    toast.style.opacity = '1';
    setTimeout(() => {
      toast.style.opacity = '0';
    }, 2500);
  }

})();
