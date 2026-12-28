# Joozo Ai - Word 智能文档对话、修改与排版助手

> 面向 Microsoft Word 的 AI 加载项：类 ChatGPT 文档对话与直接改稿（正文 + 二维表格）、选中内容一键修改与逐条审阅、7 套一键全文排版预设。支持 Kimi、Google Gemini、DeepSeek、OpenAI、通义千问、智谱 GLM、硅基流动、OpenRouter 与 Groq 共 9 家模型服务商。

> **命名说明**：本项目原名 `Kimi in Word`，现已更名为 **Joozo Ai**，仓库与线上域名同步更换。旧版本保存在浏览器里的配置与排版偏好会自动迁移，无需重新填写。详见文末「更名后续」。

---

## 🌐 核心在线服务地址

| 服务项 | 访问地址 |
| :--- | :--- |
| **任务窗格主服务 (Web UI)** | [https://joozo-ai-word.vercel.app](https://joozo-ai-word.vercel.app) |
| **任务窗格直达页** | [https://joozo-ai-word.vercel.app/taskpane.html](https://joozo-ai-word.vercel.app/taskpane.html) |
| **生产环境 Manifest 清单** | [https://joozo-ai-word.vercel.app/manifest.xml](https://joozo-ai-word.vercel.app/manifest.xml) |
| **AI 聊天与流式生成 API** | `https://joozo-ai-word.vercel.app/api/chat` |
| **动态模型列表 API** | `https://joozo-ai-word.vercel.app/api/models` |
| **本地项目根目录** | `/Users/joozo/VibeCoding/Ai in Office/Joozo Ai Word` |

---

## ✨ 核心功能亮点

### 1. 💬 AI 对话：类 ChatGPT 对话式文档检查与直接改稿
* **结构化读取正文与二维表格**：自动提取顶层正文段落 `[P#]` 与二维表格 `[T#] R#,C#`（含空单元格，自动跳过嵌套表格），超长文档自动保留表格索引并按关键词局部检索；
* **多步 Agent 检查与复核循环**：支持 `inspect_overview` / `inspect_table` / `inspect_paragraphs` / `search_text` 只读检查，以及 `apply_edits` 直接执行正文替换、删段、插段、文末追加、填写/批量更新表格单元格、增删表行与插入新表，并在改后自动回读表格复核金额合计与一致性；
* **批量原子执行与一键撤销**：单轮多项修改合并在单次 `Word.run` 中执行（保持 Word 原生 `Ctrl+Z` 撤销栈），并提供对话内「撤销本轮修改」与 `[[ref:...]]` 可点击文档定位跳转标签；
* **双模式切换**：支持「直接改稿」与「手动确认方案（逐条应用 / 应用全部）」，也支持纯对话模式。

### 2. ✍️ 选中修改 (Selection Inline AI)
* **实时选区感知与防抖同步**：在 Word 中划选任意文字自动同步并统计字数，同时保护输入框内尚未提交的手输内容不被覆盖；
* **高频重构预设与快捷键（`Alt+1~7`）**：
  * 👤 **去 AI 味（主推入口）**：按 31 条中文编辑规则改写（消除模板化套话、生硬排比与机械词汇），保留事实、数字、归因与限定语；规则包来自 [Humanizer-zh](https://github.com/op7418/Humanizer-zh)（MIT）；
  * 💎 **润色优化 / 精简浓缩 / 深度扩写 / 语病纠错 / 更正式 / 中英翻译**，支持 6 种语气风格切换与自定义修改指令；
* **直接改稿 + Diff 比对 + 逐条审阅**：支持生成后直接替换选中内容并一键撤销、红绿字符/词级 Diff 对比、纯文本（匹配原格式）与富文本切换，以及逐条采纳/忽略的结构化校对建议。

### 3. 🪄 一键全文排版（7 套预设 · 4 级标题 · 表格 · 图片 · 页眉页脚）
* **7 套场景化预设**：通用办公、标准公文（参照 GB/T 9704 四级字体与非对称页边距）、学术论文（经典三线表与一级标题居中）、方案/标书（商务蓝灰网格表）、合同/协议（紧凑无缩进条文）、简洁阅读（清爽横线表）、**微网投标**（含实测 1–4 级标题、横纵向分节边距、页眉 Logo 与自动页码页脚）；
* **最多支持 4 级标题**：兼容现有 `Heading1`–`Heading4` 及自定义中文 `1–4 级标题` 样式，可按需自动识别中文与数字编号标题，跳过长句、列表与目录；
* **表格 / 图片 / 题注 / 页面设置**：支持网格表、三线表、横线表，等比限宽内联图片并居中题注，桌面端支持分节 A4 页面与横纵向页边距及自动清理后写入页眉页脚，并提供只读「检查范围」预览。

### 4. ⚙️ 多服务商安全代理与动态模型配置
* **9 家官方服务商白名单**：支持 Kimi（Moonshot / Coding 专线自动识别）、Google Gemini、DeepSeek、OpenAI（Responses API + `store:false`）、通义千问、智谱 GLM、硅基流动、OpenRouter 与 Groq，服务端严格校验官方 HTTPS 端点并禁用重定向；
* **动态模型拉取与错误诊断**：自动拉取可用模型列表，上游错误脱敏映射为清晰中文提示（Key 无效、模型不存在、超长上下文、限流、余额不足等）；
* **隐私与存储安全**：API Key 与访问令牌默认仅保留在当前浏览器会话（`sessionStorage`），勾选「在此设备记住密钥」后才写入 `localStorage`；私有部署可通过 `APP_ACCESS_TOKEN` 保护服务端密钥。

---

## 📦 全平台安装与使用指南

### 方式 1：Word 网页版 (Office on the Web) —— 最推荐
1. 打开浏览器访问 [Word 网页版](https://word.office.com) 并新建或打开任意文档；
2. 点击顶部菜单栏 **「插入」 (Insert)** ➔ **「外接程序」 (Add-ins)**（或在顶部搜索框输入 `加载项` 回车）；
3. 在弹出的「Office 加载项」窗口中，点击右上角的 **「管理我的加载项」** ➔ **「上传我的加载项」 (Upload My Add-in)**；
4. 点击 **「浏览...」**，选择本项目目录下的清单文件：
   ```bash
   /Users/joozo/VibeCoding/Ai in Office/Joozo Ai Word/manifest.xml
   ```
   *(小提示：在 Mac 文件选择窗口中按 `Cmd + Shift + G` 粘贴上述路径即可快速选中)*
5. 点击 **「上传」** 即可。Word 顶部功能区将出现 **「Joozo Ai」** 按钮。

---

### 方式 2：macOS 桌面版 Word 客户端
本插件完全支持 macOS 桌面版 Microsoft Word（Office 365 / Word 2016+）：

1. 打开 Mac 终端，运行以下命令确保清单文件就绪并刷新缓存：
   ```bash
   mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
   cp "/Users/joozo/VibeCoding/Ai in Office/Joozo Ai Word/manifest.xml" ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
   rm -rf ~/Library/Containers/com.microsoft.Word/Data/Library/Caches/com.microsoft.Word/*
   ```
2. 按 **`Cmd + Q`** 彻底退出 Word 客户端，然后重新打开 Word；
3. 打开任意文档，在顶部功能区 **「开始」 (Home)** 最右侧或 **「插入」 (Insert)** 中即可看到 **「Joozo Ai」**。

---

### 方式 3：Windows 桌面版 Word 客户端
1. 将包含 `manifest.xml` 的文件夹设为 Windows 网络共享文件夹；
2. 打开 Word，进入 **「文件」 ➔ 「选项」 ➔ 「信任中心」 ➔ 「受信任的加载项目录」**；
3. 添加该共享路径并勾选「在菜单中显示」；
4. 重启 Word 后在「插入」➔「我的加载项」➔「共享文件夹」中即可加载。

---

## 🛠️ 本地开发与重新部署

### 本地开发调试
```bash
# 启动内置极速开发服务器（默认端口 3000）
npm run dev
```
* 本地调试 URL：`http://localhost:3000/taskpane.html`
* 本地调试 Manifest：`http://localhost:3000/manifest.dev.xml`

### 一键部署到 Vercel 生产环境
```bash
npm run deploy
# 或者
vercel --prod --yes --scope joozozhaos-projects
```

---

## 🔑 API Key 配置指南

在插件右侧侧边栏点击 **「⚙️ 设置」**：
1. **API Key**：粘贴你的 Kimi API Key（`sk-...`）；
2. **接口地址与模型**：
   * **Kimi Code 订阅用户**：点击 **「Kimi Coding」** 快捷按钮，系统会自动适配端点并匹配 `kimi-for-coding` 模型；
   * **Moonshot 开放平台用户**：点击 **「官方默认」** 按钮，选择 `kimi-k2-0905-preview` 或 `moonshot-v1-128k`；
3. 点击 **「⚡ 测试连接」**，看到提示 `🎉 连接成功` 后点击 **「💾 保存设置」** 即可。

---

## 📄 许可证
MIT License



## 2026-10-27 更新：安全写回与 OpenAI 接入

- 设置中选择 Kimi 或 OpenAI；OpenAI 使用 Responses API，关闭服务端响应存储（`store:false`）。先填写 Key，获取可用模型，再选择支持文本生成/结构化输出的模型；模型列表不代表每个模型都支持本加载项的功能。
- “逐条审阅修改建议”展示原文、替换内容与理由，可逐条采纳或忽略。OpenAI 使用严格 JSON Schema；Kimi 使用提示词约束并在前端校验。无法唯一匹配、重叠或过长的定位片段不会写回。
- 选区生成绑定原始 Word Range，替换前核对原文。原文变化时停止写回；一次整段替换后需重新生成。逐条采纳只改匹配片段；整段替换可能改变段内格式，请优先使用逐条审阅。
- 支持停止生成、55 秒上游超时和流式完成校验。中断结果不可采纳；不会自动重试写入，以免重复插入。
- 文档分析每次刷新全文，超过 100,000 字提示分章处理。对话在本地按关键词检索最多约 20,000 字并附非空段落编号，明确提示是否覆盖全文；这是关键词检索，不是语义检索或完整全文分析。历史只携带最近 9 轮，避免重复累计文档上下文。
- Markdown 原始 HTML 统一转义；上游只允许代码中列出的官方 HTTPS 地址，禁用重定向；本地服务器只提供公开文件，不暴露项目源码或 `.git`。
- 删除伪装其他客户端的 User-Agent。Kimi Coding 的加载项使用资格及接口兼容性需以其官方服务和实际联调为准。

### 私有部署与凭据

可设置 `APP_ACCESS_TOKEN`，使用者在设置页填写对应服务访问令牌。只有启用访问令牌后，后端才允许使用 `OPENAI_API_KEY` / `MOONSHOT_API_KEY` 环境变量；匿名请求不能消耗服务端密钥。公共部署应在平台上配置持久化限流和额度限制，当前代码仅限制请求大小、消息数量和单次运行时间。

浏览器存储不是加密保险箱；API Key 和访问令牌默认只保留当前会话，设备记忆为显式选择。`store:false` 也不等于模型服务商的零数据保留承诺。

### 验证

```bash
npm test
npm run dev
```

自动测试使用模拟上游和模拟 Word Range，覆盖接口隔离、结构化输出请求、HTML 转义、流式分片/中断、长文检索及原文冲突保护。本地开发使用 HTTP；桌面 Word 加载项的 HTTPS 与证书配置仍需单独准备。真实 Word 的范围跟踪、逐条采纳、格式保留及真实服务调用需另行验收。

OpenAI 官方参考：[Responses](https://developers.openai.com/api/reference/responses/overview)、[流式输出](https://developers.openai.com/api/docs/guides/streaming-responses)、[结构化输出](https://developers.openai.com/api/docs/guides/structured-outputs)。

## 2026-11-02 更新：一键文档排版

在 Word 加载项内打开“文档排版”，选择“通用办公 / 中文报告 / 简洁阅读”，点击“一键格式化文档”。无需 API Key，文档内容不发送给模型。

可调整正文字体、字号、倍数行距、首行缩进、段前段后与对齐方式；可选择整篇正文或当前选区涉及的完整段落。首行缩进按正文字号换算为磅值。已有 Title / Subtitle / Heading 1–9 按预设统一外观、保留级别；编号标题识别为显式选项，不默认猜测正文结构。

默认跳过空段、表格内段落、目录及其他特殊或自定义样式段落。正文保留原有加粗、斜体与颜色，列表保留编号、对齐及缩进。仅改变格式属性，不重新插入文字，不清空全文。整篇模式只处理正文，不调整页眉、页脚、脚注、图片或表格样式。

页边距为可选功能，仅在报告支持 `WordApiDesktop 1.3` 的桌面客户端、整篇模式下开放，对所有分节设置相同四边边距，不改变纸张大小或方向。基本排版需要 `WordApi 1.3`。预设不是正式公文、投标或论文规范认证；字体需本机安装，否则 Word 会替代。超过 5,000 段请按选区分批处理。失败可能已有部分格式生效，请通过 Word 撤销后重试；不自动重试修改。

验证：新增格式引擎模拟 Word 测试，覆盖文本保留、标题层级、列表与表格保护、选区范围及页边距能力检查；浏览器使用模拟宿主检查界面流程。真实 Word 客户端排版效果与撤销行为需实际验收。

API 依据：[Word Paragraph](https://learn.microsoft.com/en-us/javascript/api/word/word.paragraph?view=word-js-preview)、[Word PageSetup](https://learn.microsoft.com/en-us/javascript/api/word/word.pagesetup?view=word-js-preview)。

## 2026-11-24 更新：排版检查与标题设置

- 新增“检查排版范围”：只读取当前范围，统计正文、列表、标题、空段、表格和特殊样式，列出最多 8 条标题示例；检查不会修改字体、文字、标题样式或页边距。真正应用时重新读取当前范围。
- 支持单独调整标题字体与三级字号，提供本地示意；示意用于预览字体和间距趋势，不是 Word 分页效果。
- 自动记忆字体、字号、间距等有效设置；不记忆正文、检查结果、应用范围、自动标题识别及页边距开关。支持恢复当前预设。
- 修复自动编号标题被重置缩进与对齐的问题。编号识别将“第…节”识别为二级，并避免把句末带句号、问号、感叹号或分号的编号正文当成新标题。
- 空白或无效数值会明确报错，不再静默转为零。新增参数校验、只读检查、编号标题保留及自定义标题格式测试。
- 可以直接打开排版页：`https://joozo-ai-word.vercel.app/taskpane.html?tab=formatting`。实际检查和应用仍需在 Word 加载项中操作。

### 简化排版界面

排版页默认只显示方案选择、当前方案摘要及“一键排版”按钮。应用范围、字体、间距、标题格式、页边距、检查与示意统一收进默认折叠的“更多设置”。保留已有设置记忆；主按钮会明确显示排版全文或选区，摘要显示当前字体、字号、行距和范围。排版引擎及内容保护保持原有行为。

---

## 更名后续

产品对外名称已改为 **Joozo Ai**，代码、清单、界面与图标均已同步。仓库名与线上域名也已更换：

| 项 | 现状 | 更换的影响 |
| :--- | :--- | :--- |
| 线上域名 | 已改为 `joozo-ai-word.vercel.app` | 旧域名 `kimi-in-word.vercel.app` 仍可访问并自动跳转；已安装的旧加载项需重新侧载 |
| GitHub 仓库 | 已改为 `Ai-in-Office/joozo-ai-word` | 旧地址自动跳转 |
| 本地目录 | `Ai in Office/Joozo Ai Word` | 已重命名，不影响功能 |

如需独立域名，可注册 `joozoaiword.com` / `joozoaiword.cn`（当前均未注册），在 Vercel 绑定后把清单里的地址一并替换。
