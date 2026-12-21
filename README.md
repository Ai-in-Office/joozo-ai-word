# JoozoAiWord - 智能文档写作与长文分析助手

> 面向 Microsoft Word 的 AI 加载项：深度写作、划词润色、全文校对与 Diff 比对，并支持一键全文排版。可自由接入 Kimi（Moonshot）与 OpenAI 模型。

> **命名说明**：本项目原名 `Kimi in Word`，现已更名为 **JoozoAiWord**。旧版本保存在浏览器里的配置与排版偏好会自动迁移，无需重新填写。域名与仓库地址暂未更换（见文末「更名后续」）。

---

## 🌐 核心在线服务地址

| 服务项 | 访问地址 |
| :--- | :--- |
| **任务窗格主服务 (Web UI)** | [https://kimi-in-word.vercel.app](https://kimi-in-word.vercel.app) |
| **任务窗格直达页** | [https://kimi-in-word.vercel.app/taskpane.html](https://kimi-in-word.vercel.app/taskpane.html) |
| **生产环境 Manifest 清单** | [https://kimi-in-word.vercel.app/manifest.xml](https://kimi-in-word.vercel.app/manifest.xml) |
| **AI 聊天与流式生成 API** | `https://kimi-in-word.vercel.app/api/chat` |
| **动态模型列表 API** | `https://kimi-in-word.vercel.app/api/models` |
| **本地项目根目录** | `/Users/joozo/VibeCoding/Ai in Office/Kimi in Word` |

---

## ✨ 核心功能亮点

### 1. ✍️ 划词精炼 (Selection Inline AI)
* **实时选区感知**：在 Word 文档中选中任意文字，侧边栏自动实时捕获并统计字数；
* **高频重构预设**：
  * 💎 **智能润色**：提升文字文笔、流畅度与专业表达，保留原意；
  * 👤 **去 AI 味**：按 31 条中文编辑规则改写（消除模板化套话、生硬排比与机械词汇），同时保留事实、数字、归因与限定语；主屏独立入口，规则包来自 [Humanizer-zh](https://github.com/op7418/Humanizer-zh)（MIT）；
  * 📈 **深度扩写**：丰富论证、补充论据逻辑与背景细节，让篇幅更加充实；
  * 📉 **精简浓缩**：剔除冗余字句，提炼核心事实、逻辑要点与行动建议；
  * 🔍 **语法纠错**：地毯式排查并修正错别字、标点误用与语病；
  * 🌐 **地道互译**：中英双向信达雅互译；
  * 🎭 **多风格语气切换**：商务正式、学术论文、高管汇报、机关公文、通俗生动、说服号召。
* **🔍 逐字/词级 Diff 差异对比（类似 GitHub / Google Docs 审阅）**：
  * 直观展示改动前后的对比（红线删除、绿底新增），改了哪些字一目了然；
* **一键回填 Word**：支持一键「🔄 替换 Word 选中文字」或「⬇️ 在下方插入」。

### 2. 📑 全文与长文档分析 (Full Document Intelligence)
* **执行摘要 (Executive Summary)**：一键提炼全篇核心主题、关键结论与后续行动项；
* **结构大纲与脉络梳理**：自动梳理各章节层级（H1/H2/H3）与各段承接逻辑；
* **全文深度校对报告**：全面排查全篇错别字、标点及歧义语病，生成表格清单；
* **长文精准问答 (Ask Document)**：基于全篇文档进行多轮针对性精准问答；
* **一键追加**：支持将分析报告一键插入到文档开头（前言/摘要）或文档末尾。

### 3. 💬 智能对话与草稿生成 (Chat & Draft Generator)
* **交互式对话流**：多轮连续交流，支持 SSE 流式打字实时输出；
* **上下文智能开关**：可选自动附带「当前选中文字」或「全文背景」；
* **创作模板气泡**：内置商务公函、工作周报、保密协议(NDA)、新闻通稿、演讲大纲等快捷模版；
* **富文本格式化写入**：生成的富文本（标题、列表、粗体、表格等）可一键直接写入 Word 当前光标位置或文末。

### 4. ⚙️ 智能自适应路由与模型配置
* **双通道智能识别**：自动识别并适配 **Moonshot 开放平台** 与 **Kimi Code 专线订阅**（使用官方接口地址校验）；
* **动态模型拉取**：根据输入的 API Key 自动从上游拉取并匹配可用模型列表（如 `kimi-for-coding`、`kimi-k2-0905-preview`、`moonshot-v1-128k` 等）；
* **温度限制智能处理**：针对 coding 专线模型自动免除 temperature 冲突限制；
* **隐私安全保障**：API Key 默认保留在当前浏览器会话；选择“在此设备记住密钥”后使用 localStorage。请求会经本项目后端转发给选定服务商。

### 5. 🪄 一键全文排版（4 级标题 · 表格 · 图片）
* **6 套场景化预设**：通用办公、标准公文（参照 GB/T 9704-2012 常用版式与四级字体层级、非对称页边距）、学术论文（经典三线表与一级标题居中）、方案/标书（商务蓝灰网格表）、合同/协议（紧凑无缩进条文）、简洁阅读（清爽横线表）；
* **最多支持 4 级标题**：兼容现有 `Heading1`–`Heading4` 样式，并可按需自动识别 `第X章 / 一、`（1 级）、`第X节 / （一） / 1.1`（2 级）、`1.1.1 / 1. / 1、`（3 级）、`1.1.1.1 / （1）`（4 级），跳过长句、列表与目录；
* **表格格式化（`WordApi 1.3`）**：支持简约网格表、学术三线表、清爽横线表三种边框风格，统一表头加粗/底色/跨页表头、单元格内边距、垂直居中与窗口自适应，清零单元格段落缩进并保留原有文字及加粗，自动跳过嵌套表格；
* **内联图片格式化（`WordApi 1.2+`）**：锁定纵横比并按最大宽度等比缩小（不放大小图），所在段落自动居中/对齐并清零首行缩进，跳过极小图标与表内图片；浮绕图片暂不自动调整；
* **图/表题注与安全检查**：可自动居中 `图 1` / `表 1` 短题注并缩小字号，提供只读「检查范围」预览（统计 H1–H4、题注、表格、图片与预期缩小数量），且仅调整格式不修改文字，支持 Word `Ctrl+Z` 撤销；
* **限制说明**：页边距设置仅桌面版 Word（`WordApiDesktop 1.3`）且整篇文档模式可用；旧版浏览器 `localStorage` 中保存的 3 级标题字号会自动向后兼容迁移至 4 级。

---

## 📦 全平台安装与使用指南

### 方式 1：Word 网页版 (Office on the Web) —— 最推荐
1. 打开浏览器访问 [Word 网页版](https://word.office.com) 并新建或打开任意文档；
2. 点击顶部菜单栏 **「插入」 (Insert)** ➔ **「外接程序」 (Add-ins)**（或在顶部搜索框输入 `加载项` 回车）；
3. 在弹出的「Office 加载项」窗口中，点击右上角的 **「管理我的加载项」** ➔ **「上传我的加载项」 (Upload My Add-in)**；
4. 点击 **「浏览...」**，选择本项目目录下的清单文件：
   ```bash
   /Users/joozo/VibeCoding/Ai in Office/Kimi in Word/manifest.xml
   ```
   *(小提示：在 Mac 文件选择窗口中按 `Cmd + Shift + G` 粘贴上述路径即可快速选中)*
5. 点击 **「上传」** 即可。Word 顶部功能区将出现 **「JoozoAiWord」** 按钮。

---

### 方式 2：macOS 桌面版 Word 客户端
本插件完全支持 macOS 桌面版 Microsoft Word（Office 365 / Word 2016+）：

1. 打开 Mac 终端，运行以下命令确保清单文件就绪并刷新缓存：
   ```bash
   mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
   cp "/Users/joozo/VibeCoding/Ai in Office/Kimi in Word/manifest.xml" ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
   rm -rf ~/Library/Containers/com.microsoft.Word/Data/Library/Caches/com.microsoft.Word/*
   ```
2. 按 **`Cmd + Q`** 彻底退出 Word 客户端，然后重新打开 Word；
3. 打开任意文档，在顶部功能区 **「开始」 (Home)** 最右侧或 **「插入」 (Insert)** 中即可看到 **「JoozoAiWord」**。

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
vercel --prod --yes --name kimi-in-word --scope joozozhaos-projects  # 域名沿用旧项目名，见「更名后续」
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
- 可以直接打开排版页：`https://kimi-in-word.vercel.app/taskpane.html?tab=formatting`。实际检查和应用仍需在 Word 加载项中操作。

### 简化排版界面

排版页默认只显示方案选择、当前方案摘要及“一键排版”按钮。应用范围、字体、间距、标题格式、页边距、检查与示意统一收进默认折叠的“更多设置”。保留已有设置记忆；主按钮会明确显示排版全文或选区，摘要显示当前字体、字号、行距和范围。排版引擎及内容保护保持原有行为。

---

## 更名后续

产品对外名称已改为 **JoozoAiWord**，代码、清单、界面与图标均已同步。以下外部标识符仍沿用旧名，暂未改动：

| 项 | 现状 | 更换的影响 |
| :--- | :--- | :--- |
| 线上域名 | `kimi-in-word.vercel.app` | 需在 Vercel 绑定新域名，并更新 `manifest.xml` 里全部 8 处 URL；已安装的旧加载项需重新侧载 |
| GitHub 仓库 | `Ai-in-Office/kimi-in-word` | 改名后仓库地址自动跳转，但 Vercel 的 Git 连接需要重新确认 |
| 本地目录 | `Ai in Office/Kimi in Word` | 可随时重命名，不影响功能 |

若要更换，可优先注册 `joozoaiword.com` / `joozoaiword.cn`（当前均未注册），在 Vercel 绑定自定义域名后把清单里的地址一并替换。
