# Kimi in Word - 智能文档写作与长文分析助手

> 类似 **Claude in Word** / **Microsoft Copilot** 的沉浸式 Office Word AI 加载项，深度集成 Moonshot AI (Kimi) 强大长文本与高水准中文写作能力。

---

## 🌐 核心在线服务地址

| 服务项 | 访问地址 |
| :--- | :--- |
| **任务窗格主服务 (Web UI)** | [https://kimi-in-word.vercel.app](https://kimi-in-word.vercel.app) |
| **任务窗格直达页** | [https://kimi-in-word.vercel.app/taskpane.html](https://kimi-in-word.vercel.app/taskpane.html) |
| **生产环境 Manifest 清单** | [https://kimi-in-word.vercel.app/manifest.xml](https://kimi-in-word.vercel.app/manifest.xml) |
| **AI 聊天与流式生成 API** | `https://kimi-in-word.vercel.app/api/chat` |
| **动态模型列表 API** | `https://kimi-in-word.vercel.app/api/models` |
| **本地项目根目录** | `/Users/joozo/VibeCoding/AIforOffice/Ai for Outlook/Kimi in Word` |

---

## ✨ 核心功能亮点

### 1. ✍️ 划词精炼 (Selection Inline AI)
* **实时选区感知**：在 Word 文档中选中任意文字，侧边栏自动实时捕获并统计字数；
* **高频重构预设**：
  * 💎 **智能润色**：提升文字文笔、流畅度与专业表达，保留原意；
  * 👤 **去 AI 味**：消除模板化套话、生硬排比与机械词汇，恢复自然地道的写作品质；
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
* **双通道智能识别**：自动识别并适配 **Moonshot 开放平台** 与 **Kimi Code 专线订阅**（自动携带 `claude-code/0.1.0` 专用认证头）；
* **动态模型拉取**：根据输入的 API Key 自动从上游拉取并匹配可用模型列表（如 `kimi-for-coding`、`kimi-k2-0905-preview`、`moonshot-v1-128k` 等）；
* **温度限制智能处理**：针对 coding 专线模型自动免除 temperature 冲突限制；
* **隐私安全保障**：API Key 仅保存在本地浏览器 `localStorage` 中，保护数据与凭据安全。

---

## 📦 全平台安装与使用指南

### 方式 1：Word 网页版 (Office on the Web) —— 最推荐
1. 打开浏览器访问 [Word 网页版](https://word.office.com) 并新建或打开任意文档；
2. 点击顶部菜单栏 **「插入」 (Insert)** ➔ **「外接程序」 (Add-ins)**（或在顶部搜索框输入 `加载项` 回车）；
3. 在弹出的「Office 加载项」窗口中，点击右上角的 **「管理我的加载项」** ➔ **「上传我的加载项」 (Upload My Add-in)**；
4. 点击 **「浏览...」**，选择本项目目录下的清单文件：
   ```bash
   /Users/joozo/VibeCoding/AIforOffice/Ai for Outlook/Kimi in Word/manifest.xml
   ```
   *(小提示：在 Mac 文件选择窗口中按 `Cmd + Shift + G` 粘贴上述路径即可快速选中)*
5. 点击 **「上传」** 即可。Word 顶部功能区将出现 **「Kimi 写作助手」** 按钮。

---

### 方式 2：macOS 桌面版 Word 客户端
本插件完全支持 macOS 桌面版 Microsoft Word（Office 365 / Word 2016+）：

1. 打开 Mac 终端，运行以下命令确保清单文件就绪并刷新缓存：
   ```bash
   mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
   cp "/Users/joozo/VibeCoding/AIforOffice/Ai for Outlook/Kimi in Word/manifest.xml" ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
   rm -rf ~/Library/Containers/com.microsoft.Word/Data/Library/Caches/com.microsoft.Word/*
   ```
2. 按 **`Cmd + Q`** 彻底退出 Word 客户端，然后重新打开 Word；
3. 打开任意文档，在顶部功能区 **「开始」 (Home)** 最右侧或 **「插入」 (Insert)** 中即可看到 **「Kimi 写作助手」**。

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
vercel --prod --yes --name kimi-in-word --scope joozozhaos-projects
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

