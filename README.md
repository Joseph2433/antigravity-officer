# Antigravity Officer (`office-preview`)

> High-fidelity local & Remote-SSH **PDF / Word (`.doc`, `.docx`) / PowerPoint (`.ppt`, `.pptx`) / Excel (`.xls`, `.xlsx`, `.csv`)** preview plugin for **Google Antigravity App (`Antigravity.app`)** and **`哈基米.app` (`antigravity-hakimi`)**.

---

## ✨ 核心特性 (Features)

1. **点击即看，原生接管文件查看器**
   - 直接点击工作区文件树、`Cmd+P` 搜索面板、Overview **Documents** 列表或聊天消息中的本地文件芯片，即可在右侧面板内原地渲染 `.pdf`、`.docx`、`.doc`、`.pptx`、`.ppt`、`.xlsx`、`.xls`，并将标签页图标自动替换为专属预览图标。
   - **双端零侵入共享**：基于 `~/.gemini/config/plugins/` 标准插件机制，一次安装同时在官方 `Antigravity.app` 与 `哈基米.app` 中生效，不修改任何宿主包或二进制。

2. **双引擎融合架构（Sidecar + MCP App）**
   - **本机窗口（Sidecar 流式引擎优先）**：无 `10 MiB` 文件大小限制，本地回环 HTTP 流式读取百兆级 PPT / PDF，按需挂载完整中日韩 `cmaps/` 与 `standard_fonts/`，彻底告别中文 PDF 缺字乱码。
   - **Remote SSH 远端窗口（MCP App 自动接力）**：远端服务器上的 Office / PDF 文件自动通过宿主 `antigravity-file://` 安全通道拉取，老版 `.ppt` / `.doc` 及 `.pptx` 自动回传本机无头转换引擎渲染成高保真矢量 PDF；同时向 Agent 提供 `preview_office_document`（侧边栏 / 全局页）与 `preview_office_inline`（对话内嵌卡片）工具。

3. **全格式高保真排版 + 极速前端双模切换**
   - **PDF (`.pdf`)**：`PDF.js` 虚拟化懒加载画布 + 完整 `TextLayer`（支持精准划词复制、缩略图侧栏、`Cmd+F` 全文搜索、`Cmd+滚轮` 缩放、`🌙` 纸张护眼深色反色）。
   - **PowerPoint (`.pptx`, `.ppt`)**：支持无头 **LibreOffice (`soffice --headless`)** 独立隔离 Profile 转矢量 PDF（100% 还原母版、图表与 97-2003 老版二进制 `.ppt`，带内容哈希磁盘缓存，首次约 1.5s，二次 0ms 秒开），`.pptx` 同时可在工具栏一键切换 **`pptx-preview` 极速前端幻灯片**。
   - **Word (`.docx`, `.doc`)**：支持 **`docx-preview` 极速分页视图** 与 **LibreOffice 高保真 PDF** 一键互切；老版 `.doc` 在 macOS 上亦支持系统内置 `/usr/bin/textutil` 毫秒级零依赖转换。
   - **Excel (`.xlsx`, `.xls`, `.csv`)**：基于 `SheetJS` 支持多工作表 Tab 切换、冻结行列头、按行实时搜索过滤及打印排版 PDF 切换。

4. **深度融入 AI 对话工作流**
   - **💬 一键引用到对话**：划词选中任意段落、表格单元格或当前页，点击 `💬 引用` 即可将摘录与页码作为上下文芯片直接塞入聊天输入框。
   - **macOS 原生联动**：工具栏内置一键唤起 **macOS QuickLook 浮窗**、**Finder 定位** 与 **系统默认 Office / WPS 打开**。

---

## 🚀 快速安装 (Quick Install)

环境要求：**Node.js >= 20**（推荐 macOS / Linux）。

```bash
git clone https://github.com/Joseph2433/antigravity-officer.git
cd antigravity-officer

# 一键构建并安装到 ~/.gemini/config/plugins/office-preview（零 node_modules 运行时产物）
bash ./install.sh

# （强烈推荐，macOS）顺手自动安装后台无头 LibreOffice，开启 100% 零走样 .ppt/.pptx/.doc 高保真渲染：
bash ./install.sh --with-libreoffice
```

> 安装完成后无需重启即可被后台语言服务自动发现；若桌面端侧边栏尚未刷新缓存，重新打开标签页或重启一次客户端即可。

### 卸载 (Uninstall)

```bash
bash ./uninstall.sh
```

---

## 🛠️ 本地开发与测试 (Development)

```bash
# 安装依赖
npm install

# 打包 Sidecar 前端、单文件 MCP App (< 10 MiB) 与无依赖 MCP Server
npm run build

# 运行自动化冒烟单测
npm test

# 同步覆盖安装到本机插件目录
npm run install:plugin
```

---

## 📁 目录结构 (Project Layout)

```text
antigravity-officer/
├── plugin.json                  # Antigravity 插件清单
├── mcp_config.json              # MCP Server 启动配置
├── install.sh / uninstall.sh    # 零运行时 node_modules 原子安装与卸载脚本
├── assets/logo.svg              # 标签页与插件中心矢量图标
├── lib/converter.mjs            # LibreOffice 隔离 Profile 并发转换、textutil/QuickLook 与 LRU 缓存核心
├── src/                         # 统一前端源码 (PDF.js + docx-preview + pptx-preview + SheetJS)
│   ├── viewer-core.js
│   ├── sidecar-entry.js
│   ├── mcp-app-entry.js
│   └── styles.css
├── sidecars/viewer/             # 本机无大小限制 Sidecar 预览服务 (file_extensions)
│   ├── sidecar.json
│   ├── main.mjs
│   └── public/index.html
├── mcp/server.mjs               # Remote SSH 与 AI 工具调用 MCP App 服务端
├── skills/office-preview/       # Agent 技能指引 (SKILL.md)
└── test/smoke.test.mjs          # Node 原生自动化测试
```

## 📄 License

[MIT](./LICENSE) © Joseph2433
