# ppt-review

**简体中文** | [English](./README.en.md)

**严格 0 端口**的本地 PPT 视觉审阅与 AI 改稿协作套件（`v0.4.0`）。同时提供两种互补形态：
1. **独立视觉审阅应用 / Orca 侧边栏插件**：在独立原生桌面窗口或 Orca 侧边栏中渲染每页幻灯片，支持**自动留存 5 版老版本 + 圈选旧版被删模块保留回新版 + 一键整份回滚**、**Apple 风格设置中心（使用指南 / 外观设置 / MCP 一键安装卸载 / 文件位置与数据清理 / 检查更新）**、**批注与演讲者备注分离**、滚轮翻页与拉帘对比。
2. **正版 Microsoft PowerPoint 轻量后台小工具 + 顶部菜单栏极简按钮 (`office-addin/`)**：面向习惯直接在正版 PowerPoint 中审阅的用户，提供 **~49 KB 原生 Ribbon COM 插件** 与 **~65 KB 托盘守护进程**，零依赖、零宏警告、不锁文件、升级免关 PPT，自动将 **现代批注 / 经典批注** 与 **演讲者备注** 分离写入同一份 `.ppt-comments.json`。

两种形态共用**完全一致的 `.ppt-comments.json` 协议**与 **标准 `stdio` MCP Server**，无缝接入 **Codex、OpenCode、Antigravity、Orca、Claude Code、Cursor** 等任意 AI 平台。

---

## 独立应用 vs 后台小工具插件的区别

| 对比维度 | 独立审阅应用 / Orca 侧边栏插件 | 正版 PowerPoint 后台小工具 + 顶部按钮 (`office-addin/`) |
| :--- | :--- | :--- |
| **定位与形态** | 独立的本地可视化审阅台（Windows WebView2 桌面窗 / Orca 侧边栏 / CLI） | 附着在正版 Microsoft PowerPoint 旁的轻量系统托盘小工具（`ppt-review-tray.exe`）+ PPT 顶部菜单栏极简分组（`PptReviewRibbonAddin.dll`） |
| **是否需要打开 PowerPoint** | **不需要**（默认 `officecli` 引擎秒级渲染，也可一键切换 PowerPoint COM） | **配合正版 PowerPoint 使用**（在你正常编辑 / 写原生批注和演讲者备注时自动同步） |
| **批注/备注来源** | 在画布上**单击打点、拖动框选、整页批注**，自动识别命中元素路径 | 直接提取正版 PPT 里的**现代批注（M365/2021 坐标与锚定元素）**、**经典批注坐标**与**底部演讲者备注（Notes）** |
| **核心看家功能** | 滚轮翻页、预览条滚轮/拖拽滚动、自动静默刷新、**修改前后拉帘对比（Before/After）** | **不中断原生 PPT 编辑流**、顶部功能区一键「提取批注 / 复制给 AI / 后台助手」、保存 (`Ctrl+S`) 自动刷新、AI 改完后安全热重载并跳回原页 |
| **体积与资源占用** | 依赖 Node.js 22+ 与系统 WebView2（窗口打开时约 ~120–200 MB） | 纯原生 `.NET Framework 4.8`（Windows 内置零依赖），**托盘 exe ~65 KB + Ribbon DLL ~49 KB**，常驻内存 ~20–30 MB，待机 **0% CPU** |
| **文件锁与并发改稿** | `officecli` 引擎全程不锁 `.pptx`，AI 可随时直接写回磁盘，窗口自动刷新对比 | 读取时通过非阻塞快照（`SaveCopyAs`）绝不干扰编辑；AI 改稿后可通过托盘「安全热重载」自动回到原页 |
| **数据互通** | 写入并监听同目录 `<文件名>.ppt-comments.json`（保留手动打点） | 增量合并到**同一份** `<文件名>.ppt-comments.json`（保留手动打点，仅按 `externalId` 同步 PPT 批注与备注） |
| **适合什么场景？** | **AI 批量改稿闭环主力**：不需反复开关 PPT，适合边看图、框选批注、AI 自动改稿、拉帘验收前后差异 | **原生 Office 深度编辑流**：在正版 PowerPoint 里自己改版/开会评审时顺手加批注和备注，随时一键喂给 AI 处理 |

> 两者可以**混合并用**：在正版 PowerPoint 里写原生批注/备注由后台小工具自动同步，同时在独立应用里查看拉帘对比或补充框选批注，共用同一份 `.ppt-comments.json` 与 `ppt-review-mcp`，互不覆盖。

---

## v0.4.0 核心特性

### 历史 5 版留存 + 圈选老版本内容恢复（v0.4.0 重点新增）
- **最多自动保存 5 版老版本**：每次打开或修改 PPT 时，按文件 SHA-1 去重自动备份完整 `.pptx` 与对应渲染缓存至 `%LOCALAPPDATA%\ppt-review\history\`（每份 PPT 保留当前版 + 最多 5 版老版本，超出自动淘汰最旧版），关闭重启应用后依然可随时对比与恢复。
- **局部圈选恢复被 AI 删掉的模块**：对比旧版时，点击 **「圈选恢复」** 即可切换到老版本画面，在画面上**直接单击或拖框圈选**被 AI 误删的图表/卡片/文案（自动命中旧版元素路径与内容片段），一键生成带老版备份 `.pptx` 绝对路径的 `[恢复]` 指令，AI 可 100% 原样把该模块取回新版 PPT；也支持一键「+ 恢复此页整页」。
- **安全整份回滚**：支持一键「回滚整份到此版」，回滚前自动备份当前版本，绝不丢稿。
- **MCP 工具同步升级**：新增 `ppt_review_list_snapshots` 工具，AI 代理可直接列出历史备份 `.pptx` 路径。

### 全新 Apple 风格「设置中心」（v0.4.0 重点新增）
- 点击顶栏右上角 **「⚙ 设置」** 即可打开 5 栏毛玻璃设置面板（适配宽屏桌面与窄屏 Orca 侧边栏）：
  1. **📖 基础使用**：4 步改稿闭环指南与全部快捷键速查表。
  2. **🎨 界面与交互**：主题外观（跟随系统 / 深色 / 浅色）、界面密度（标准 / 紧凑）、默认渲染引擎、默认「复制给 AI」范围、自动刷新与已解决批注开关，全部即时生效并持久化。
  3. **🔌 MCP 与插件**：实时检测并支持**一键安装 / 重新同步 / 卸载** 全局 CLI/MCP、Codex CLI、Antigravity、OpenCode、Claude Code、Orca 侧边栏插件与正版 PowerPoint 顶部菜单插件，并附通用 stdio MCP JSON 一键复制。
  4. **💾 文件与数据**：一键打开或复制所有本地保存路径（程序目录、历史快照目录、渲染缓存、配置 `state.json`、Office 插件、内嵌 `officecli`、当前批注 JSON），实时统计磁盘占用，支持清理渲染缓存、清空历史快照（或按单份 PPT 逐个清理）与清空最近记录。
  5. **ℹ️ 关于与更新**：展示当前版本、MIT 协议、创作作者（`JinSunny0908`）、GitHub 原网址（浏览器打开 / 复制），以及实时对接 GitHub Releases 的 **「检查更新」**。

### 启动提速与顶栏精简（v0.4.0 优化）
- 双击桌面版不再强制自动重开上次 PPT（秒进首页，上次文件排在最近列表首位随点随开，加载中也可随时改选其他 PPT）；移除多余「路径」按钮，并在原位置升级为醒目的蓝底 **「打开 PPT」** 主按钮。

### 批注与演讲者备注彻底分离（v0.3.1）
- **数据结构彻底解耦**：`.ppt-comments.json` 将 **审阅批注 (`comments[]`, ID `c-NNN`)** 与 **演讲者备注 (`notes[]`, ID `n-NNN`)** 完全分库存储，各自维护独立计数 `summary` 与 `notesSummary`；读取旧版 JSON 时自动将历史 `source: "powerpoint-note"` 条目无损迁移至 `notes[]`。
- **默认仅修改批注，不误改备注**：独立客户端、PowerPoint 顶部按钮、系统托盘、CLI 与 MCP 的「复制/生成给 AI」均**默认 `scope = comments`**，并在提示词末尾显式声明「仅处理审阅批注，请勿改动各页原有的演讲者备注（Notes）」。
- **按需自由切换发送范围**：
  - **独立客户端 / Orca 侧边栏**：右侧栏升级三段切换 **「本页 | 批注 | 备注」**；顶栏「复制给 AI」旁新增范围选择器：**仅批注（默认）/ 本页批注 / 仅备注 / 批注+备注**，并新增 4 个一键常用短语标签（删掉 / 精简文案 / 优化排版 / 强化配色）。
  - **正版 PowerPoint 顶部菜单栏**：升级原生 Office **`splitButton`** 下拉菜单——主按钮单击默认「仅复制批注给 AI」，下拉可按需选择「仅复制演讲者备注给 AI」或「复制批注 + 备注给 AI」。
  - **系统托盘与命令行**：托盘右键拆分 3 个复制菜单，CLI 支持 `--scope comments|notes|all` 与 `--slide <n>`。
- **稳定性与细节打磨（v0.3.1 全量自检修复）**：
  - 修复 Windows 桌面窗深色标题栏适配（自动跟随系统 `AppsUseLightTheme`）；修复快速滚轮翻页竞态；修复 C# `JavaScriptSerializer` 写出 `\u0026`/`\u003c` 转义与缺键异常；为 COM `SaveCopyAs` 增加重试退避；升级 `office-addin/install.ps1` 为**版本目录无锁部署**，即使正版 PowerPoint 处于打开状态也可无缝升级。

### 独立审阅应用 / Orca 侧边栏
- **严格零端口（Zero-Port）**：Orca IPC / WebView2 `SetVirtualHostNameToFolderMapping` + `stdin/stdout` NDJSON / `stdio` MCP，全链路不监听任何 TCP/UDP 端口。
- **流畅翻页与预览滚动**：
  - **主画布智能滚轮**：适配状态下鼠标滚轮直接上/下翻页（带防抖与触控板阈值）；`Ctrl + 滚轮` 缩放；放大状态下 `Alt + 滚轮` 仍可翻页。
  - **预览缩略图条交互**：悬停垂直滚轮自动映射为横向滚动，支持鼠标按住拖拽滑动（区分单击切页与拖动）。
  - **快捷导航**：支持 `← / → / ↑ / ↓ / PageUp / PageDown / Home / End` 及点击页码 `5 / 35` 直接输入页码跳转；自动预加载相邻页（`±2`）。
- **自动刷新与修改前后对比**：
  - **自动刷新开关**（默认开启）：监听 `.pptx` 保存后防抖静默刷新，不闪全屏 loading，写批注期间自动延后不打断。
  - **改前 / 改后拉帘对比（Before / After）**：重渲染前自动保留上一版快照，支持点击「对比上一版」左右拖拽拉帘，或随时**按住空格键 (`Space`)** 瞬切查看改前画面。
- **双渲染引擎 + 漏字根因修复**：
  - 修复 PowerPoint COM 引擎模板转义导致的 `S/s` 漏字缺陷（如 `USB` → `U B`、`Poseidon` → `Po eidon`），并升级缓存版本自动重建干净元数据。
  - 默认 `officecli` 引擎秒级渲染 + Shadow DOM 矢量缩放；一键切换 PowerPoint COM 或图片目录模式。

### 正版 Microsoft PowerPoint 轻量后台小工具 + 顶部菜单栏插件
- **极简原生顶部菜单栏按钮**：无需管理员权限（仅写 `HKCU`）、无需 VSTO、无 VBA 宏弹窗，在正版 PowerPoint 的 **「开始 (TabHome)」** 和 **「审阅 (TabReview)」** 顶部功能区自动新增极简分组 **「AI 审阅」**：
  - **提取批注**：即使刚写完尚未保存，也通过无损分离快照提取全部现代批注（坐标 + 锚定形状 + 回复线程 + 已解决状态）、经典批注与演讲者备注，~40–100ms 分别刷新同目录 `.ppt-comments.json` 的 `comments[]` 与 `notes[]`。
  - **复制给 AI（下拉分流）**：主按钮一键仅复制「审阅批注」给 AI（不动备注），下拉可选「仅备注」或「批注+备注」。
  - **后台助手**：一键拉起 65 KB 系统托盘守护进程。
- **轻量化后台托盘守护 (`ppt-review-tray.exe`)**：
  - 自动感知正版 PowerPoint 当前打开的 `.pptx`，内核级 `FileSystemWatcher` 监听 `Ctrl+S` 保存自动刷新 `.ppt-comments.json`。
  - 支持右键切换「是否同时提取演讲者备注」、双击托盘图标默认仅复制批注给 AI、AI 改稿后一键「安全热重载当前 PPT（自动跳回原页）」。
  - 同时支持零 UI 命令行模式：`ppt-review-tray.exe --extract <file.pptx>` / `--copy-ai <file.pptx> [--scope comments|notes|all]`。

---

## 项目架构

```text
ppt-review/
├── core/                      # 共享核心（Orca / 独立桌面 / MCP 100% 复用）
│   ├── types.ts               # 统一数据结构与协议类型（含 PPT 批注/备注来源字段）
│   ├── store.ts               # .ppt-comments.json 原子读写、形状命中测试、AI Prompt 生成
│   ├── renderer.ts            # officecli-html + PowerPoint COM + 图集 + 并发锁 + 原子缓存
│   ├── service.ts             # 平台无关业务服务与文件监听
│   └── core.test.ts           # 核心与回归单元测试
├── ui/                        # 共享自适应前端（Apple 风格 + 滚轮翻页 + 自动刷新 + 前后对比）
│   ├── index.html
│   ├── style.css
│   ├── bridge.js              # 多宿主桥接层（Orca IPC / WebView2 / 扩展 Webview）
│   └── main.js                # 宿主无关交互、Shadow DOM 渲染、对比拉帘与预加载
├── host-win/                  # Windows 严格 0 端口桌面窗宿主（Edge WebView2 + stdio NDJSON）
│   ├── Program.cs
│   └── build.ps1
├── office-addin/              # 正版 Microsoft PowerPoint 轻量后台小工具 + 顶部 Ribbon 插件
│   ├── PptNotesExtractor.cs   # 共享零依赖 OOXML 批注/现代批注/演讲者备注提取器
│   ├── PptReviewTray.cs       # 轻量系统托盘后台守护 + CLI 提取工具 (~60 KB)
│   ├── PptReviewRibbonAddin.cs# 原生 PowerPoint COM Ribbon 插件 (~43 KB，HKCU 免管理员)
│   ├── build.ps1              # 自动识别本机 Office 位数 (x64/x86) 并编译
│   ├── install.ps1            # 一键编译并注册到正版 PowerPoint 顶部菜单栏
│   └── uninstall.ps1          # 一键彻底卸载清理
├── installer-win/             # Apple 风格单文件 Win x86 WebView2 安装包构建源码
├── cli/
│   └── index.ts               # 独立 `ppt-review` 命令行
├── mcp/
│   ├── server.ts              # 零依赖标准 stdio MCP Server
│   └── mcp.test.ts            # MCP 端到端协议测试
├── orca-plugin/               # Orca 侧边栏插件清单与测试
└── scripts/
    ├── setup.ps1              # Windows 一键初始化（支持 -EmbedOfficeCli / -InstallOfficeAddin）
    └── sync-orca-plugin.mjs
```

---

## 快速安装（Windows）

### 1. 安装独立审阅应用 + CLI + MCP + Orca 插件
要求：**Node.js `>= 22.6`**、Windows 10/11（内置 Edge WebView2）。推荐安装 [officecli](https://github.com/iOfficeAI/OfficeCLI)。

```powershell
git clone https://github.com/JinSunny0908/ppt-review.git
cd ppt-review

# 一键初始化：编译 0 端口桌面宿主 + 安装全局命令 + 同步 Orca 插件
# 加上 -EmbedOfficeCli 可内嵌本机 officecli.exe；加上 -InstallOfficeAddin 可同时装好正版 PPT 顶部插件
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/setup.ps1 -EmbedOfficeCli -InstallOfficeAddin
```

验证环境与单元测试：
```powershell
ppt-review doctor
node --test core/core.test.ts mcp/mcp.test.ts
```

### 2. 单独安装 / 卸载正版 Microsoft PowerPoint 插件与后台小工具
无需 Node.js、无需管理员权限（自动检测正版 Office 64 位 / 32 位并仅注册在当前用户 `HKCU`）：

```powershell
# 编译并安装到正版 PowerPoint 顶部菜单栏（开始 / 审阅 ->「AI 审阅」）
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/install.ps1

# 安装并立即启动系统托盘后台助手
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/install.ps1 -LaunchTray

# 如需彻底卸载（清理注册表与托盘文件）
powershell -NoProfile -ExecutionPolicy Bypass -File office-addin/uninstall.ps1
```

安装完成后重启正版 Microsoft PowerPoint，即可在顶部 **「开始」** 与 **「审阅」** 选项卡右侧看到极简 **「AI 审阅」** 按钮组。

### 3. 打包 Apple 风格 Win x86 单文件安装包（`.exe`）
```powershell
npm run build-installer
# 生成单文件 PE32 (Win x86) 安装包：release/ppt-review-setup-x86.exe
```

---

## 使用方式

### 1. 独立 0 端口 CLI（通吃所有终端与 AI 平台）
```powershell
ppt-review open ./presentation.pptx                             # 唤起 0 端口桌面审阅窗
ppt-review comments ./presentation.pptx                         # 仅查看待处理审阅批注（--scope notes|all 可切换）
ppt-review resolve ./presentation.pptx c-001 n-001              # 标记批注或备注已解决（--reopen 重新打开）
ppt-review prompt ./presentation.pptx                           # 生成仅含批注的 AI 改稿指令（默认不改动备注）
ppt-review prompt ./presentation.pptx --scope notes --slide 5   # 仅导出第 5 页备注 / --scope all 合并导出
ppt-review render ./presentation.pptx --force                   # 强制重渲染并更新缓存
```

### 2. 接入任意支持 MCP 的 AI 平台

#### Codex CLI (`~/.codex/config.toml`)
```toml
[mcp_servers.ppt-review]
command = "ppt-review-mcp"
args = []
```

#### OpenCode (`opencode.json`)
```json
{
  "mcp": {
    "ppt-review": {
      "type": "local",
      "command": ["ppt-review-mcp"],
      "enabled": true
    }
  }
}
```

#### Antigravity / Claude Code / Cursor (`mcp_config.json` / `.mcp.json`)
```json
{
  "mcpServers": {
    "ppt-review": {
      "command": "ppt-review-mcp",
      "args": []
    }
  }
}
```

#### MCP 暴露的工具列表
| 工具名 | 说明 |
| :--- | :--- |
| `ppt_review_open` | 渲染并唤起严格 0 端口独立桌面审阅窗口 |
| `ppt_review_list_comments` | 读取 `.ppt-comments.json`（支持 `scope: comments\|notes\|all` 与状态/页码筛选，默认 `comments`） |
| `ppt_review_resolve` | 批量将批注（`c-NNN`）或备注（`n-NNN`）标记为 `resolved` 或 `open` |
| `ppt_review_add_comment` | 程序化添加批注（带坐标时自动命中对应形状与 `data-path`） |
| `ppt_review_render` | 触发重新渲染并返回各页标题与元素路径 |
| `ppt_review_prompt` | 生成 AI 改稿提示词（默认 `scope: "comments"` 仅改批注不动备注；支持 `notes`/`all` 及 `slide` 过滤） |
| `ppt_review_officecli_info` | 返回解析到的 `officecli` 路径与来源（`env` / `embedded` / `system`） |
| `ppt_review_list_snapshots` | 列出当前 PPT 保存的最多 5 版历史老版本备份 `.pptx` 路径与元信息，供 AI 精准取回被删模块 |

### 3. Orca 侧边栏插件
```powershell
node scripts/sync-orca-plugin.mjs
orca plugin dev load "$env:USERPROFILE\.orca\plugins\ppt-review"
orca plugin open local.ppt-review
```

---

## 本地批注 JSON 格式（`<文件名>.ppt-comments.json`）

独立应用与正版 PowerPoint 插件共享同一套 Schema：

```json
{
  "schemaVersion": 1,
  "deckPath": "C:\\path\\to\\deck.pptx",
  "deckName": "deck.pptx",
  "commentsPath": "C:\\path\\to\\deck.ppt-comments.json",
  "slideCount": 12,
  "slideSize": { "width": 960, "height": 720, "aspectRatio": "4:3" },
  "summary": { "total": 1, "open": 1, "resolved": 0 },
  "notesSummary": { "total": 1, "open": 1, "resolved": 0 },
  "comments": [
    {
      "id": "c-001",
      "slide": 2,
      "kind": "pin",
      "x": 38.5,
      "y": 14.2,
      "category": "排版",
      "text": "主标题字号调大到 28pt，颜色改深蓝",
      "source": "powerpoint-comment",
      "author": "Sunny",
      "externalId": "ppt-mc-2-{GUID}",
      "target": {
        "shapeName": "HeroTitle",
        "textSnippet": "产品架构总览",
        "box": { "x": 4.6, "y": 4.6, "w": 91.1, "h": 8.2 }
      },
      "status": "open",
      "createdAt": "2026-12-17T01:50:00.000Z",
      "updatedAt": "2026-12-17T01:50:00.000Z"
    }
  ],
  "notes": [
    {
      "id": "n-001",
      "slide": 2,
      "text": "演讲者口播备注：数据来源 2026 Q2 研报，默认不随批注发送给 AI",
      "source": "powerpoint-note",
      "externalId": "ppt-note-2",
      "status": "open",
      "createdAt": "2026-12-17T01:50:00.000Z",
      "updatedAt": "2026-12-17T01:50:00.000Z"
    }
  ]
}
```

## License

MIT
