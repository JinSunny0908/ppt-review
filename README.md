# ppt-review

**简体中文** | [English](./README.en.md)

**严格 0 端口**的本地 PPT 视觉审阅与 AI 改稿协作套件：在侧边栏或独立原生桌面窗口中渲染每页幻灯片，支持**单击打点、拖动框选、整页批注**，自动识别命中的 `officecli` 元素路径并实时写入同目录 `.ppt-comments.json`，通过 **标准 `stdio` MCP Server** 与 **独立 CLI** 覆盖 **Codex、OpenCode、Antigravity、Orca、Claude Code、Cursor** 等任意 AI 平台。

---

## 核心特性

- **严格零端口（Zero-Port）**：
  - **Orca 侧边栏插件**：通过 Orca 原生本地 IPC（`orca.plugin.request` / `orca.panels.post`）通信。
  - **独立桌面审阅窗**：基于 Windows Edge WebView2 的 `SetVirtualHostNameToFolderMapping` + `stdin/stdout` NDJSON 管道通信。
  - **MCP Server**：纯 `stdio` JSON-RPC 2.0（零外部 npm 依赖，同时兼容 NDJSON 与 `Content-Length` 双帧格式）。
  - 全链路 **不监听任何本地 TCP/UDP 端口**。
- **双渲染引擎 + 支持内嵌 `officecli`**：
  - **`officecli` 引擎（默认推荐）**：调用 `officecli view <pptx> html` 秒级渲染整份 PPT（29 页仅 ~1.3s），不启动 PowerPoint、不锁已打开的文件；在隔离 Shadow DOM 中矢量缩放渲染，放大 150%/200% 依然清晰，并直接提取每个元素的 `data-path`（如 `/slide[1]/shape[@id=16]`）。
  - **`PowerPoint COM` 引擎（一键切换）**：Windows 本机先复制临时副本再静默导出高清图，不干扰桌面已打开的 PowerPoint，兼容旧版 `.ppt` 与复杂图表。
  - **图片目录模式**：支持直接审阅已导出的 PNG/JPG/WebP 幻灯片文件夹。
- **自适应交互 UI**：
  - 窄侧边栏（`< 320px`）自动换行防裁切；拉宽（`>= 680px`）自动切换为「左画面 + 底部缩略图 / 右独立批注栏」双栏审阅台；拖拽窗口边缘时通过 `ResizeObserver` 实时跟手缩放幻灯片与缩略图。
- **双向实时同步**：
  - 自动监听 `.pptx` 与 `.ppt-comments.json` 变更：AI 修改并保存 PPT 后界面自动亮灯提示一键重渲染；AI 标记批注为 `resolved` 后画面标记实时变绿同步。

---

## 项目架构

```text
ppt-review/
├── core/                  # 共享核心（Orca / 独立桌面 / MCP 100% 复用）
│   ├── types.ts           # 统一数据结构与协议类型
│   ├── store.ts           # .ppt-comments.json 原子读写、形状命中测试、AI Prompt 生成
│   ├── renderer.ts        # officecli-html + PowerPoint COM + 图集 + 并发锁 + 原子缓存
│   ├── service.ts         # 平台无关业务服务与文件监听
│   └── core.test.ts       # 核心单元测试
├── ui/                    # 共享自适应前端
│   ├── index.html
│   ├── style.css
│   ├── bridge.js          # 多宿主桥接层（自动识别 Orca IPC / WebView2 / 扩展 Webview）
│   └── main.js            # 宿主无关的前端交互与 Shadow DOM 矢量渲染
├── host-win/              # Windows 严格 0 端口桌面窗宿主（Edge WebView2 + stdio NDJSON）
│   ├── Program.cs         # 精简 C# 宿主源码（编译后 ~11 KB）
│   └── build.ps1          # 调用系统内置 csc.exe 编译，自动定位本机 WebView2 DLL
├── cli/
│   └── index.ts           # 独立 `ppt-review` 命令行
├── mcp/
│   ├── server.ts          # 零依赖标准 stdio MCP Server
│   └── mcp.test.ts        # MCP 端到端协议测试
├── orca-plugin/           # Orca 侧边栏插件清单与测试
└── scripts/
    ├── setup.ps1          # Windows 一键初始化（编译宿主 + 安装全局命令 + 同步 Orca 插件）
    └── sync-orca-plugin.mjs
```

---

## 快速安装（Windows）

### 环境要求
- **Node.js** `>= 22.6`（原生运行 `.ts`，无需打包编译）
- **Edge WebView2 Runtime**（Windows 10/11 默认内置）
- **OfficeCLI**（推荐安装 [officecli](https://github.com/iOfficeAI/OfficeCLI)，或通过 `setup.ps1 -EmbedOfficeCli` 自动内嵌到 `vendor/officecli/`；无 `officecli` 时也可回退使用本机 PowerPoint COM）

### 一键初始化
```powershell
git clone https://github.com/JinSunny0908/ppt-review.git
cd ppt-review

# 编译 0 端口 WebView2 桌面宿主 + 安装全局命令到 ~/.local/bin + 同步 Orca 插件
# 如需把本机 officecli.exe 内嵌进项目 vendor/officecli/，加上 -EmbedOfficeCli
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/setup.ps1 -EmbedOfficeCli
```

验证环境与单元测试：
```powershell
ppt-review doctor
npm test
```

### 打包 Apple 风格 Win x86 单文件安装包（`.exe`）
```powershell
npm run build-installer
# 生成单文件 PE32 (Win x86) 安装包：release/ppt-review-setup-x86.exe
```

---

## 使用方式

### 1. 独立 0 端口 CLI（通吃所有终端与 AI 平台）
```powershell
# 唤起 0 端口原生桌面审阅窗口
ppt-review open ./presentation.pptx

# 查看当前待处理批注
ppt-review comments ./presentation.pptx

# 批量标记批注为已解决（或加 --reopen 重新打开）
ppt-review resolve ./presentation.pptx c-001 c-002

# 生成给 AI 的完整改稿指令
ppt-review prompt ./presentation.pptx

# 仅渲染并更新本地缓存
ppt-review render ./presentation.pptx --force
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
| `ppt_review_list_comments` | 读取 `.ppt-comments.json` 中的批注（支持按状态/页码筛选） |
| `ppt_review_resolve` | 批量将批注标记为 `resolved` 或 `open` |
| `ppt_review_add_comment` | 程序化添加批注（带坐标时自动命中对应形状与 `data-path`） |
| `ppt_review_render` | 触发重新渲染并返回各页标题与元素路径 |
| `ppt_review_prompt` | 生成汇总待处理批注的 AI 改稿提示词 |
| `ppt_review_officecli_info` | 返回解析到的 `officecli` 路径与来源（`env` / `embedded` / `system`） |

### 3. Orca 侧边栏插件
运行 `npm run sync-orca` 将共享核心与 UI 同步到 `~/.orca/plugins/ppt-review`，然后在 Orca 中加载并打开：
```powershell
orca plugin dev load "$env:USERPROFILE\.orca\plugins\ppt-review"
orca plugin open local.ppt-review
```

---

## 本地批注 JSON 格式（`<文件名>.ppt-comments.json`）

```json
{
  "schemaVersion": 1,
  "deckPath": "C:\\path\\to\\deck.pptx",
  "deckName": "deck.pptx",
  "commentsPath": "C:\\path\\to\\deck.ppt-comments.json",
  "slideCount": 12,
  "slideSize": { "width": 960, "height": 720, "aspectRatio": "4:3" },
  "summary": { "total": 1, "open": 1, "resolved": 0 },
  "comments": [
    {
      "id": "c-001",
      "slide": 2,
      "kind": "pin",
      "x": 38.5,
      "y": 14.2,
      "category": "排版",
      "text": "主标题字号调大到 28pt，颜色改深蓝",
      "target": {
        "shapeName": "/slide[2]/shape[@id=16]",
        "textSnippet": "产品架构总览",
        "box": { "x": 4.6, "y": 4.6, "w": 91.1, "h": 8.2 }
      },
      "status": "open",
      "createdAt": "2026-12-15T08:00:00.000Z",
      "updatedAt": "2026-12-15T08:00:00.000Z"
    }
  ]
}
```

## License

MIT
