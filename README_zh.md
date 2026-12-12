# DCC Buddy for Office

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/dcc-buddy-dark.svg">
  <img src="docs/assets/brand/dcc-buddy-light.svg" width="252" alt="DCC Buddy">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/powerpoint-dark.svg">
  <img src="docs/assets/brand/powerpoint-light.svg" width="32" alt="">
</picture> PowerPoint ·
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/word-dark.svg">
  <img src="docs/assets/brand/word-light.svg" width="32" alt="">
</picture> Word ·
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/brand/excel-dark.svg">
  <img src="docs/assets/brand/excel-light.svg" width="32" alt="">
</picture> Excel

`dcc-mcp-office` 是 DCC-MCP 生态的 Office 通用底座，为 PowerPoint / Word / Excel / Outlook /
Visio / Project / Access 提供任务级 MCP 能力（批量转 PDF、批量替换、从零
生成文档、操作当前文档等）。

本仓库实现[架构方案](./docs/proposals/office-automation-platform-v1.0.md)中的
**共享核心**：`office-rpc/1` 线协议、各应用文档 IR、C# STA COM Sidecar
运行时（`office-host`）、Open XML 批处理 Worker、Microsoft Graph 连接器和
Office 通用 Skill Pack。应用专属适配层放在薄的兄弟仓库中（如同
`dcc-mcp-maya` 依赖 `dcc-mcp-core` 一样依赖本仓库）：

| 仓库 | 范围 | 状态 |
|---|---|---|
| **dcc-mcp-office**（本仓库） | 协议 / IR / C# 运行时 / Open XML / Graph / 通用技能 | 仓库 M1 完成；M2 共享核心已具备 |
| dcc-mcp-PowerPoint | Deck 生成、Slide 编排、评审 Deck | 方案 Phase 1；外部适配器 |
| dcc-mcp-word | 重排、域、目录 | 方案 Phase 2；外部适配器 |
| dcc-mcp-excel | 计算、表格、图表、Graph Workbook | 方案 Phase 2；外部适配器 |
| dcc-mcp-outlook | 草稿、日历 | 规划中的方案 Phase 3；外部适配器 |

## 安装与启用

请通过官方 [`dccmcp` CLI](https://github.com/dcc-mcp/dcc-mcp-cli) 安装和启用
DCC-MCP：它是管理适配器、Skill 与宿主连接的标准控制面。旧名称
`dcc-mcp-cli` 仅作为兼容别名保留。

```bash
# Linux 和 macOS
curl -fL https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.sh -o install-cli.sh
sh ./install-cli.sh
```

```powershell
# Windows
Invoke-WebRequest https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.ps1 -OutFile .\install-cli.ps1
& .\install-cli.ps1
```

安装后用 `dccmcp --version` 确认 CLI 安装，用 `dccmcp doctor` 检查本地就绪状态。
`dccmcp doctor` 只报告网关与实例状态，不会启动服务，因此在全新安装后即可运行。
`dccmcp list` 是实时清单命令：它会在需要时自动启动回环网关，但只显示已由外部
运行时启动并注册的实例；Skill 发现本身不会启动任何 Office 进程。网关生命周期
由 DCC-MCP 运行时负责（机器级 `dcc-mcp-server gateway` daemon，由各 DCC 后端的
Runtime Supervisor 拉起并守护），启动与注册细节见
[网关指南](https://github.com/dcc-mcp/dcc-mcp-core/blob/main/docs/guide/gateway.md)。

本地源码使用时，先执行 `vx run build` 构建 Host，再把生成的可执行文件解析为
**绝对路径**后赋给 `DCC_OFFICE_HOST_EXE`。客户端定位器会用 `is_file()` 按进程
工作目录校验该变量；一旦服务在仓库根目录之外启动，相对路径会直接失败：

```powershell
$resolvedHost = (Resolve-Path "dotnet/Office.Automation.Host/bin/Debug/net8.0-windows/dcc-office-host.exe").Path
$env:DCC_OFFICE_HOST_EXE = $resolvedHost   # Rust 客户端定位器
$env:DCC_OFFICE_HOST = $resolvedHost       # Python 适配器客户端定位器
```

Rust 客户端读取 `DCC_OFFICE_HOST_EXE`；PowerPoint 适配器内置的 Python 客户端
读取 `DCC_OFFICE_HOST`，之后才回退到可执行文件的 `lib` 目录与 `PATH`，它并不
读取 `DCC_OFFICE_HOST_EXE`。请把两者设为同一个绝对路径，使本地构建的 Host
在两条链路上都能被找到。设置这些变量只让客户端定位二进制，不会启动或注册网关。

进程只在启动时继承环境变量。请在上面的赋值之后，从**同一个 PowerShell 会话**
启动或重启适配器（或在适配器的启动环境中先设好这两个变量再启动）。已经运行的
适配器，以及从其它 shell 启动的适配器，都看不到这些值，可能回退到 `lib`/`PATH`
或报 `OFFICE_HOST_NOT_FOUND`。

Rust crate、C# Host 与 Office Skill 都是本仓库的源码组件，并不是 `dccmcp`
从 marketplace 安装的包。官方 marketplace 目录当前没有 Office 条目，也没有
`office` 目标，因此 `dccmcp marketplace search --query office` 找不到可安装的包。
`office-batch-to-pdf`、`office-global-text-replace` 与
`office-generate-production-dashboard` 这些 Skill 位于本仓库的
[`skills/`](./skills/README.md) 目录，并不在适配器包内。请通过安装对应的应用
适配器来启用 Office 能力（可从目录安装的 `powerpoint` 适配器只附带它自己的
`powerpoint-*` Skill 包）：

```bash
dccmcp dcc-types                          # powerpoint / word / excel 可从目录安装
dccmcp install --dcc-type powerpoint      # 先审阅安装计划，确认后加 -x 执行
dccmcp lint skills --warnings-as-errors   # 校验本仓库本地 SKILL.md 包
```

在同一个 PowerShell 会话中启动已安装的适配器，使其继承上面设置的 Host 变量。
启动器会把自带的 Skill 包与 Python 运行时挂载到官方 `dcc-mcp-server`，由后者
注册 `powerpoint` 实例；使用工具期间请保持该进程运行：

```powershell
dcc-mcp-powerpoint serve
```

适配器启动并注册后，刷新其 Skill 列表：

```bash
dccmcp reload-skills --dcc-type powerpoint
```

marketplace 仅用于可选的社区扩展。当上游发布真正的 Office 包后，先用
`dccmcp marketplace search --dcc powerpoint` 确认确切包名，再执行
`dccmcp marketplace inspect <package_name>` 与
`dccmcp marketplace install <package_name> --dcc powerpoint`。宿主配置详见
[`docs/operations.md`](./docs/operations.md)。

## 可执行 Showcase 展廊

![dcc-mcp-office 将受治理的结构化输入转换为可编辑的 PowerPoint、Word、Excel 与经过验证的 PDF 证据](./docs/images/office-suite-showcase.webp)

仓库内置七个真实案例，覆盖当前 PowerPoint、Word、Excel 全链路。每个
案例都提供可编辑源文件、Office 原生渲染、脱敏后的 `office-rpc/1` 记录与
SHA-256 清单；展示结果来自本仓库的 Open XML 与桌面 COM 路径，不使用替代
渲染器冒充 Office 结果。

| 演示系统 | 文档与数据 |
|---|---|
| [![同一个故事通过三套项目自有品牌模板生成](./showcase/template-gallery/preview.png)](./showcase/template-gallery/) | [![精美 Word 简报经原生 Word 导出](./showcase/word-executive-brief/preview.png)](./showcase/word-executive-brief/) |
| [![原创现代图片素材进入语义化幻灯片布局](./showcase/image-rich-deck/preview.png)](./showcase/image-rich-deck/) | [![可编辑 Excel 能力仪表盘经原生 Excel 渲染](./showcase/production-dashboard/preview.png)](./showcase/production-dashboard/) |

进入[完整 Showcase 展廊](./showcase/README_zh.md)，还可以查看模板优先的
Deck 流水线、跨 Office 批量转 PDF、带确认门禁与检查点的全局替换，以及
对应的可复现验证证据。Graph、Office.js 和后续应用适配器仍不在当前展廊的
实证范围内。

## 核心原则

1. Rust 网关（既有 `dcc-mcp-core`）负责控制面，C# 负责 Office COM 数据面；
2. 每个 Office 应用独立 Sidecar 进程，共享同一套 C# Runtime；
3. 批量静态处理优先 Open XML，最终高保真渲染优先 Office COM；
4. Agent 只见任务级 Capability，不见原始 COM 成员；
5. 所有复杂写入具备检查点、验证、预览和可追踪结果。

## 快速开始

C# 开发使用 [vx](https://github.com/loonghao/vx)（通用版本执行器）：`vx.toml`
锁定 .NET 8 LTS SDK，`vx.lock` 保证可复现安装。CI 通过官方
[`loonghao/vx`](https://github.com/loonghao/vx) GitHub Action 使用同一套工具链。

```bash
cargo test
vx setup            # 安装 vx.toml 中锁定的 .NET 8 LTS SDK
vx run build        # 使用 vx 管理的 SDK 构建 office-host
vx run self-test    # 宿主自检（编译 + 检查往返，无需安装 Office）
```

## CI / CD

- `ci.yml` — Rust 质量门禁 + 技能 lint + C# 宿主构建自检（Windows，走 `loonghao/vx`）。
- `publish-host.yml` — 每次 dotnet 变更发布单文件 `dcc-office-host.exe` 制品。
- `release.yml` — release-please 自动发版：合并发版 PR 后自动打 tag，用 vx
  工具链构建宿主并挂载 `dcc-office-host.exe` 到 GitHub Release。

详见 [README.md](./README.md) 与 [AGENTS.md](./AGENTS.md)。

## 许可

MIT
