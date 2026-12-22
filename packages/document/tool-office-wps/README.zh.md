---
description: "通过 WPS Office RPC（pywpsrpc）读取 Word、Excel 和 PowerPoint 文本的可选模型工具。"
kind: "package-reference"
---

# @deepseek-ai/dsh-tool-office-wps

[English](README.md) | 中文

## 概述

`dsh-tool-office-wps` 注册 `office_read` 工具，通过 WPS Office RPC（`pywpsrpc`）提取 Word、Excel 和 PowerPoint 文档中的文本。该插件是可选的，随附 bundle 不会挂载它。提取需要 Linux 版 WPS Office、可导入 `pywpsrpc` 的 Python 解释器，以及挂载在 Host 上的 `ctx.subprocess` provider；除非 `useXvfb` 为 false，helper 会通过 `xvfb-run` 重新启动以使用私有虚拟显示。输入保持只读，结果受配置的输入、工作表和输出上限约束。

## 目录

- [使用本包](#use-this-package)
- [理解实现](#understand-the-implementation)
- [进一步探索](#further-exploration)
- [模型体验](#model-experience)
- [已知限制与延期工作](#known-limitations-and-deferred-work)
- [开发备注](#dev-note)

-----

<a id="use-this-package"></a>
## 使用本包

在已安装 Linux 版 WPS Office 且可启动的 Python 3.10+ 环境中安装 `pywpsrpc`。`pywpsrpc` 只提供 Linux 版 WPS Office RPC 接口的绑定。使用默认的私有虚拟显示时安装 `xvfb-run`（`xvfb` 包）；也可设置 `useXvfb: false` 改用当前 `DISPLAY`。在插件旁挂载 `@deepseek-ai/dsh-subprocess-local` 等 subprocess provider；工具需要 `ctx.tools`、`ctx.fs` 和 `ctx.workingDirectory`，并在每次调用时读取 `ctx.subprocess`，因此缺少 subprocess provider 时调用会以不可用失败，而不会阻止插件加载。

插件不属于随附 bundle。在 profile overlay 或 `--patch` 文件中添加一行：

```yaml
- insert:
    - id: office-wps-reader
      name: '@deepseek-ai/dsh-tool-office-wps'
      config:
        pythonPath: /usr/bin/python3
```

| 字段 | 默认值 | 含义 |
|---|---|---|
| `pythonPath` | `python3` | 可导入 `pywpsrpc` 的 Python 可执行文件名或绝对路径 |
| `timeoutMs` | `120000` | 一次提取的截止时间，包含 Python 启动和 WPS Office 自动化 |
| `maxInputBytes` | `52428800` | 通过文件系统服务读取的源文档最大字节数 |
| `maxOutputBytes` | `102400` | 完整渲染工具结果的最大 UTF-8 字节数 |
| `maxSheetRows` | `1000` | 每个工作表提取的最大行数 |
| `maxSheetColumns` | `100` | 每个工作表提取的最大列数 |
| `useXvfb` | `true` | 通过 `xvfb-run` 以私有虚拟显示重新启动 helper；false 使用当前 `DISPLAY` |

`office_read` 接受 `.doc`、`.docx`、`.wps`、`.xls`、`.xlsx`、`.et`、`.ppt`、`.pptx` 和 `.dps` 路径。路径相对 Session 工作目录通过 `ctx.fs` 解析，沿用文件系统后端的读取权限，并要求为普通文件。工具通过 stdin 把源文件字节传给 helper 进程，因此输入文件不会被修改，helper 也无需访问原始路径。Word 文档按文档顺序返回正文段落、顶层表格的制表符分隔行以及各节页眉和页脚；表格内段落不会在正文重复，域指令和 Word 控制字符会被清理，内联图片锚点变为 `[image]`。Excel 工作簿以制表符分隔的行返回每个工作表的已用区域；PowerPoint 演示文稿按幻灯片返回文本框文本。

失败是带稳定代码的结构化 `OfficeWpsError`：subprocess 服务、Python 可执行文件、`pywpsrpc` 或 WPS Office RPC 缺失时为 `OFFICE_WPS_UNAVAILABLE`；超过 `maxInputBytes` 时为 `OFFICE_WPS_INPUT_TOO_LARGE`；`maxOutputBytes` 容纳不下结果头和截断提示时为 `OFFICE_WPS_OUTPUT_TOO_LARGE`；WPS Office 无法打开文档时为 `OFFICE_WPS_INVALID_DOCUMENT`；helper 未返回可读结果时为 `OFFICE_WPS_INVALID_OUTPUT`；超过 `timeoutMs` 时为 `OFFICE_WPS_TIMEOUT`；其他 helper 失败为 `OFFICE_WPS_FAILED`。不支持的扩展名抛出 `ToolArgsError`（`INVALID_ARGS`），不在 Agent step 中调用抛出 `ToolContextUnavailableError`（`TOOL_CONTEXT_UNAVAILABLE`），不存在或非普通输入保留各自的 `FsError` 代码。helper 和输出失败的消息前缀为 `cannot read "<path>": `。

超过输出预算或工作表上限的内容会被截断，结果记录 `truncated: true` 并在末尾附带提示；没有续读参数。

-----

<a id="understand-the-implementation"></a>
## 理解实现

<details>
<summary>实现细节 — 点击展开</summary>

工具在启动任何进程之前通过 `ctx.fs.readBytes` 按 `maxInputBytes` 读取文件。它把字节通过 stdin 传给随包的 `src/pywpsrpc_reader.py` helper，只传递 argv，从不使用 shell 命令或模型提供的路径。除非 `useXvfb` 为 false 或 helper 已带有虚拟显示标记，helper 会先把 stdin 保存到私有临时文件，再带该文件路径通过 `xvfb-run` 重新执行自身，因此 stdin 仍然可用且 WPS 使用私有显示。子进程初始化 `pywpsrpc` 的 Qt 应用，按所选类别通过 WPS 文字、表格或演示 RPC 组件以只读方式打开临时副本，并调用 pywpsrpc 访问器，逐一拆解 `(hr, value)` 返回值并检查 HRESULT 失败。Word 提取读取正文段落、顶层表格单元格网格和各节页眉页脚，按范围位置从正文中移除表格内段落，并清理 Word 域指令和控制字符；Excel 和 PowerPoint 提取应用工作表和输出预算。helper 在 stdout 输出一行 `DSH_WPS_RESULT:` JSON，关闭文档、退出 WPS 组件并删除临时目录。工具在配置的截止时间和调用方取消控制下通过 `ctx.subprocess` 运行 helper，解析结果行，并裁剪内容直到完整渲染结果不超过 `maxOutputBytes`。

helper 协议以 `{ "ok": true, "content": string, "truncated": boolean }` 表示成功，以 `{ "ok": false, "error": { "code": "dependency-missing" | "wps-unavailable" | "invalid-document" | "failed", "message": string } }` 表示预期失败。工具校验该结构并映射为 `OfficeWpsError` 代码；缺失或格式错误的结果保持为 `OFFICE_WPS_INVALID_OUTPUT`。标记之前的 WPS stdout 噪声会被忽略。由于 WPS Office 自动化不视为可并发操作，插件在同一工具调用组内标记为独占。

### 源文件映射

| 文件 | 职责 |
|---|---|
| [`src/index.ts`](src/index.ts) | 插件入口、配置 schema、输入解析和 `office_read` 注册 |
| [`src/formats.ts`](src/formats.ts) | 扩展名到类别的识别和接受的扩展名列表 |
| [`src/runner.ts`](src/runner.ts) | Python 可执行文件查找、helper 启动、stdin 传输、结果结构解析、超时与取消 |
| [`src/render.ts`](src/render.ts) | 规范值渲染、UTF-8 截断和完整结果输出适配 |
| [`src/error.ts`](src/error.ts) | `OfficeWpsError` 及其稳定失败代码 |
| [`src/pywpsrpc_reader.py`](src/pywpsrpc_reader.py) | 把 stdin 写入临时文件并针对三类文档调用 WPS Office RPC 提取文本的 helper |

</details>

-----

<a id="further-exploration"></a>
## 进一步探索

- [工具编写参考](../../../docs/cookbook/adding-a-tool.zh.md) — 面向模型的工具在执行、输出、展示和策略方面的约定。
- [Office 工具](../tool-document/README.zh.md) — 基于 LibreOffice 的渲染、转换和重算工具系列。
- [Subprocess 服务](../../subprocess/subprocess/README.zh.md) — 本插件使用的进程提供方和生命周期约定。
- [文档分组映射](../README.zh.md) — 同级包和子系统页面。

<a id="model-experience"></a>
## 模型体验

### office_read

#### 模型看到的内容

`office_read` 声明记录在[工具目录](../../../docs/tool-catalog.zh.md#deepseek-aidsh-tool-office-wps)中。成功结果以 `Read <format> document: <path>` 开头，其中 `<format>` 为 `Word`、`Excel` 或 `PowerPoint`，随后是提取的文本：按文档顺序排列的 Word 段落和制表符分隔的表格行，附带带 `[Section <n> / default|first page|even pages]` 标签的 `--- Headers ---` 和 `--- Footers ---` 块；以 `=== Sheet: <name> ===` 开头并以制表符分隔行的 Excel 工作表（受上限约束时带 `(showing RxC of RxC)` 后缀）；或以 `=== Slide <n> ===` 开头的 PowerPoint 幻灯片。空文档显示 `(No text content.)`，受上限约束的提取以 `[Content truncated at a configured extraction limit.]` 结尾。失败消息读作 `cannot read "<path>": <reason>`，schema 无法表达的参数规则读作 `invalid arguments: <violations>`。

#### Token 影响

插件加载期间提供一个固定的 `office_read` 工具 schema。每个结果添加结果头、提取文本和可选提示，完整渲染结果不超过 `maxOutputBytes` 个 UTF-8 字节；电子表格提取还受 `maxSheetRows` 和 `maxSheetColumns` 约束。

#### KV Cache 影响

工具声明在插件加载时固定，因此挂载或重载插件会改变请求前缀，普通操作期间的调用只会把结果追加到对话历史。工具结果不会重写系统提示词或更早的历史。

## 已知限制与延期工作

<a id="known-limitations-and-deferred-work"></a>

- **需要 Linux 版 WPS Office 桌面环境** — `pywpsrpc` 绑定 Linux 版 WPS Office RPC 接口，WPS 组件需要已安装的 WPS Office 和可用的桌面会话；Windows、macOS 和无头主机报告 `OFFICE_WPS_UNAVAILABLE`。默认 `useXvfb: true` 需要 `xvfb-run`（`xvfb`）；设置 `useXvfb: false` 可使用现有 `DISPLAY`。插件每次调用都会检查可用性，不会安装任何依赖。
- **在 Host 上执行且不受 shell 沙箱约束** — Python/WPS helper 通过 `ctx.subprocess` 在 Host 上运行，WPS 以 Host 用户权限解析临时文档副本；shell 沙箱和审批策略无法约束它。subprocess provider 和 helper 文件必须与 `pywpsrpc` 位于同一主机。
- **仅文本提取** — Word 提取返回正文段落、顶层表格和各节页眉页脚，忽略脚注、批注、文本框、形状和嵌套表格结构；合并单元格的从属格留空。Excel 提取在行列上限内返回已用区域的单元格值，忽略格式、图表和公式文本；PowerPoint 提取返回幻灯片形状的文本框，忽略表格、组合子形状和备注。
- **没有续读或选择参数** — 超出配置上限的结果会直接截断，没有偏移、工作表、页面或区域选择参数，因此模型无法通过该工具请求文档的剩余部分。
- **WPS 自动化未排队** — 工具在同一工具调用组内标记为独占，但不同 Session 或 Agent 仍可并发启动 WPS 自动化，可能与正在运行的 WPS Office 实例或彼此争用。
- **不支持加密文档** — 加密或损坏的文档会以 `OFFICE_WPS_INVALID_DOCUMENT` 失败，或等待直到 `timeoutMs`。

<a id="dev-note"></a>
### 开发备注

<details>
<summary>维护者工作上下文 — 点击展开</summary>

无。

</details>
