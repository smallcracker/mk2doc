# MVP 产品文档（Win11）：Markdown 剪贴板 → Pandoc(DOCX/OMML) → 插入当前 Word 光标处（快捷键触发，Python 实现）

## 1. 目标（Goal）
做一个 Windows 11 下的常驻后台快捷键程序，实现你想要的最短流程：

1) 复制 Markdown 到剪贴板
2) 切到 Word，把光标放到目标位置
3) 按一个快捷键（例如 `Ctrl+Alt+V`）
→ 程序自动将剪贴板 Markdown 转成 **Word docx（含 OMML 原生可编辑公式）**
→ 自动插入到当前 Word 文档的光标处
→ 保留 Word 原生结构（标题/列表/表格）并且公式可双击编辑

## 2. 核心假设与范围（Scope）
### 必须支持（MVP）
- 平台：Windows 11
- Word：已安装桌面版（Microsoft 365 / 2019/2021），并已打开至少一个文档
- 输入：剪贴板内为 Markdown 纯文本
- 输出：插入到 **当前活动 Word 文档** 的当前选择/光标位置
- 数学公式：`$...$`、`$$...$$` 转为 **OMML 原生公式**（pandoc 默认路径）
- 触发方式：全局快捷键（后台监听），不依赖 AutoHotkey

### 暂不做（MVP 不保证）
- Mermaid/PlantUML 渲染
- 复杂 LaTeX 宏包/自定义 `\newcommand` 的完整兼容
- 粘贴时“完全匹配公司模板”的复杂样式映射（后续可加 `reference.docx`）
- 图片（Markdown 图片链接）保证可用：MVP 可先支持本地路径/HTTP 但不做复杂的下载与嵌入策略

## 3. 用户体验（UX）
### 快捷键
- 默认：`Ctrl+Alt+V`（可配置）
- 行为：按下后立即执行一次转换 + 插入

### 成功反馈
- 方式：托盘提示 / Windows 通知（MVP 可先用简易气泡或 toast）
- 文案示例：`Inserted: 1.2s` / `Pandoc failed: ...`

### 失败反馈（必须清晰）
- Word 未运行或无活动文档
- 剪贴板为空或不是文本
- pandoc 未安装/不可执行
- pandoc 转换失败（返回码非 0）
- 插入失败（COM 调用异常）

## 4. 技术方案概述（Architecture）
### 4.1 数据流
Clipboard(Markdown text)
→ Python 监听快捷键触发
→ 写临时 .md（或 stdin，但 docx 输出更稳用文件）
→ 调用 pandoc 生成 .docx（包含 OMML）
→ 通过 Word COM 自动化：在 Selection 处 InsertFile(docx)
→ 清理临时文件 → 通知结果

### 4.2 核心组件
- **快捷键监听**：`RegisterHotKey`（Windows API）优先
  - 避免高层库的全局 hook 不稳定/权限问题
- **剪贴板读取**：Win32 clipboard 或 `pyperclip`（MVP 可用库，正式版建议 Win32 原生以提速和减少依赖）
- **Pandoc 调用**：`subprocess.run([...], check=False)`
  - 固定参数：`-f gfm --wrap=none -o out.docx in.md`
  - 可选：`--reference-doc=...`（后续增强）
- **Word 插入**：`win32com.client`（pywin32）
  - 优先连接活动实例：`GetActiveObject("Word.Application")`
  - 使用：`word.Selection.Range.InsertFile(docx_path)`
- **临时文件管理**：使用 `tempfile.TemporaryDirectory()`（自动清理，完全无残留）

## 5. 关键设计决策（为什么这样做）
1) **选择 docx 插入而非 HTML 粘贴**：
   HTML 无法可靠得到 OMML；docx 是 pandoc → Word 原生公式的最稳通道。

2) **InsertFile 而非模拟 Ctrl+V**：
   - 不依赖前台窗口焦点/输入法/时序
   - 更稳定、速度更快、失败更可控

3) **使用 RegisterHotKey 而非键盘 hook**：
   - 系统级、低开销
   - 避免 hook 与杀软/权限冲突

## 6. 功能需求（Functional Requirements）
### FR-1 全局快捷键触发
- 程序启动后常驻
- 在任意应用内按快捷键触发一次转换插入
- 快捷键可配置（配置文件或命令行参数，MVP 可先写死）

### FR-2 读取剪贴板 Markdown
- 读取 Unicode 文本
- 如果剪贴板不含文本：提示错误并退出本次流程

### FR-3 Pandoc 转 docx
- 若 pandoc 不存在：提示安装指引
- 若转换失败：展示 stderr（可截断避免过长）

### FR-4 插入到 Word 光标处
- 如果 Word 未运行或无文档：提示并退出
- 插入成功后保留用户当前光标位置在插入内容之后（Word 默认行为）

### FR-5 清理临时文件
- 无论成功失败都清理 temp
- 不在用户目录产生残留

## 7. 非功能需求（Non-Functional Requirements）
- 性能：对 1~2 页 Markdown，端到端 < 1s~2s（取决于 pandoc）
- 稳定性：失败不破坏剪贴板、不改变 Word 文档原有内容（除非已插入）
- 安全：不联网；不上传剪贴板文本
- 可部署：优先支持 `pip install` + 直接运行；后续可做成单文件 exe（PyInstaller）

## 8. 外部依赖与安装要求（Dependencies）
- Windows 11
- Microsoft Word 桌面版
- Pandoc（加入 PATH）
- Python 3.11+（推荐）
- Python 包：
  - `pywin32`（Word COM）
  - （可选）`pyperclip`（剪贴板，MVP 可以用；正式版建议去掉）

## 9. MVP 交付物（Deliverables）
1) `md2word_hotkey.py`：主程序（常驻监听）
2) `config.json`（可选，MVP 可无）
3) `README.md`：安装/运行/常见问题
4) 最小日志输出（stdout 或文件），便于排错

## 10. 错误处理与提示（MVP 标准）
- 错误提示优先级：用户可理解 > 开发可调试
- 典型错误文案：
  - `Pandoc not found. Install pandoc and add to PATH.`
  - `No active Word document.`
  - `Clipboard has no text.`

## 11. 测试用例（Acceptance Tests）
1) **基本插入**：复制含标题/列表的 Markdown → 热键 → Word 插入正确结构
2) **公式**：复制
   - `这是行内公式 $E=mc^2$`
   - `$$\int_0^1 x^2 dx$$`
   插入后公式为可编辑 Word 公式对象
3) **无 Word**：关闭 Word → 热键 → 给出提示，不崩溃
4) **pandoc 缺失**：临时改 PATH → 热键 → 提示安装
5) **大文本**：2~5 页 Markdown → 热键 → 仍可完成且不明显卡死（MVP 可同步执行，后续可线程化）

## 12. 调试需求（Debugging Requirements）

### 12.1 日志系统（Logging System）
#### DR-1 多级别日志
- **CRITICAL**：程序崩溃、无法恢复的错误
- **ERROR**：操作失败但程序可继续（如 Word 连接失败）
- **WARNING**：潜在问题（如 pandoc 版本过低）
- **INFO**：关键操作节点（如快捷键触发、转换成功）
- **DEBUG**：详细执行流程（如函数调用、参数值）
- **TRACE**：最详细追踪（如每个变量值、循环迭代）

#### DR-2 日志输出目标
- **控制台输出**（stdout/stderr）：实时查看
- **日志文件**：`mk2doc_debug.log`（可配置路径）
- **滚动日志**：单文件最大 10MB，保留 5 个历史文件
- **结构化日志**：支持 JSON 格式输出（便于工具解析）

#### DR-3 日志内容规范
每条日志必须包含：
- 时间戳（精确到毫秒）
- 日志级别
- 模块/函数名
- 线程 ID（如果使用多线程）
- 日志消息
- 上下文数据（如异常堆栈、变量值）

### 12.2 调试模式（Debug Mode）
#### DR-4 调试开关
- **命令行参数**：`--debug`、`-v`、`--verbose`
- **环境变量**：`MK2DOC_DEBUG=1`
- **配置文件**：`debug.enabled=true`
- **运行时切换**：通过托盘菜单或信号触发

#### DR-5 调试模式行为
- 显示所有 DEBUG 和 TRACE 级别日志
- 保留所有临时文件（不自动删除）
- 输出 pandoc 完整命令行和参数
- 显示 Word COM 调用的详细过程
- 记录性能数据（每步耗时）

### 12.3 错误追踪与诊断（Error Tracking）
#### DR-6 异常捕获与记录
- 捕获所有未处理异常
- 记录完整异常堆栈（traceback）
- 记录异常时的程序状态（剪贴板内容、Word 状态）
- 生成崩溃转储文件（可选）

#### DR-7 错误上下文信息
每个错误必须记录：
- 触发场景（用户操作、系统状态）
- 输入数据（剪贴板内容前 1000 字符）
- 外部依赖版本（pandoc 版本、Word 版本）
- 系统环境（Python 版本、Windows 版本）
- 最近的操作历史（最近 10 条日志）

### 12.4 临时文件管理（Temporary Files）
#### DR-8 临时文件保留策略
- **正常模式**：自动删除（使用 `tempfile.TemporaryDirectory`）
- **调试模式**：保留到固定目录（`%TEMP%\mk2doc_debug\%TIMESTAMP%\`）
- **目录命名**：`mk2doc_YYYYMMDD_HHMMSS_`
- **文件清单**：在日志中列出所有临时文件路径

#### DR-9 中间产物保留
保留以下文件用于诊断：
- 输入的 Markdown 原始文件（`input.md`）
- pandoc 输出的 docx 文件（`output.docx`）
- pandoc 的 stdout 和 stderr（`pandoc_stdout.log`、`pandoc_stderr.log`）
- Word 操作日志（`word_ops.log`）

### 12.5 剪贴板诊断（Clipboard Diagnostics）
#### DR-10 剪贴板内容检查
- 记录剪贴板内容长度和编码
- 检测剪贴板格式（text、html、rtf 等）
- 显示前 N 个字符（可配置，默认 200 字符）
- 检测是否包含非 UTF-8 字符
- 记录剪贴板读取耗时

#### DR-11 剪贴板测试功能
- **测试命令**：`--test-clipboard` 只读取并显示剪贴板内容
- **模拟剪贴板**：`--mock-clipboard="test content"` 使用测试数据
- **剪贴板监控**：持续记录剪贴板变化（调试模式）

### 12.6 Pandoc 诊断（Pandoc Diagnostics）
#### DR-12 Pandoc 版本检查
- 启动时检测 pandoc 是否存在
- 记录 pandoc 版本号（`pandoc --version`）
- 检查最低版本要求（如 2.19+）
- 检测支持的输出格式

#### DR-13 Pandoc 执行追踪
记录每次 pandoc 调用：
- 完整命令行（含所有参数）
- 工作目录
- 环境变量（PATH 等）
- 执行时间（开始/结束/耗时）
- 返回码
- stdout 内容（如果失败）
- stderr 内容（始终记录）

#### DR-14 Pandoc 参数调试
- **显示参数**：打印实际传递的参数列表
- **参数验证**：检查文件路径是否存在
- **参数转储**：`--dump-pandoc-args` 输出到文件
- **参数覆盖**：支持 `--pandoc-extra` 添加额外参数

### 12.7 Word COM 诊断（Word COM Diagnostics）
#### DR-15 Word 连接状态
- 检测 Word 是否运行
- 记录 Word 版本号
- 检测活动文档数量
- 记录当前文档名称
- 检测选择类型（光标/文本/图片等）

#### DR-16 Word 操作日志
记录所有 Word COM 调用：
- 调用的方法/属性
- 传入参数值
- 返回值
- 调用耗时
- 异常信息（如果有）

#### DR-17 Word 状态快照
- **光标位置**：段落号、字符位置
- **选择范围**：Start、End、长度
- **文档统计**：页数、字数、段落数
- **格式信息**：当前样式、字体

### 12.8 性能监控（Performance Monitoring）
#### DR-18 性能指标采集
记录每个关键操作的耗时：
- 剪贴板读取耗时
- 临时文件创建耗时
- pandoc 转换耗时
- Word COM 连接耗时
- Word 插入耗时
- 总耗时
- 内存使用（峰值）
- CPU 使用（平均/峰值）

#### DR-19 性能阈值警告
- pandoc 超过 5 秒：WARNING
- 总耗时超过 10 秒：WARNING
- 内存超过 500MB：WARNING
- 设置阈值配置：`perf.warning_threshold`

#### DR-21 诊断工具集
- `--diagnose`：运行完整诊断套件
  - 检测所有依赖
  - 测试剪贴板
  - 测试 pandoc
  - 测试 Word COM
  - 生成诊断报告（JSON/文本）
- `--test-mode`：使用测试数据运行完整流程

### 12.10 崩溃恢复（Crash Recovery）
#### DR-22 崩溃日志
- 崩溃时自动保存日志
- 生成崩溃报告文件（crash_report_YYYYMMDD_HHMMSS.txt）
- 包含系统信息、程序状态、最近日志
- 上传到指定位置（可选）

#### DR-23 状态恢复
- 保存最后一次成功配置
- 记录崩溃时的操作
- 支持从崩溃点恢复（如 Word 文档状态）

### 12.12 用户友好的调试输出（User-Friendly Debug Output）
#### DR-26 调试信息展示
- 使用颜色区分级别（终端支持时）
- 表格形式展示性能数据
- 树形结构展示调用栈
- 进度条显示长时间操作

#### DR-27 调试帮助信息
- `--debug-help`：显示所有调试选项
- 每个选项的说明和示例
- 常见调试场景指南

### 12.13 日志分析工具（Log Analysis）
#### DR-28 日志查询
- 支持按级别筛选
- 支持按时间范围筛选
- 支持按模块/关键词搜索
- 支持统计（错误数量、操作频率）

#### DR-29 可视化（可选）
- 性能时间线
- 错误分布图
- 调用关系图

### 12.14 调试配置（Debug Configuration）
#### DR-30 配置文件支持
```json
{
  "debug": {
    "enabled": false,
    "level": "INFO",
    "logFile": "mk2doc_debug.log",
    "consoleOutput": true,
    "keepTempFiles": false,
    "tempFileDir": "%TEMP%\\mk2doc_debug",
    "logPandocOutput": true,
    "logWordComCalls": true,
    "performanceTracking": true,
    "maxLogSize": "10MB",
    "maxLogFiles": 5,
    "colorOutput": true,
    "timestampFormat": "%Y-%m-%d %H:%M:%S.%f"
  }
}
```

## 13. 后续增强（Post-MVP）
- 托盘图标 + 菜单（改快捷键/退出/打开日志）
- reference.docx 模板化样式
- 支持自定义 LaTeX 宏（把宏头注入 pandoc 输入）
- 异步执行 + 防重入（按键连按只跑一次）
- 更优剪贴板处理（保留原剪贴板内容，插入后恢复）
- 图形化调试界面（查看日志、临时文件、性能数据）
- 远程日志收集和错误报告