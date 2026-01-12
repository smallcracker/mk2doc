# mk2doc

Markdown 剪贴板 → Pandoc(DOCX/OMML) → 插入 Word 光标处 (快捷键触发)

## 功能特性

- **一键转换**: 复制 Markdown 文本到剪贴板，按快捷键自动转换为 Word 文档
- **精准插入**: 插入到当前 Word 文档的光标位置
- **公式支持**: LaTeX 公式自动转换为可编辑的 Word 公式 (OMML)
- **智能预处理**: 自动处理 LaTeX 定界符 `\[...\]` → `$...$` 和 `\(...\)` → `$...$`
- **多实例支持**: 自动识别前台 Word 文档，支持多个 Word 进程同时运行
- **完整调试**: 30+ 调试需求实现，包含性能监控、诊断工具、崩溃恢复

## 安装

### 前置要求

- **操作系统**: Windows 11
- **Python**: 3.12+ (当前使用 3.14.2)
- **Microsoft Word**: 桌面版 (Microsoft 365 / 2019 / 2021)
- **Pandoc**: 需要安装并添加到 PATH

### 安装 Pandoc

1. 访问 [https://pandoc.org/installing.html](https://pandoc.org/installing.html)
2. 下载 Windows 安装包
3. 安装后重启终端验证：`pandoc --version`

### 安装 mk2doc

```bash
# 使用 uv (推荐)
uv sync

# 或使用 pip
pip install -e .
```

## 使用

### 基本使用

1. 启动程序：
```bash
uv run python -m mk2doc
```

2. 打开 Word 文档，将光标放到目标位置

3. 复制 Markdown 文本到剪贴板

4. 按快捷键 `Ctrl+Alt+V`

5. 等待转换完成，内容自动插入到 Word

### 快捷键

| 快捷键       | 说明         |
| ------------ | ------------ |
| `Ctrl+Alt+V` | 执行转换插入 |

可在 `config.json` 中自定义快捷键。

### 退出

关闭命令行窗口。

## 技术细节

### LaTeX 公式预处理

程序自动处理 LaTeX 公式定界符，确保与 Pandoc 兼容：

| LaTeX 格式 | Pandoc 格式 | 说明                     |
| ---------- | ----------- | ------------------------ |
| `\[公式\]` | `$$公式$$`  | 行间公式（display math） |
| `\(公式\)` | `$公式$`    | 行内公式（inline math）  |

**重要特性**：
- **自动单行化**: 多行 `\[...\]` 公式自动转换为单行，满足 Pandoc 对 display math 的格式要求
- **空白处理**: 公式内的换行和多余空格自动替换为单个空格
- **无损转换**: 仅修改定界符和空白，公式内容保持不变

**示例**：

输入 Markdown：
```markdown
\[
\mathcal{M}(\mathbf{q})
\begin{bmatrix}
\ddot{\mathbf{q}}_{1} \\
\ddot{\mathbf{q}}_{2}
\end{bmatrix}
= \mathbf{F}
\]
```

预处理后：
```markdown
$$ \mathcal{M}(\mathbf{q}) \begin{bmatrix} \ddot{\mathbf{q}}_{1} \\ \ddot{\mathbf{q}}_{2} \end{bmatrix} = \mathbf{F} $$
```

### 多实例 Word 检测

当系统中有多个 Word 进程运行时，程序使用智能匹配算法选择正确的文档：

**匹配策略**（按优先级排序）：
1. **窗口句柄匹配** (200分): Word 文档窗口句柄与前台窗口完全一致
2. **进程 ID 匹配** (100分): Word 文档所属进程与前台窗口进程相同
3. **窗口来源匹配** (80分): 通过窗口枚举获取的 Word 且句柄匹配
4. **标题精确匹配** (50分): 文档名出现在前台窗口标题中
5. **Caption 部分匹配** (30-20分): 文档 Caption 与前台窗口标题互相包含

**检测方法**：
- GetActiveObject (标准 COM)
- ROT 枚举 (Running Object Table)
- 窗口枚举 (EnumWindows + AccessibleObjectFromWindow)

**调试输出**：
```
找到 3 个 Word 实例候选项
  文档: Doc1.docx - 'Doc1.docx [兼容模式]' (PID=46108, 匹配分=200)
    -> 新的最佳匹配!
选择最佳匹配文档 (分数=200)
```

## 调试选项

### 调试系统总览

程序实现了完整的调试系统，包含 **30+ 调试需求 (DR-1~30)**：

| 类别 | 需求编号 | 功能 |
|------|---------|------|
| **日志系统** | DR-1~3 | 6级日志、多输出、结构化日志 |
| **调试模式** | DR-4~5 | 开关、上下文、性能监控 |
| **错误追踪** | DR-6~7 | 异常捕获、堆栈追踪 |
| **临时文件** | DR-8~9 | 调试保留、中间产物保留 |
| **剪贴板诊断** | DR-10~11 | 格式检测、内容预览 |
| **Pandoc 诊断** | DR-12~14 | 版本检查、执行追踪、参数调试 |
| **Word COM 诊断** | DR-15~17 | 连接检测、操作日志、状态快照 |
| **性能监控** | DR-18~19 | 指标记录、阈值警告 |
| **交互式调试** | DR-20~21 | 断点支持、诊断套件 |
| **崩溃恢复** | DR-22~23 | 异常处理、崩溃报告 |
| **开发者工具** | DR-24~25 | Mock 模式、测试框架 |
| **用户友好输出** | DR-26~27 | 错误本地化、彩色输出 |
| **日志分析** | DR-28~29 | 搜索工具、统计报告 |
| **调试配置** | DR-30 | 配置文件、命令行覆盖 |

### 日志系统 (DR-1~3)

**6 级日志**：

| 级别 | 用途 | 示例 |
|------|------|------|
| TRACE | 最详细的追踪 | `剪贴板打开成功, 格式=13` |
| DEBUG | 详细流程信息 | `找到 3 个 Word 实例候选项` |
| INFO | 关键操作 | `文件插入成功: xxx.docx` |
| WARNING | 潜在问题 | `未找到匹配文档，使用第一个可用实例` |
| ERROR | 操作失败 | `Pandoc 转换失败` |
| CRITICAL | 程序崩溃 | `未捕获异常` |

**多输出目标** (DR-2)：
- 控制台（彩色输出）
- 文件（自动轮转，最大 10MB）
- JSON 格式（可选）

**结构化日志** (DR-3)：
```json
{
  "timestamp": "2026-01-12 23:45:26.123",
  "level": "INFO",
  "module": "word",
  "message": "已连接 Word",
  "context": {
    "version": "16.0",
    "document": "Doc1.docx"
  }
}
```

### 诊断模式 (DR-21)

检查所有依赖是否正确安装：

```bash
uv run python -m mk2doc --diagnose
```

**输出示例**：
```
============================================================
                      诊断报告
============================================================

[PYTHON]
  version: 3.14.2
  executable: C:\Python314\python.exe
  platform: win32

[DEPENDENCIES]
  pywin32: installed

[PANDOC]
  executable: pandoc
  in_path: true
  path: C:\Program Files\Pandoc\pandoc.exe
  version: pandoc 3.1.11
  usable: true

[WORD]
  installed: true
  running: true
  version: 16.0
  document_count: 2

[CLIPBOARD]
  formats: [49171, 13, 1, ...]
  has_text: true
  text_length: 15234
  text_preview: "以下补充文本面向技术报告..."

[ENVIRONMENT]
  PATH: "C:\Program Files\Pandoc;..."
  MK2DOC_DEBUG: null

============================================================
```

### 剪贴板测试 (DR-10~11)

查看当前剪贴板内容和格式诊断：

```bash
uv run python -m mk2doc --test-clipboard
```

**输出示例**：
```
[剪贴板诊断]
  格式数量: 7
  可用格式: [CF_UNICODETEXT, HTML Format, ...]
  包含文本: 是
  文本长度: 15234 字符
  内容预览: "以下补充文本面向技术报告第 **3.1 系统建模..."
```

### Dry-run 模式

只检查环境不执行转换：

```bash
uv run python -m mk2doc --dry-run
```

### 调试模式

启用详细日志输出：

```bash
# 启用 DEBUG 级别
uv run python -m mk2doc --debug

# 启用 TRACE 级别（最详细）
uv run python -m mk2doc -vv

# 指定日志文件
uv run python -m mk2doc --debug --log-file my.log
```

### 临时文件调试 (DR-8~9)

**保留临时文件**：

方法 1 - 配置文件：
```json
{
  "debug": {
    "keepTempFiles": true,
    "tempFileDir": "C:\\debug\\mk2doc"
  }
}
```

方法 2 - 命令行：
```bash
uv run python -m mk2doc --debug --keep-temp-files
```

**临时文件位置**：
- 正常模式: `%TEMP%\mk2doc\mk2doc_YYYYMMDD_HHMMSS\`
- 调试模式: `%TEMP%\mk2doc_debug\mk2doc_YYYYMMDD_HHMMSS\`

**中间产物**：
- `clipboard_*.txt` - 剪贴板原始内容
- `preprocessed_*.md` - 预处理后的 Markdown
- `*.docx` - Pandoc 转换结果

### 性能监控 (DR-18~19)

自动追踪关键操作的耗时和资源使用：

```
[性能摘要] 总耗时 1234ms, 操作数 3, 峰值内存 85MB
```

**性能阈值警告**：
- Pandoc 耗时 > 5秒
- 单个操作耗时 > 10秒
- 内存使用 > 500MB

### 崩溃恢复 (DR-22~23)

崩溃报告自动保存到：`%USERPROFILE%\.mk2doc\crashes\crash_report_YYYYMMDD_HHMMSS.txt`

**报告内容**：
- 崩溃时间
- 异常类型和消息
- 完整堆栈追踪
- 系统信息 (Python 版本、平台)

### 环境变量

```bash
# 启用调试模式
set MK2DOC_DEBUG=1

# 设置日志级别
set MK2DOC_LOG_LEVEL=DEBUG

# 指定日志文件
set MK2DOC_LOG_FILE=debug.log
```

## 配置

编辑 `config.json` 文件：

```json
{
  "hotkey": {
    "modifiers": "ctrl+alt",
    "key": "V"
  },
  "pandoc": {
    "executable": "pandoc",
    "args": ["-f", "gfm", "--wrap=none"],
    "extraArgs": [],
    "timeout": 60
  },
  "debug": {
    "enabled": false,
    "level": "INFO",
    "logFile": "mk2doc_debug.log",
    "keepTempFiles": false,
    "performanceTracking": true
  }
}
```

### 配置说明

| 配置项                | 说明                        | 默认值             |
| --------------------- | --------------------------- | ------------------ |
| `hotkey.modifiers`    | 修饰符 (ctrl/alt/shift/win) | "ctrl+alt"         |
| `hotkey.key`          | 按键                        | "V"                |
| `pandoc.executable`   | Pandoc 路径                 | "pandoc"           |
| `pandoc.extraArgs`    | 额外参数                    | []                 |
| `debug.level`         | 日志级别                    | "INFO"             |
| `debug.logFile`       | 日志文件                    | "mk2doc_debug.log" |
| `debug.keepTempFiles` | 保留临时文件                | false              |

### 日志级别

- `CRITICAL`: 程序崩溃
- `ERROR`: 操作失败
- `WARNING`: 潜在问题
- `INFO`: 关键操作
- `DEBUG`: 详细流程
- `TRACE`: 最详细追踪

## 常见问题

### Pandoc not found

**错误**: `Pandoc 不可用: pandoc 未找到`

**解决**:
1. 安装 Pandoc: https://pandoc.org/installing.html
2. 重启终端
3. 运行 `pandoc --version` 验证

### No active Word document

**错误**: `未找到运行的 Word 实例`

**解决**:
1. 打开 Word
2. 打开或新建文档
3. 将光标放到目标位置

### 插入到错误的 Word 文档

**错误**: 有多个 Word 文档打开时，内容插入到了错误的文档

**原因**: 多个 Word 进程运行时，程序需要识别前台文档

**解决**:
1. 确保目标 Word 文档是前台活动窗口
2. 查看日志中的匹配分数：`选择最佳匹配文档 (分数=200)`
3. 如果匹配失败，尝试以下方法：
   - 点击目标 Word 窗口确保其在最前面
   - 关闭其他 Word 文档
   - 启用调试模式查看详细的匹配过程：`uv run python -m mk2doc -vv`

**调试输出示例**：
```
前台窗口: Doc1.docx - Word
找到 3 个 Word 实例候选项
  文档: Doc1.docx - 'Doc1.docx [兼容模式]' (PID=46108, 匹配分=200)
    -> 新的最佳匹配!
  文档: 文档3 - '文档3' (PID=38172, 匹配分=0)
选择最佳匹配文档 (分数=200)
```

### LaTeX 公式无法转换

**错误**: 公式显示为纯文本，未转换为 Word 公式

**可能原因 1**: 使用了 LaTeX 定界符 `\[...\]` 或 `\(...\)`

**解决**: 程序已自动处理，无需手动修改
- `\[...\]` 自动转换为 `$$...$$`
- `\(...\)` 自动转换为 `$...$`

**可能原因 2**: 多行公式格式不正确

**解决**: 程序已自动将多行公式转换为单行
```markdown
# 原始输入（多行）
\[
\mathcal{M}(\mathbf{q})
\begin{bmatrix}
\ddot{\mathbf{q}}_{1}
\end{bmatrix}
\]

# 自动转换为（单行）
$$ \mathcal{M}(\mathbf{q}) \begin{bmatrix} \ddot{\mathbf{q}}_{1} \end{bmatrix} $$
```

**如果仍有问题**：
1. 启用调试模式保留临时文件：`--debug --keep-temp-files`
2. 检查 `%TEMP%\mk2doc_debug\` 中的 `preprocessed_*.md` 文件
3. 手动测试 Pandoc 转换：
   ```bash
   pandoc -f gfm --wrap=none input.md -o output.docx
   ```

### 快捷键无响应

**可能原因**:
1. 快捷键与其他程序冲突
2. 程序未正常运行

**解决**:
1. 在 `config.json` 中修改快捷键
2. 检查命令行窗口是否有错误信息
3. 确认程序显示 "快捷键已注册: Ctrl+Alt+V"

### 转换失败

**错误**: `Pandoc 转换失败`

**解决**:
1. 启用调试模式查看详细错误：`--debug`
2. 检查剪贴板内容是否为有效 Markdown
3. 查看 `mk2doc_debug.log` 日志文件
4. 保留临时文件检查中间产物：`--keep-temp-files`

## 系统架构

### 工作流程

```
┌─────────────────────────────────────────────────────────────┐
│                      用户操作                               │
│  1. 复制 Markdown 文本到剪贴板                               │
│  2. 在 Word 中定位光标                                       │
│  3. 按快捷键 Ctrl+Alt+V                                     │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│                 快捷键触发 (hotkey.py)                      │
│  - Windows API: RegisterHotKey                              │
│  - 消息循环监听                                              │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│              剪贴板读取 (clipboard.py)                      │
│  - Win32 API: OpenClipboard/GetClipboardData               │
│  - 格式诊断: CF_UNICODETEXT                                 │
│  - 保存原始内容到临时文件                                    │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│            LaTeX 预处理 (pandoc.py)                         │
│  - 替换 \[...\] → $$...$$ (display math)                   │
│  - 替换 \(...\) → $...$ (inline math)                      │
│  - 多行公式自动单行化                                        │
│  - 保存预处理结果到临时文件                                  │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│           Pandoc 转换 (pandoc.py)                           │
│  - 命令: pandoc -f gfm --wrap=none input.md -o output.docx │
│  - 版本检查: pandoc --version                               │
│  - 执行追踪: 耗时、返回码、stderr                           │
│  - 参数调试: 记录完整命令行                                  │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│            Word 连接 (word.py)                              │
│  - 多实例检测:                                               │
│    * GetActiveObject (标准 COM)                             │
│    * ROT 枚举 (Running Object Table)                        │
│    * 窗口枚举 (EnumWindows)                                 │
│  - 智能匹配: PID、窗口句柄、标题评分                         │
│  - 状态快照: 版本、文档数、光标位置                          │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│            文档插入 (word.py)                               │
│  - COM 调用: Selection.InsertFile()                         │
│  - 操作日志: 方法、参数、耗时                                │
│  - 等待完成: 500ms 延迟确保异步操作完成                      │
└─────────────────────────────────────────────────────────────┘
                           │
                           ▼
┌─────────────────────────────────────────────────────────────┐
│              完成反馈                                       │
│  - 日志记录: 总耗时、性能摘要                                │
│  - 临时文件清理 (正常模式) 或保留 (调试模式)                 │
└─────────────────────────────────────────────────────────────┘
```

### 模块职责

| 模块 | 文件 | 职责 |
|------|------|------|
| **主入口** | `__main__.py` | 命令行解析、流程协调、异常处理 |
| **配置管理** | `config.py` | JSON 配置、环境变量、命令行覆盖 |
| **日志系统** | `logger.py` | 6级日志、彩色输出、文件轮转 |
| **调试工具** | `debug.py` | 性能监控、诊断套件、崩溃恢复 |
| **剪贴板** | `clipboard.py` | Win32 API、格式检测、内容读取 |
| **Pandoc** | `pandoc.py` | 版本检查、LaTeX 预处理、转换调用 |
| **Word** | `word.py` | COM 连接、多实例检测、文档插入 |
| **临时文件** | `tempfiles.py` | 目录管理、调试保留、自动清理 |
| **快捷键** | `hotkey.py` | Windows API、消息循环、回调 |

### 性能指标

典型操作的耗时参考（基于性能监控数据）：

| 操作 | 平均耗时 | 说明 |
|------|---------|------|
| 剪贴板读取 | ~10ms | Win32 API 调用 |
| LaTeX 预处理 | ~50ms | 正则替换，取决于文本长度 |
| Pandoc 转换 | ~500ms | 主要耗时，取决于公式数量 |
| Word 连接 | ~100ms | COM 对象获取 |
| 文档插入 | ~200ms | InsertFile + 等待 |
| **总计** | **~860ms** | 从快捷键到插入完成 |

## 项目结构

```
mk2doc/
├── mk2doc/
│   ├── __main__.py      # 主入口
│   ├── config.py        # 配置管理
│   ├── logger.py        # 日志系统
│   ├── debug.py         # 调试工具
│   ├── clipboard.py     # 剪贴板
│   ├── pandoc.py        # Pandoc
│   ├── word.py          # Word COM
│   ├── tempfiles.py     # 临时文件
│   └── hotkey.py        # 快捷键
├── config.json          # 配置文件
├── README.md
└── pyproject.toml
```

## 开发

### 运行测试

```bash
# 运行诊断
uv run python -m mk2doc --diagnose

# 测试剪贴板
uv run python -m mk2doc --test-clipboard

# Dry-run
uv run python -m mk2doc --dry-run
```

### 调试模式

```bash
# 启用调试模式（保留临时文件）
uv run python -m mk2doc --debug

# 临时文件保存在 %TEMP%\mk2doc_debug\
```

## 更新日志

### v0.1.0 (2026-01-12)

**初始版本**

**核心功能**:
- ✅ 快捷键触发 (Ctrl+Alt+V)
- ✅ 剪贴板 Markdown 读取
- ✅ Pandoc 转换为 DOCX
- ✅ Word 文档插入

**LaTeX 公式支持**:
- ✅ 自动转换 `\[...\]` → `$$...$$`
- ✅ 自动转换 `\(...\)` → `$...$`
- ✅ 多行公式自动单行化
- ✅ OMML 可编辑公式输出

**多实例 Word 支持**:
- ✅ GetActiveObject 连接
- ✅ ROT 枚举
- ✅ 窗口枚举 (EnumWindows)
- ✅ 智能匹配算法 (PID、窗口句柄、标题评分)

**调试系统**:
- ✅ 30+ 调试需求实现
- ✅ 6级日志 (CRITICAL/ERROR/WARNING/INFO/DEBUG/TRACE)
- ✅ 性能监控和阈值警告
- ✅ 完整诊断套件 (--diagnose)
- ✅ 剪贴板测试 (--test-clipboard)
- ✅ 临时文件保留 (--keep-temp-files)
- ✅ 崩溃恢复和报告

**已知问题**:
- 多个 Word 进程时，偶尔需要手动激活目标窗口
- 复杂嵌套公式可能需要手动调整格式

## 贡献

欢迎提交 Issue 和 Pull Request！

## 许可

MIT License
