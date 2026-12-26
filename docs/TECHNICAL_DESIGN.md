# PrismSheet 技术开发文档

> 本地 Excel 批处理工具（Windows）· PySide6 + pandas + openpyxl + xlrd
> 目标：替代 WPS 部分付费表格批处理能力，全部在本地完成，不上传任何数据。

---

## 目录

1. [项目目录结构与模块职责](#1-项目目录结构与模块职责)
2. [核心架构图](#2-核心架构图)
3. [双引擎设计：Pandas vs OpenPyXL](#3-双引擎设计pandas-vs-openpyxl)
4. [合并单元格与拆分列的口径](#4-合并单元格与拆分列的口径)
5. [PySide6 拖拽事件机制](#5-pyside6-拖拽事件机制)
6. [QThread 信号槽与生命周期](#6-qthread-信号槽与生命周期)
7. [异常兜底与"绝不覆盖源文件"](#7-异常兜底与绝不覆盖源文件)
8. [批量重命名的冲突判定](#8-批量重命名的冲突判定)
9. [界面主题](#9-界面主题)
10. [PyInstaller 打包为 onedir 目录版](#10-pyinstaller-打包为-onedir-目录版)
11. [运行与自测](#11-运行与自测)
12. [已知边界与后续演进](#12-已知边界与后续演进)

---

## 1. 项目目录结构与模块职责

```text
PrismSheet/
├── main.py                      # 程序入口：QApplication、主题、主窗口、全局异常钩子
├── version.py                   # APP_VERSION 统一提供界面、Qt 应用及 Windows EXE 文件和产品版本
├── build.ps1                    # 一键打包脚本（调用根目录 spec，支持冒烟测试）
├── PrismSheet.spec              # 可复现 PyInstaller 配置（隐式导入 / 排除模块 / 图标）
├── requirements.txt             # 运行时依赖（锁定版本）
├── requirements-dev.txt         # 开发/打包依赖（PyInstaller）
├── .venv/                       # 原生 venv 隔离环境（不入版本库）
├── assets/
│   ├── icon.ico                 # 嵌入 exe 的棱镜/表格图标（scripts/make_icon.py 生成）
│   └── PrismSheet.ico           # 旧版图标，保留但不参与新构建
├── core/                        # 纯业务逻辑层（不依赖 PySide6，可单测）
│   ├── __init__.py              # 对外导出 API
│   ├── common.py                # 异常体系 / 文件真实格式嗅探 / 路径清洗 / 文件收集 / 读取兼容层 / 原子写出 / Reporter
│   ├── formula_engine.py        # 纯 Python 安全 Excel 公式求值器（词法+AST，无 eval，防循环/外部引用）
│   ├── excel_guard.py           # 公式策略审查 / 加密 OLE 识别 / 非法输入清洗 / 智能表头探测 / 拆分预览
│   ├── style_utils.py           # openpyxl 样式保真拷贝（copy.copy 深拷贝）、合并区域迁移、被切断合并的补齐
│   ├── sheet_scan.py            # 轻量结构扫描：只读合并区域与非空行（供极速引擎使用）
│   ├── merger.py                # 模块一：多表合并（4 种组合 + 全部工作表合并 + 公式策略）
│   ├── clean_rules.py           # 空白处理、金额和日期识别、按列规则
│   ├── cleaner.py               # 整理扫描、文件快照、空行列处理与另存
│   ├── comparer.py              # 两表匹配、异常键隔离与报告生成
│   ├── splitter.py              # 模块二：按列值分组或整表导出，共用暂存与命名保护
│   └── renamer.py               # 模块三：批量重命名（预览计划 + 大小写 + 冲突判定 + 两阶段执行 + 安全撤销）
├── workers/                     # 异步线程层（QThread + Signal）
│   ├── signals.py               # WorkerSignals：log / progress / succeeded / failed / cancelled
│   ├── base.py                  # BaseWorker 模板：Reporter → Signal、异常翻译、协作式取消、终止信号保证
│   ├── merge_worker.py          # MergeWorker + MergeHeaderDetectWorker
│   ├── split_worker.py          # SplitWorker + SheetScanWorker + ColumnScanWorker + HeaderDetectWorker + SplitPreviewWorker
│   ├── clean_worker.py          # CleanScanWorker + CommonSheetsWorker + CleanWorker
│   ├── compare_worker.py        # HeaderWorker + CompareWorker
│   ├── rename_worker.py         # RenamePreviewWorker + RenameExecuteWorker
│   └── runner.py                # TaskRunner：调度、忙碌态、结果回调、接力启动、线程安全销毁
├── ui/                          # 界面层（只收集参数 + 展示结果）
│   ├── motion.py                # Material 3 动效（涟漪按钮 / 分段胶囊滑动导航 / 无阴影裁切切页 / 海拔动效 / 流光进度条 / 状态呼吸灯）
│   ├── theme.py                 # 语义设计令牌 + M3 浅色/深色 Bento QSS + MaterialStyle 选择控件/箭头 + 资源路径
│   ├── settings.py              # QSettings 用户偏好与最近输入目录
│   ├── drop_list.py             # DropListWidget / SingleFilePicker + 拖拽高亮 + Ctrl+V 剪贴板路径提取
│   ├── catalog.py               # 页面注册清单、固定快捷键与配置检查
│   ├── page.py                  # 工作区页面基类、卡片容器与扫描任务管理
│   ├── widgets.py               # BentoCard / BentoGrid / 响应式滚动区 + 文件输入（排序/移序/过滤）与可折叠导出日志组件
│   ├── merge_tab.py             # 模块一页面（含自动识别表头、全部 Sheet 合并、快捷命名筹码、公式校验）
│   ├── split_tab.py             # 模块二页面（含 Sheet/列联动、模糊搜索列、自动识别表头、实时分组预览）
│   ├── clean_tab.py             # 数据整理页及按列预览窗口
│   ├── compare_tab.py           # 两表比对页面
│   ├── rename_tab.py            # 模块三页面（预览表 + 冲突拦截 + 快捷筹码/大小写/实时预览 + 执行后刷新与撤销）
│   └── main_window.py           # WorkspaceTabs + 底部可折叠日志 + 全局快捷键与忙碌态 + 关闭前等待线程
├── scripts/
│   ├── make_sample_data.py      # 生成演示用 Excel 样本
│   └── make_icon.py             # 生成多尺寸 .ico（纯 Qt，不需要 Pillow）
├── tests/
│   ├── test_core.py             # core 层自动化测试（27 个用例 / 264 项断言，自包含造数）
│   ├── test_edge_cases.py       # 极端脏数据回归（6 个用例，含双引擎子场景）
│   ├── test_final_audit.py      # 独立终审边界回归（10 个用例，含双引擎子场景）
│   ├── test_formula_and_validation.py  # 公式求值/拦截、非法输入清洗、全部工作表合并与安全撤销回归（10 个用例）
│   ├── test_cleaner.py          # 数据整理规则与工作簿回读（18 个用例）
│   ├── test_compare.py          # 比对报告、数据类型、异常与取消测试
│   ├── test_worksheet_split.py  # 整表选择、输出保护、公式与取消
│   ├── test_regressions.py      # V1.4.1 跨模块回归（18 个用例）
│   └── test_ui_smoke.py         # UI 冒烟测试（470 项断言，含 Bento 重排、遮挡、M3 动效、Material 控件与完整业务流程）
├── build/                       # PyInstaller 分析缓存与中间文件（自动生成）
├── dist/                        # onedir 打包产物目录（PrismSheet/PrismSheet.exe 及运行依赖）
└── docs/
    └── TECHNICAL_DESIGN.md      # 本文档
```

### 分层铁律

| 层 | 允许依赖 | 禁止 |
| --- | --- | --- |
| `core/` | pandas / openpyxl / xlrd / 标准库 | **禁止 import PySide6**，禁止操作控件 |
| `workers/` | `core/` + PySide6 核心模块 | 禁止 import `ui/`，禁止在子线程碰 QWidget |
| `ui/` | `core/`（仅类型与常量）+ `workers/` | 禁止在主线程做耗时 IO |

`core/` 不依赖 GUI 的直接收益：`tests/test_core.py` 可以在无显示环境下跑完整业务回归。

---

## 2. 核心架构图

### 2.1 分层与数据流

```mermaid
flowchart TB
    subgraph UI["ui/ 界面层（主线程）"]
        MW["MainWindow<br/>关闭前等待全部线程退出"]
        MT["MergeTab<br/>多表合并"]
        ST["SplitTab<br/>表格拆分"]
        CL["CleanTab<br/>数据整理"]
        CT["CompareTab<br/>两表比对"]
        RT["RenameTab<br/>批量重命名"]
        TH["theme.py<br/>语义令牌 / MaterialStyle / 双主题 QSS"]
        BG["BentoCard + BentoGrid<br/>显式坐标 / 双栏与单列重排"]
        LP["LogPanel<br/>状态 + 进度条 + 只读日志（等宽字体）"]
        MW --> BG --> MT & ST & RT & CT & CL
        TH -.-> BG
        MT & ST & RT & CT & CL --> LP
    end

    subgraph W["workers/ 线程层"]
        RUN["TaskRunner<br/>主任务：驱动进度条与忙碌态"]
        SCAN["TaskRunner<br/>扫描任务：不碰进度条"]
        BW["BaseWorker(QThread)<br/>终止信号三选一、必发其一"]
        SIG["WorkerSignals<br/>log progress succeeded failed cancelled"]
        RUN --> BW --> SIG
        SCAN --> BW
    end

    subgraph C["core/ 业务层（无 GUI 依赖）"]
        CM["common.py<br/>异常 / 格式嗅探 / 命名清洗 / 原子写出"]
        SU["style_utils.py<br/>样式深拷贝 / 合并区域"]
        SS["sheet_scan.py<br/>轻量结构扫描"]
        MG["merger.py"]
        SP["splitter.py"]
        RN["renamer.py"]
        CR["cleaner.py + clean_rules.py"]
        CP["comparer.py"]
        CM --> MG & SP & RN & CP & CR
        SU --> MG & SP
        SS --> SP
    end

    MT & ST & RT & CT & CL -->|"构造参数对象"| RUN
    ST & CT & CL -->|"读 Sheet / 读列名"| SCAN
    BW -->|"调用业务函数"| MG & SP & RN & CP & CR
    SIG -->|"QueuedConnection"| LP
    SIG -->|"结果回调"| MT & ST & RT & CT & CL
```

#### 数据整理流程

`CleanScanWorker` 逐文件读入工作簿，扫描已存储单元格。默认从前 20 行中选靠前且非空列数达到最大值 80% 的候选行，跳过单格合并标题。首表为空时通过 `CommonSheetsWorker` 补充可选表名。文件列表或表头改变时取消旧任务，用代次校验拦截过期回调。

`Profile` 仅保留统计和一份样例，不缓存整本数据。每张表独立推断转换类型，唯一字段名跨文件复用手动规则，重复或空表头再加列号区分。预览和写出共用 `convert`。金额先检查分组和有效位，日期按年在前的明确形式解析。纯文本即使整理后以等号开头，也强制写为字符串。

`CleanWorker` 检查文件大小、修改时间和文件标识后重读。旧版 XLS 经 xlrd 读取缓存、合并区域、可见性和列宽，其他工作簿保留公式。工作簿内有坐标依赖时禁用行列移动，冻结窗格只在删除会影响冻结范围时触发保护。空行列在整理前判定，压缩时同步迁移合并范围及行列尺寸。该路径使用 openpyxl 的稀疏单元格集合，升级依赖时须复测。逐文件原子写出，已完成文件不回滚。

#### 两表比对流程

`CompareTab` 的原表和新表分别持有扫描代次与防抖定时器。切换文件、工作表或表头行会清空原有选择，过期结果不再回填。`CompareWorker` 接收不可变参数 `CompareOptions`，两侧 `TableSource` 分别携带表头快照。执行前检查列名，读取前后核对文件标识、大小及修改时间。

`core/comparer.py` 先审查公式，按源行号读取数据。组合键是带类型的元组，避免分隔符碰撞和布尔值与数值混淆。原表和新表各建一个索引，取重复键的并集隔离两侧记录。仅唯一匹配的行进入字段比对，按列名映射位置。空键单列，单侧列在概览提示。`fields=None` 表示全部非键同名字段，空元组仅检查增删与异常。

两侧记录及键索引驻留内存。六张报告表通过 `stream_workbook` 逐行写出，文本强制使用字符串类型。输出前检查 Excel 行列限制，先写同目录临时文件，提交时禁止覆盖同名文件。取消或出错清理临时文件。

表头预览和执行共用公式求值结果的读取规则。无缓存的日期、时间和时长公式按工作簿日期系统和单元格格式转换。比对时，公式返回的空字符串与 Excel 保存后读到的空值一致，纯文本中的空格仍然保留。

### 2.2 一次合并任务的时序

```mermaid
sequenceDiagram
    participant U as 用户
    participant T as MergeTab
    participant R as TaskRunner
    participant W as MergeWorker(QThread)
    participant C as core.merger

    U->>T: 拖入文件夹 / 点击「开始合并」
    T->>T: 收集参数 → MergeOptions
    T->>R: start(worker, on_success, on_failed)
    R->>R: busyChanged(True) → 各注册页 set_busy(True)
    R->>W: QThread.start()
    Note over W: 子线程开始
    W->>C: merge_files(options, reporter)
    loop 每个文件
        C->>W: reporter.info / reporter.step
        W-->>R: signals.log / signals.progress
        R-->>T: LogPanel.append / set_progress（主线程）
    end
    C->>C: 原子写出（临时文件 → 按覆盖策略提交）
    C-->>W: MergeResult
    W-->>R: signals.succeeded(result)
    R->>T: on_success(result)
    R->>R: _finalize()（幂等）→ busyChanged(False)
```

### 2.3 拆分模块的动态联动链路

```mermaid
flowchart LR
    A["拖入/选择文件"] -->|按列值| B["SheetScanWorker<br/>chain=True"]
    A -->|按工作表| W["WorksheetScanWorker"]
    W --> S["勾选工作表并显示数量"] --> F
    B --> C["填充 Sheet 下拉框"]
    C --> D["ColumnScanWorker<br/>chain=True"]
    D --> E["填充拆分依据列下拉框"]
    E --> F["点击开始拆分"]
    F --> G["SplitWorker（主任务调度器）"]
    G --> H["日志 + 结果弹窗"]

    I["切换 Sheet / 改表头行"] --> D
    J["令牌校验<br/>_sheet_scan_token / _column_scan_token"] -.-> C & E
```

整表模式使用 `MODE_WORKSHEETS`，与按列分组后写入一个工作簿的 `MODE_SHEETS` 分开。切换依据重新扫描，使旧请求失效并刷新网格。扫描使用只读 openpyxl 或按需加载的 xlrd，排除图表工作表，保留隐藏状态。界面将原始表名放入 `SplitOptions.selected_sheets`。核心层传入 `None` 时自动选择可见非空表，显式空列表、重复或已消失的表名会报错。

整表导出按选中顺序处理，逐表调用 `inspect_and_resolve_sheet`，通过缓存值和求值覆盖表写出静态结果。现代格式加载源工作簿，遍历已有单元格，按目标工作簿缓存样式，保留合并范围与常用视图。旧版格式仅复制数据。每个目标工作簿只有一张可见表。所有文件生成成功后才进入独立文件的统一发布流程。整表行数统计包含标题行，仅统计有值的行。

> 令牌机制：每次扫描自增 token，回调里比对，**过期的扫描结果与错误弹窗直接丢弃**，
> 避免用户快速切换文件时旧结果覆盖新结果、旧失败打断新文件；当前任务的失败仍正常提示。
> 两次扫描都用 `chain=True` 并行启动：上一份文件的扫描还没结束时，新文件的扫描不会被忙碌检查挡掉。

---

## 3. 双引擎设计：Pandas vs OpenPyXL

### 3.1 引擎能力对照

| 维度 | 极速模式（pandas） | 保真模式（openpyxl） |
| --- | --- | --- |
| 触发方式 | 不勾选「保留原表样式」 | 勾选「保留原表样式」 |
| 读取 | openpyxl 只读模式或 xlrd 逐行取值，构建 DataFrame | `load_workbook(data_only=True)` |
| 值 | ✅ | ✅ |
| 字体 / 底色 / 边框 / 对齐 | ❌ | ✅（`copy.copy` 深拷贝） |
| 数字格式 | ❌（按输出值类型写入） | ✅ |
| 列宽 / 行高 / 隐藏 | ❌ | ✅ |
| 合并单元格 | 仅用于识别分组（见第 4 节） | ✅（含跨行映射） |
| 冻结窗格 / 网格线 / 标签颜色 | ❌ | ✅ |
| 公式 | 缓存优先，缺失时本地求值 | 缓存优先，缺失时本地求值 |
| 速度 | 跳过样式复制，逐行写出 | 逐单元格拷贝，受样式复杂度影响 |
| 内存 | 读入 DataFrame，输出使用 write_only | 整表载入 Workbook 对象 |

### 3.2 文件真实格式嗅探（扩展名不可信）

WPS、网页导出经常把 xlsx 内容存成 `.xls`（或反过来）。只看扩展名会直接报
`BadZipFile` / `XLRDError`。`core.common.effective_kind()` 以**文件头魔数**为准：

| 文件头 | 判定 | 读取方式 |
| --- | --- | --- |
| `PK\x03\x04`（zip） | xlsx 家族 | openpyxl；若扩展名是 `.xls`，改用文件对象绕过库的扩展名检查 |
| `D0 CF 11 E0`（OLE） | 旧版 xls | xlrd |
| 都不是 | 按扩展名兜底 | 随后由读取器给出中文错误提示 |

结果按「路径 + 修改时间 + 大小」缓存，重复判断不产生额外 IO。

### 3.3 边界限制（务必知晓）

1. **`.xls` 不支持保真模式**。openpyxl 无法解析 BIFF 格式。
   合并时只要输入含 `.xls`，就自动降级为纯数据模式并输出日志
   `.xls 暂不支持原样式保留，将自动降级为纯数据模式或请先另存为 .xlsx`。
2. **`.xlsm` 宏会丢失**。输出统一为 `.xlsx`，VBA 工程不保留。
3. **公式本地安全求值与错误拦截**：`core/excel_guard.py` 先通过流式 XML 扫描识别工作表中的 `<f>` 与 `t="e"` 错误单元格（`.xls` 则检查 `XL_CELL_ERROR`）。
   - 优先使用 Excel 已保存的缓存值；对于缺少缓存的公式，调用 `core/formula_engine.py`（纯 Python 词法+递归下降 AST 求值，无 `eval`/`exec`，限制最大深度 64、最大步数 25000，支持常用数学/聚合/逻辑/文本/查找/日期函数及跨表引用）计算实际结果并注入读写流水线；
   - 遇到 `#DIV/0!` / `#REF!` / `#N/A` 等错误单元格、循环引用、外部工作簿链接或未知函数时，按策略执行：默认 `evaluate_or_block` 精确报告坐标并阻止执行（且在合并批处理中不被跳坏文件逻辑吞掉）；`evaluate_or_warn` 写详细告警后继续；`block_all` 严禁任意含公式的工作表。
4. **表格非法输入与文本注入防护**：
   - `read_dataframe()` 先读取原始单元格，再用 `dtype=object` 构建 DataFrame，保留 `"NA"`、`"NULL"`、`"None"` 等文本，并区分布尔值和数字 0/1。比对和极速模式复用 `iter_table_rows()`，工作表索引均排除独立图表页。
   - 写出阶段（`stream_frames()` 与 `style_utils.copy_cell()`）统一通过 `sanitize_cell_value()` 剥离 XML 1.0 非法控制字符、将 `inf` 清空并安全截断超过 32,767 字符的文本，防止触发 `IllegalCharacterError`；同时对以 `=` 开头的纯文本强制设置 `cell.data_type = "s"`，杜绝普通文本（如 `=待核对`）或潜在公式注入串被转成可执行公式；
   - `is_encrypted_ole()` 识别包含 `EncryptedPackage` / `EncryptionInfo` 流的加密 Office 文档（含加密 `.xlsx`），给出中文解密提示而非误报为损坏文件。
5. **条件格式 / 数据验证 / 图表 / 图片 / 批注 / 超链接不保留**。保真模式只覆盖
   字体、底色、边框、对齐、数字格式、列宽、行高、合并单元格、冻结窗格、网格线。
6. **极速模式保留原始文本，数值列谨慎还原**。读取使用 `dtype=object`，避免 pandas
   把文本 `001234` 或 18 位编号推断成科学计数法；`downcast_integral_floats()` 只对
   确定全为有限数值且均为整数且不溢出 64 位整数范围的列还原可空整数 `Int64`，避免写出 `1001.0`。
   编号仍应先在 Excel/WPS 中存为文本；数值单元格超过约 15 位有效数字的既有精度损失无法恢复。
7. **模式 A 的列对齐规则**。两种模式以规范化的表头名取并集，按首次出现顺序扩展。缺列留空，无共同列时也不会回退到位置匹配。
   来源列紧随首个有效表的列，后续新增列位于其右侧。保真模式从首次提供新列的表复制表头样式与列宽。
   表头重名时会生成全局唯一的列名（`名称`、`名称_2`……且不会与已有的 `名称_2` 撞车）。
   新增“来源文件名”列若与现有列重名，会明确停止任务，极速模式不覆盖原列，保真模式不生成重复表头。
8. **模式 B 的表头行设置不生效**：保真模式下整表原样复制（含各自标题区）。
9. **表头行号超出数据范围**：给出中文提示「表头行号 N 超出了工作表的数据范围」，而不是 pandas 的英文异常。
10. **空行**：数据区中间的整行空值会原样保留（拆分时归入 `未分类` 或用户自定义空值名），只有末尾的空行被裁掉。
11. **异常文件隔离**：批量合并时，空白或损坏 `.xlsx` 逐文件记录错误并跳过（`ExcelFormulaError` 公式拦截除外，直接终止）；有有效数据时，
    仅表头文件也跳过。全部无有效数据则报错并清理临时输出。拆分为单源任务，异常直接提示。
12. **加密工作簿**：不支持密码破解，需先在 Excel/WPS 中解除保护。

**性能与一致性**

- 极速单表合并先收集输入 DataFrame 和列并集，按输入顺序逐表消费并释放。输出使用 openpyxl 的 `write_only`，避免构建完整拼接表和输出单元格集合。多表合并与极速拆分共用同一写出器，每 512 行检查取消请求。拆分按需遍历分组。
- 拆分页的 `SplitCache` 只保留一张无公式异常且 DataFrame 深度估算不超过 64 MiB 的工作表。按路径、工作表、表头行、设备和文件标识、大小及时间戳验证快照。纵向合并范围按需读取并复用。重新读取时重建缓存，禁止公式策略不会复用含公式的宽松预览。
- 预览请求防抖，扫描器占用时延后最新请求，旧结果通过序号丢弃。保真拆分仍从源工作簿读取样式。多个独立文件在目标目录内暂存，生成完成后再逐个发布。发布过程中不响应中止，发布失败会记录已写出数量。
- 未缓存公式的 `ROUND` 使用 Decimal 和 ROUND_HALF_UP，覆盖正负中点、负位数及 1.005 等小数边界。公式扫描仅对公式和错误单元格解析坐标。

### 3.4 样式拷贝为什么必须 `copy.copy()`

openpyxl 的 `cell.font` 等属性返回的是 `StyleProxy`。
直接赋值（`dst.font = src.font`）会让两个单元格**共享同一个样式对象**，
后续修改会互相污染；跨工作簿赋值还可能触发 `StyleProxy` 校验失败。
因此 `core/style_utils.py` 统一：

```python
dst.font = copy.copy(src.font)
dst.fill = copy.copy(src.fill)
dst.border = copy.copy(src.border)
dst.alignment = copy.copy(src.alignment)
dst.protection = copy.copy(src.protection)
dst.number_format = copy.copy(src.number_format)
```

配套的四个"容易漏"的细节：

* `copy_column_widths()`：支持 `A:C` 区间型列定义，按 `dim.min/max` 展开；
* `last_non_empty_row()`：openpyxl 的 `max_row` 会被历史格式撑大，
  必须**从底向上回溯**找到真正有内容的最后一行；
  实现上遍历工作簿里真实存在的单元格（`ws._cells`），而不是从 `max_row` 逐格取值，
  避免为几十万行空行批量创建单元格对象；
* `copy_merged_ranges_mapped()`：拆分时源行号不连续，
  只有"所有行都在映射内、且映射后仍连续"的合并区域才会重建；
* 列映射后目标列必须仍然连续，否则放弃重建合并区域，
  避免合并范围把中间"别人的列"一起吞掉。

---

## 4. 合并单元格与拆分列的口径

中文台账里"分组列纵向合并"非常常见（例如「区域」列把同一个区的多行合成一个格子）。
pandas 会把合并区域里非左上角的单元格读成空值，若不处理，这些行会被错误归入 `未分类`。

| 场景 | 极速引擎 | 保真引擎 |
| --- | --- | --- |
| 拆分列是纵向合并 | 仅当该列存在空值时，用 `core.sheet_scan` 流式解析 worksheet XML 取得合并区域；与 DataFrame 行数严格对齐后才继承左上角的值，对不上则保持原样并告警 | 直接遍历 `ws.merged_cells.ranges`，合并区域覆盖的行继承左上角的键 |
| 同一分组内的合并区域 | 不保留合并，值已补齐 | 原样重建合并区域 |
| 被分组切断的其它列合并 | 不处理（该格为空） | 用左上角的值补齐被切断的行，信息不丢 |

`core.sheet_scan` 只解析 `<mergeCells>` 与"每行是否有值"两类结构信息，不加载样式与共享字符串，
开销远小于完整加载工作簿。`.xls` 输入则通过 xlrd 取得同类信息。

拆分列的值会经过 `normalize_key()` 规范化后再用作文件名 / Sheet 名：

* 空值、空白字符串、`NaN` → `未分类`；
* 日期 `2026-03-15`、时间 `2026-03-15 08-30-00`（冒号替换为 `-`）；
* 整数值的浮点 `1200.0` → `1200`，与保真引擎读到的整数一致；
* `\ / : * ? " < > |` 与控制字符替换为 `_`，命中 `CON` 等保留名时加前缀；
* 独立文件名除了限制单段长度，还会按输出目录长度进一步截断，并为自动追加的 ` (n)` 后缀预留空间，避免越过 Windows `MAX_PATH`。

---

## 5. PySide6 拖拽事件机制

### 5.1 三个必须实现的事件

```python
class DropListWidget(QListWidget):
    pathsDropped = Signal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)                        # ① 打开接收能力
        self.setDragDropMode(QAbstractItemView.DropOnly)  # 只接收外部拖入
        self.setDefaultDropAction(Qt.CopyAction)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():                   # ② 只收"文件/文件夹"
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):                      # ③ 拖动过程中持续放行
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self.pathsDropped.emit(paths)                    # 原始路径抛给业务层
```

### 5.2 关键设计点

* **只判断 `hasUrls()`**，不判断"是不是 Excel"——因为用户可能拖的是**文件夹**，
  过滤逻辑统一交给 `core.common.collect_files()`。
* **列表控件不做过滤**，只负责把原始路径抛出去；
  「仅筛选 Excel 文件」开关切换时按原始路径重新扫描（`FileListPanel._recollect()`）。
* `DropOnly` 模式避免列表内部拖动排序导致路径顺序被用户误改。
* `SingleFilePicker`（拆分页）复用同一套事件，拖入多个文件时取第一个，
  其余通过 `rejectedPaths` 信号提示用户。

### 5.3 `collect_files()` 的边界处理

| 输入情况 | 处理 |
| --- | --- |
| 文件夹 | 递归扫描（可关闭），逐项容错：某个子项无权限时跳过该项，不中断整体 |
| 混合文件类型 | 只保留 Excel（`.xlsx .xlsm .xls .xltx .xltm`），其余忽略并提示 |
| 重复拖入 | 以「绝对路径 + 大小写不敏感」去重，保持首次出现顺序 |
| 中文 / 空格路径 | 原样保留，正常处理 |
| `~$` 开头的 Office 锁文件、`.` 开头的隐藏文件、PrismSheet 临时文件 | 始终跳过 |
| 不存在的路径 | 忽略 |

交互细节：「移除选中」后被排除的文件，**再次显式拖入或选择时会重新加入**；
拖入的内容里没有可处理的文件时，日志明确提示原因。

---

## 6. QThread 信号槽与生命周期

### 6.1 线程模型

```text
主线程（GUI 事件循环）              子线程（QThread）
─────────────────────              ─────────────────
ui/* 全部控件                       BaseWorker.run()
TaskRunner（调度 + 回调）            core.* 业务函数
LogPanel.append / set_progress      Reporter.info / step
        ▲                                   │
        │  QueuedConnection（跨线程排队）    │
        └───────── WorkerSignals ───────────┘
```

### 6.2 信号定义（`workers/signals.py`）

| 信号 | 载荷 | 用途 |
| --- | --- | --- |
| `log` | `(str message, str level)` | 写底部日志，level ∈ info/warn/error/success |
| `progress` | `(int current, int total)` | 驱动进度条 |
| `succeeded` | `object` | 业务结果对象（`MergeResult` / `SplitResult` / `RenameResult` / 列表） |
| `failed` | `str` | **已翻译成中文**的错误信息 |
| `cancelled` | — | 用户主动取消 |

### 6.3 Reporter：core 与 Qt 的解耦桥

`core` 层只认识一个纯 Python 回调对象：

```python
@dataclass
class Reporter:
    log: Callable[[str, str], None]
    progress: Callable[[int, int], None]
    is_cancelled: Callable[[], bool]

    def check_cancel(self):
        if self.is_cancelled():
            raise TaskCancelled("任务已取消")
```

`BaseWorker.__init__` 在**主线程**把它接到信号上：

```python
self._reporter = Reporter(
    log=self.signals.log.emit,
    progress=self.signals.progress.emit,
    is_cancelled=lambda: self._cancel_requested,
)
```

于是 core 里写 `reporter.info("...")`，实际是 `signals.log.emit(...)`，
Qt 负责跨线程排队，主线程的 `LogPanel.append` 安全更新控件。
**子线程内不触碰任何 QWidget。**

### 6.4 终止信号保证（`BaseWorker.run`）

`work()` 无论以何种方式结束，都保证发出**恰好一个**终止信号：

| `work()` 的结果 | 发出的信号 |
| --- | --- |
| 正常返回 | `succeeded(result)` |
| 抛 `TaskCancelled` | `cancelled` |
| 抛 `PrismSheetError`（含 `FileLockedError`） | `failed(中文信息)` |
| 抛 `PermissionError` | `failed(占用提示)` |
| 抛其它异常 | `failed(类型: 信息)`，完整堆栈写入日志 |

### 6.5 取消机制（协作式）

`TaskRunner.cancel()` → `worker.request_cancel()` 置位标志 →
core 在循环里调用 `reporter.check_cancel()` 抛 `TaskCancelled` →
`BaseWorker.run()` 捕获并 `emit(cancelled)`。
**不会强杀线程**；配合原子写出，已开始的输出不会留下半成品。

### 6.6 生命周期要点（实测踩坑）

1. **不要用 `QObject.sender()` 反查任务**。跨线程场景下它可能返回 `None`，
   会导致结果回调被静默丢弃。改用 `functools.partial(self._on_xxx, task)`
   为每个任务绑定独立闭包。
2. **`succeeded` 不保证先于 `QThread.finished` 投递**。
   因此 `TaskRunner` **以结果信号为准**判定任务结束；
   `finished` 只作为兜底（延时 800ms 确认结果信号是否丢失）。
3. **`_finalize` 幂等**。结果信号与兜底定时器无论谁先到、是否重复到达，
   任务都只会被收尾一次，按钮**必然**恢复。
4. **只在确认结束后销毁 QThread**。`TaskRunner` 保留最近 8 个已结束线程，
   淘汰时若线程尚未完全退出，则保持引用并等 `finished` 后再 `deleteLater`，
   杜绝 `QThread: Destroyed while thread is still running`。
5. **关闭窗口前等待所有线程**。主任务运行时先询问是否取消，随后等待主任务和每个注册页面的扫描线程退出。主任务和扫描任务分别使用 5 秒和 3 秒的单线程等待上限，超时则保留窗口。
   线程结束后，Qt 仍可能有日志或结果信号排队。关闭时 `release_finished()` 将已退出的任务标记为完成并解除回调，迟到的信号不会再访问页面控件。
6. **启动失败也要回滚**。`TaskRunner.start()` 接线或 `start()` 抛异常时，
   立即把任务移出队列并恢复界面，不会卡在忙碌态。
7. **界面回调抛异常不会卡死**。`_invoke` 捕获回调异常并写入日志，随后照常收尾。
8. **扫描任务不干扰主任务**。需要扫描的页面按需创建独立的 `TaskRunner(manages_progress=False)`：
   不驱动进度条、不发忙碌信号，结束时不会把正在运行的主任务进度条重置为"就绪"；
   主任务执行期间，迟到的扫描回调只更新数据，不恢复控件。
9. **异步结果按请求顺序校验**。切换或清空文件后，旧的工作表和表头探测结果失效。自动识别成功会使旧表头行的列扫描失效，手动修改表头也会使之前的探测失效。UI 回归测试会主动投递过期结果，并通过 `sys.excepthook` 捕获 Qt 槽的未处理异常。
10. **测试里等待线程用 `time.sleep` + `processEvents`**，不要调用 `QThread.msleep()`。

### 6.7 忙碌态与按钮禁用

```mermaid
stateDiagram-v2
    [*] --> 空闲
    空闲 --> 忙碌: start() → busyChanged(True)
    忙碌 --> 忙碌: 日志/进度信号持续回填
    忙碌 --> 空闲: 结果信号 → 回调 → _finalize() → busyChanged(False)
    忙碌 --> 空闲: cancelled 信号
    忙碌 --> 空闲: finished 后 800ms 兜底
```

`MainWindow._on_busy_changed(busy)` 统一调用已注册页面的 `set_busy(busy)`，
禁用全部输入控件与「开始」按钮，同时启用日志面板的「取消任务」。

---

## 7. 异常兜底与"绝不覆盖源文件"

### 7.1 异常体系

```text
PrismSheetError                # 基类，UI 层只需捕获它
├── ExcelFileError             # 文件无法读取 / 格式不支持 / 结构不符合预期
├── FileLockedError            # PermissionError → "文件正被占用" 或 "无法写入目标位置"
└── TaskCancelled              # 用户取消（继承基类，避免被 io_guard 误吞）
```

`core.common.io_guard(path)` 上下文管理器统一翻译：

| 底层异常 | 用户看到的信息 |
| --- | --- |
| `PermissionError`，且目标文件存在 | `文件正被 Excel/WPS 占用，请关闭后重试：<路径>` |
| `PermissionError`，且目标不存在 | `无法写入目标位置（目录不存在或没有写入权限）：<路径>` |
| `FileNotFoundError` | `文件不存在：<路径>` |
| `IsADirectoryError` | `路径是一个文件夹而不是文件：<路径>` |
| 其它异常 | `处理 <文件名> 失败（类型名: 原因）` |

`ensure_dir()` 遇到权限问题同样给出中文提示。`main.py` 安装了全局 `sys.excepthook`：
未处理异常写入 `%TEMP%\PrismSheet\crash.log` 并弹窗提示——打包成无控制台的 exe 后，
程序不会"一闪而过"。

### 7.2 原子写出（`atomic_output`）

所有输出（合并结果、拆分结果）都先写到同目录下的临时文件
`.prismsheet_out_<随机串>.xlsx`，成功后通过 `publish_output` 提交。Windows 默认使用 `os.rename`，在生成期间出现同名文件时停止提交并保留对方文件。只有允许覆盖或写入私有暂存目录时才使用 `os.replace`。

| 场景 | 结果 |
| --- | --- |
| 写出失败（磁盘写满等） | 临时文件被清理，目标位置**没有半截文件** |
| 模式 B 合并 / 拆分中途被取消 | 不会留下"缺 Sheet 的半成品" |
| 目标被占用导致替换失败 | 翻译为中文提示，原文件内容不受影响 |
| 中途任务异常 | 同上 |

### 7.3 输出安全

| 场景 | 策略 |
| --- | --- |
| 输出路径 = 源文件 | `resolve_output_path()` 自动改名（追加 ` (1)`），并在日志告警 |
| 输出文件已存在 | 同上，**不静默覆盖** |
| 拆分出同名文件（列值清洗后撞名，或目录里已有同名文件） | 追加 ` (n)`，并分别给出准确的原因提示 |
| 重命名目标已存在 | 标记 `conflict` → 预览表标红 → **阻止执行** |
| 重命名链式/互换/循环（占用者自身也会改名） | 两阶段重命名，失败时尝试整体回滚。原路径被占用或文件标识变化时保留现场并记录位置 |

---

## 8. 批量重命名的冲突判定

`build_plan()` 只做**纯计算**，产出"原名 → 新名 → 状态"计划，绝不碰磁盘。
冲突判定按完整目标路径（大小写不敏感）进行：

| 情况 | 判定 |
| --- | --- |
| 多个文件的目标路径完全相同 | 全部标记冲突 |
| 其中一个文件本来就叫这个名字且自身"无变化" | 它保持"无变化"，其它文件标记为"被不会改名的文件占用" |
| **不同文件夹里的同名文件** | 目标路径不同，**不算冲突**（递归拖入文件夹时很常见） |
| 目标已被磁盘上不在列表中的文件占用 | 冲突（执行会覆盖别人的文件） |
| 仅大小写变化（`a.xlsx` → `A.xlsx`） | 允许，走两阶段重命名 |
| 互换 / 链式 / 循环（A→B、B→A；1→2、2→3） | 允许，两阶段重命名保证不互相覆盖 |

规则校验的边界：

* 正则**语法**错误（如输入 `[`）与**替换串**错误（如 `\1` 引用了不存在的分组、`\g<名字>` 无此组名）
  都在 `validate()` 阶段被捕获并翻译成中文提示，不会闪退；
* 新名称为空、含非法字符或控制字符、以点或空格结尾、命中 Windows 保留名、文件名超过 255 或 Windows 完整路径超过 259 个 UTF-16 代码单元时，标记为规则错误并阻止执行。
* `execute_plan()` 在真正改名前会**再复核一次**磁盘状态：预览之后才出现的同名文件会让任务直接拒绝执行，
  而不是改到一半再回滚。

搜索只改变文件列表的可见性。合并和重命名确认时会说明隐藏数量。重命名预览记录设备与文件标识、大小和纳秒修改时间，改名、构建撤销计划及实际撤销前均核对这些信息。

执行成功后，页签左侧的文件列表会刷新为新文件名，可以直接再次生成预览。

---

## 9. 界面主题、Material Design 3 动效与 Bento 组件

两套主题共享同一套组件 QSS，由 `_build_stylesheet(tokens)` 注入语义令牌，不引入第三方主题库。
`constructivist` 设置键保持兼容（同时支持 `"dark"` 别名），浅色与深色统一采用 Material Design 3 + Bento 卡片圆角与柔和海拔层级。

| 主题 | 表面与焦点 | 圆角 / 阴影 | 启用方式 |
| --- | --- | --- | --- |
| `light`（默认） | `#F2F4F8` 画布、纯白卡片、品牌红 `#C8102E` 主操作、钴蓝 `#2B5496` 快捷筹码 | 卡片 20px、控件 10px、筹码 14px；悬停抬升投影 | 默认或顶部「浅色主题」按钮返回 |
| `constructivist` / `dark` | `#101218` 深色画布、`#191D26` 卡片、高对比文字 `#F4F6FA`、亮红 `#FF5C77` 主色 | 统一 20px / 10px / 14px；深色海拔投影 | 顶部「深色主题」按钮或 `PRISMSHEET_THEME=dark` |

```python
from ui.theme import apply_theme
apply_theme(app)                       # Material 3 浅色 Bento
apply_theme(app, "constructivist")     # Material 3 深色 Bento（兼容别名 dark）
```

### 9.1 复用组件与动效规范

#### 接入工作区页面

1. 在 `ui/` 中实现 `WorkspacePage` 子类，调用 `super().__init__(runner, parent)`。使用 `self.bento_grid.add_card()` 安排卡片，再调用一次 `self._mount_grid()`。位置从 0 开始，12 列网格会检查跨行重叠和越界，测高与重排使用同一套规则。
2. 按需实现 `receive_paths()`、`save_settings()` 和 `set_busy()`。主任务使用 `self.runner`，后台探测使用独立的 `self.scan_runner`。有防抖定时器时在 `shutdown_scans()` 先停计时，再返回父类的关闭结果。
3. 在 `ui/catalog.py` 导入页面并向 `PAGES` 添加 `PageSpec`。标识唯一，清单顺序决定导航顺序。可选的 1 至 9 数字快捷键绑定页面实例，重排时无需改键。主窗口自动生成导航、快捷键提示及关于说明，并分发粘贴、忙碌状态、配置保存和退出检查。
4. 导航超宽时只有标签行可水平滚动，当前标签自动进入可视区域。正式清单包含合并、拆分、重命名、两表比对和数据整理。测试额外注入 12 个临时页面，验证 17 页下的导航、粘贴、忙碌状态与退出流程。

#### 公共组件

| 组件 | 职责 |
| --- | --- |
| `BentoCard` | 统一步骤编号徽章（与标题居中对齐）、标题、说明、右侧操作区、正文与 `CardElevationAnimator` 悬停抬升投影；不承载业务逻辑 |
| `BentoGrid` | 声明式 12 列位置；提供 `minimum_height_for_width()` 无副作用测高，保留四边 `8px` 阴影留白，窄屏重排为单列 |
| `ResponsiveScrollArea` | 先按视口宽度计算目标最小高度再同步尺寸，彻底消除宽窄切换时的高度反馈滞后与横向裁切 |
| `WorkspaceTabs` / `MaterialSegmentedBar` | 顶部 M3 分段胶囊导航，选中指示胶囊 220ms `OutCubic` 平滑滑动；使用独立 `_PageFadeOverlay` 渐隐遮罩切页（不用 `QGraphicsOpacityEffect`，绝不裁切卡片阴影） |
| `MaterialButton` | 兼容全部 QSS 按钮层级，鼠标按下从点击点扩散 M3 涟漪（Ink Ripple） |
| `FileListPanel` | 复用文件拖拽、`Ctrl+V` 粘贴、`Delete` 删除、右键菜单、升/降序与按时间排序、上移/下移、关键字过滤与计数 |
| `LogPanel` | 统一 `StatusPulseDot` 状态呼吸灯、`AnimatedProgressBar` 流光进度条、一键导出日志与 `48px / 152px` 平滑折叠抽屉 |
| `MaterialStyle` | 用 QPainter 绘制复选框、单选框、下拉与微调框箭头，保留原生命中区域 |

设置环境变量 `PRISMSHEET_REDUCE_MOTION=1` 可随时关闭所有动态过渡，降级为即时反馈。

基础节奏：卡片网格四边留白 8px、卡片间距 12px、卡片水平内边距 15px；常规按钮高 32px、主按钮高 36px、筹码按钮高 24px；
标题/正文/辅助文字形成 22/15/13/12px 层级。按钮分为 Filled、Tonal、Quiet、Chip 四种层级，
预览摘要与拆分预览条使用 `idle / success / warn / danger` 状态。

### 9.2 五页网格与响应式规则

| 页面 | 宽屏布局（12 列） | 窄屏阅读顺序 |
| --- | --- | --- |
| 合并 | 文件 7 列并跨两行；方式/样式校验各占右侧 5 列；输出占 12 列 | 文件 → 方式 → 样式校验 → 输出 |
| 拆分 | 源文件 12 列；拆分依据与选表 6 列 + 拆分方式与校验 6 列；输出占 12 列 | 源文件 → 拆分依据 → 方式校验 → 输出 |
| 重命名 | 文件 5 列 + 规则 7 列；安全预览 12 列 | 文件 → 规则 → 安全预览 |
| 数据整理 | 待整理文件与整理规则各 6 列，输出 12 列 | 文件 → 整理规则及按列预览 → 输出 |
| 两表比对 | 原表与新表各 6 列，关键字段与比对字段各 6 列，输出 12 列 | 原表 → 新表 → 关键字段 → 比对字段 → 报告 |

网格内容宽度小于 960px 时切换单列。默认 `1240×860` 下五页、两套主题均无需页级滚动；
最小 `980×680` 下保留纵向滚动且无横向滚动与任何控件越界遮挡。
底部日志宽屏为 152px（折叠态 48px），宽度不足 640px 时为 192px 并把控制按钮换成两行。
重命名预览表监听视口尺寸变化，原文件名与新文件名列自动均分剩余宽度，状态列保持 120～180px；
列宽仍可手动拖动调整。

### 9.3 选择控件、箭头、字体与资源

`MaterialStyle` 继承 `QProxyStyle`，处理 `PE_IndicatorArrowUp/Down` 与
`PE_IndicatorSpinUp/Down`，因此下拉框和数字微调框都显示一致的上/下 chevron。
不要改用 QSS 样式化 `QSpinBox::up-button` / `::down-button` 或 `QComboBox::drop-down`，
否则 Fusion 可能停止绘制箭头；当前方案不依赖箭头图片，也不改变原生点击区域。

复选框与单选框分别由 `PE_IndicatorCheckBox`、`PE_IndicatorRadioButton` 绘制，
QSS 只统一 20px 指示器尺寸。选中、未选中、禁用、悬停和键盘焦点均按当前主题调色板绘制，
不引入图片资源。`LogPanel` 保留最近 5000 条结构化日志，主题切换时重新生成富文本颜色，
避免浅色主题下写入的历史日志在深色表面失去对比度；清空日志会同步清空结构化记录。

`scripts/make_icon.py` 生成多尺寸 `assets/icon.ico`，同时嵌入 exe 和 `_MEIPASS/assets/`；
运行时优先加载发布图标，缺失时回退到 QPainter 内置图标。
Windows `offscreen` 测试平台可能报告字体族数量为 0，导致截图中文全部变成方框；
UI 测试会显式加载 `C:/Windows/Fonts/msyh.ttc` 后再测量和截图。正常 Windows 窗口使用系统微软雅黑，不需要该兜底。

用户偏好仍由 `ui/settings.py` 统一保存：`ui/theme`、`dialogs/input_dir`、`window/geometry`、
`merge/*`、`split/*`、`rename/*`。合并页自动补全 `.xlsx`，旧 `merge/output_path` 自动拆分迁移。
各页签在任务启动时保存，主窗口关闭前统一保存；测试配置重定向到临时 INI，避免污染真实用户配置。

---

## 10. PyInstaller 打包为 onedir 目录版

### 10.1 一键打包

```powershell
# 系统执行策略允许运行本地脚本时，在项目根目录执行
powershell -File .\build.ps1

# 若策略为 Restricted，不绕过策略，直接调用等价 PyInstaller 命令
.\.venv\Scripts\python.exe scripts\make_icon.py
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean PrismSheet.spec
```

| 参数 | 作用 |
| --- | --- |
| `-Clean` | 先删除 `build\` 与 `dist\` 再完整重新打包，同时清除旧的单文件产物 |
| `-Console` | 保留控制台窗口，便于看到启动报错 |
| `-SkipInstall` | 跳过依赖安装 |
| `-SmokeTest` | 打包后以无界面模式启动 exe 6 秒，确认不会启动即崩溃 |

脚本会自动完成：检查 / 创建 `.venv` → 安装 `requirements.txt` 与 `requirements-dev.txt` →
生成图标 → 调用根目录 `PrismSheet.spec` → 输出 `dist\PrismSheet\PrismSheet.exe` 并报告精确字节数。
`EXE` 使用 `exclude_binaries=True`，再由 `COLLECT` 将启动器、Python 运行库、Qt 插件、业务依赖和图标收集到同一目录。
分发时必须保留整个 `dist\PrismSheet\` 目录，不能只复制其中的 exe；目录版无需在启动时自解压组件。

### 10.2 隐式导入与瘦身处理

| 处理 | 参数 | 原因 |
| --- | --- | --- |
| 收集 openpyxl 全部子模块 | `--collect-submodules openpyxl` | openpyxl 内部存在动态导入 |
| 显式声明惰性依赖 | `--hidden-import xlrd / pandas / openpyxl.cell._writer` | 只在用到时才 import，静态分析看不到 |
| Qt 插件 | PyInstaller 自带的 PySide6 hook 自动收集 | 平台插件 `qwindows.dll` 等 |
| 排除无关模块 | spec 的 `excludes` + Qt 二进制过滤：WebEngine/QML/Quick/3D、tkinter、matplotlib、scipy、pytest 等 | 同时移除 Python 模块和 PySide6 hook 额外收集的 DLL，避免排除配置形同虚设 |
| 目录收集 | `EXE(exclude_binaries=True)` + `COLLECT` | 生成完整 onedir 程序目录，避免单文件自解压的启动与临时目录开销 |
| 压缩与控制台 | `upx=False`、`console=False`（调试可设 `PRISMSHEET_CONSOLE=1`） | 降低误报/兼容性问题，正常启动无黑色控制台 |

### 10.3 常见排错要点

| 现象 | 原因 | 处理 |
| --- | --- | --- |
| 提示"running scripts is disabled" | 系统 PowerShell 执行策略禁止脚本 | 不绕过策略；按 10.1 节直接调用 `.venv` 中的 PyInstaller 与 spec |
| `Icon input file ... not found` | PyInstaller 把**相对路径**的 `--icon` 按 `--specpath` 解析 | 传绝对路径（`build.ps1` 已处理） |
| `No module named 'openpyxl.cell._writer'` | openpyxl 动态导入未被静态分析发现 | `--collect-submodules openpyxl`（脚本已含） |
| 缺少 Qt 平台插件或 DLL | 只复制了 exe，或依赖目录不完整 | 重新复制整个 `PrismSheet` 目录；用 `-Console` 查看报错 |
| 打开 exe 一闪而过 | 启动阶段异常无处输出 | 查看 `%TEMP%\PrismSheet\crash.log`；或用 `-Console` 重新打包 |
| 打包时报文件被占用 | 上一个 `PrismSheet.exe` 仍在运行 | 关闭后重试，或使用 `-Clean` |
| 杀毒软件误报 | 未签名或新发布的程序可能触发安全提示 | 从可信来源构建或获取，按单位安全策略提交复核，不要关闭实时防护 |

### 10.4 打包后的自检清单

1. 双击 `dist\PrismSheet\PrismSheet.exe` 能正常打开五个页签；
2. 拖入文件夹能扫描出文件；
3. 勾选「保留原表样式」跑一次合并，确认样式没丢；
4. 拆分一次含空值的列，确认出现 `未分类`；
5. 重命名先预览、制造一次冲突，确认按钮被禁用。
6. 两表比对选组合键，核对报告中的源行号和变更值。
7. 用 Ctrl+5 导入导出表，核对推荐列、按列预览、保留的编号和回读的金额及日期类型。

---

## 11. 运行与自测

### 11.1 环境初始化（Windows PowerShell）

```powershell
cd C:\Coding\PrismSheet

# 使用 PATH 中的 64 位 Python 3.11 创建隔离环境
python -m venv .venv

# 安装依赖
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

# 启动
.\.venv\Scripts\python.exe main.py
```

> 也可以直接使用绝对路径 `.venv\Scripts\python.exe`，无需激活虚拟环境。

### 11.2 自动化测试

```powershell
# core 层：27 个用例 / 264 项断言（自动生成带样式的模拟表，结束后清理临时文件）
.venv\Scripts\python.exe tests\test_core.py

# 极端脏数据：6 个用例，覆盖文本编号、公式缓存、坏文件、Sheet 名与只读重命名
.venv\Scripts\python.exe tests\test_edge_cases.py

# 独立终审：10 个用例，含异构表头、ROUND、预览缓存、撤销身份校验及取消拆分
.venv\Scripts\python.exe tests\test_final_audit.py

# 公式求值/拦截与非法输入防护：10 个用例，覆盖未缓存公式、错误码拦截、文本防注入、控制字符、NA保留、全部Sheet合并与撤销
.venv\Scripts\python.exe tests\test_formula_and_validation.py

# 按工作表拆分与两表比对
.venv\Scripts\python.exe tests\test_worksheet_split.py
.venv\Scripts\python.exe tests\test_compare.py

# V1.4.1 回归，覆盖类型保留、公式与日期、合并分组、保存冲突及失败回滚
.venv\Scripts\python.exe tests\test_regressions.py

# 数据整理
.\.venv\Scripts\python.exe tests\test_cleaner.py

# UI 冒烟：470 项断言（无头模式，含中文字形、Material 控件、M3 动效、Bento 重排、遮挡检查与完整业务流程）
.venv\Scripts\python.exe tests\test_ui_smoke.py

# 生成演示样本
.venv\Scripts\python.exe scripts\make_sample_data.py sample_data
```

八套测试都**不依赖 pytest**，请使用上述 `.venv` Python 命令直接运行。
`test_core.py` 与 `test_ui_smoke.py` 使用自带测试入口，其余七套使用标准库 `unittest`。V1.5.0 共包含 102 个非界面用例和 470 项界面断言。
临时文件默认放在系统临时目录；如需指定位置，设置环境变量 `PRISMSHEET_TEST_TMP`：

```powershell
$env:PRISMSHEET_TEST_TMP = "$PWD\build\test_tmp"
```

`tests/test_core.py` 自动生成的模拟表覆盖：第 1 行大标题（跨列合并）、第 2 行表头（红底白字 + 边框）、
金额 / 日期数字格式、列宽行高、冻结窗格、整行空值、单格空值、含 `/` 与 `*` 的分组值、
列顺序不同的工作簿、扩展名错位的文件，以及纵向合并的拆分列。

验证范围一览：

| 模块 | 覆盖内容 |
| --- | --- |
| 合并 | 模式 A / B × 极速 / 保真；标题区与合并单元格、数字格式、列宽行高、列顺序不同的映射、来源文件名列、整数列不写成 `2.0` |
| 拆分 | 模式 A / B × 极速 / 保真；空值归入 `未分类`、非法字符清洗、清洗后撞名改名、合并单元格迁移、纵向合并分组列、日期 / 数值分组值 |
| 重命名 | 前缀 / 后缀 / 替换 / 正则 / 序号叠加；同规则撞名、仅大小写不同、撞上磁盘文件、撞上不改名的文件、不同目录同名不误报；互换、链式、循环、大小写改名；占用失败回滚；正则语法与替换串错误 |
| 极端脏数据 | 文本前导零与 18 位编号双引擎往返；公式缓存值合并且拆分不悬空；空白/仅表头/0 字节/损坏文件；31 字符同名 Sheet 后缀；跨目录与只读文件重命名 |
| 公式与非法输入 | 未缓存公式本地求值（跨表/表头/常用函数）、公式错误拦截与告警、循环引用/外部引用/未知函数阻止、`=` 文本防转公式、XML 控制字符与超长截断、`"NA"` 保留、加密识别、`.xls` 错误码、表头自动识别、拆分实时预览 |
| 其它 | 文件收集边界、扩展名错位、`.xls` 降级、文件占用提示、原子写出、样式深拷贝独立性、全部工作表合并、大小写转换与安全撤销 |

### 11.3 已验证的实测结论

2026-12-14 在 Windows 本机对照 `35dd17c`。使用 openpyxl 生成 10,000 行 × 20 列的纯数值工作表，首列按行号对 10 取余，其余列写行号。两版依次启动独立 Python 进程，合并使用三个副本，拆分使用同一份文件连续预览两列再按首列拆为 10 份。下表是同轮连续测量，峰值工作集来自 Windows GetProcessMemoryInfo，仅用于比较该样本。

| 操作 | 旧版 | 本次 |
| --- | ---: | ---: |
| 极速合并 30,000 行 | 16.07 秒 | 15.21 秒 |
| 合并进程峰值工作集 | 293.9 MiB | 87.0 MiB |
| 首次预览 | 2.79 秒 | 2.66 秒 |
| 换列预览 | 2.83 秒 | 0.02 秒 |
| 预览后极速拆分 | 5.69 秒 | 2.81 秒 |

其他轮次新版合并曾耗时 40.91 秒，耗时波动较大。合并优化的主要收益是内存下降。复杂公式、保真模式及网络盘未纳入这组对照。


* 合并：极速 / 保真 × 模式 A / B 四种组合及「合并全部工作表」全部通过；保真模式确认保留标题区、表头底色、
  粗体、边框、数字格式、列宽、行高、冻结窗格与合并区域。
* 拆分：空值归入 `未分类`（支持自定义）、非法字符替换为 `_`、行数校验（源行数 = 输出行数）、
  纵向合并的分组值被正确继承。
* 重命名：冲突拦截、互换 / 链式 / 循环改名、大小写转换、占用失败整体回滚、执行后安全撤销。
* 公式与非法输入：未缓存公式自动计算为实际值、错误码精准定位并阻止、`=` 文本保持纯文本、非法控制字符与超长单元格安全清洗。
* 线程：执行期间按钮禁用、任务失败后按钮恢复、扫描任务不干扰主任务进度条、
  扫描进行中关闭窗口时进程正常退出。
* 拖拽与动效：真实 `QDropEvent` 模拟拖入文件夹 → 递归扫描 + 去重；M3 分段胶囊滑动、按钮涟漪、卡片悬停抬升与日志折叠均通过验证。
* 界面：两种主题 × 两种窗口尺寸逐页检查步骤徽章基线对齐、卡片投影留白、横向裁切、重叠、子控件越界和标题按钮可见性；
  Material 下拉/微调箭头与复选/单选指示器通过像素级绘制断言，预览表宽度随视口更新，
  历史日志在主题切换后保持正确对比度，离屏截图显式加载中文字体并完成目视核验。
* 打包：`dist\PrismSheet\PrismSheet.exe` 可正常启动并持续运行，完整 onedir 目录包含全部运行依赖。

---

## 12. 已知边界与后续演进

| 项 | 现状 | 后续可做 |
| --- | --- | --- |
| 条件格式 / 数据验证 / 图表 / 图片 / 批注 | 不保留 | 保真模式扩展（openpyxl 支持但耗时高） |
| 公式 | 读取缓存值或本地安全求值写入实际值 | 需要时增加"原样保留动态公式"选项 |
| 超大文件（>100 万行） | 极速模式仍保留输入 DataFrame | 后续可分块读取并按 Excel 行数上限分卷 |
| 拆分依据列 | 单列（支持关键字模糊搜索） | 支持多列组合键 |
| 极速拆分时被切断的其它列合并单元格 | 该格为空（保真模式会补齐） | 需要时改用保真模式 |
| 重命名 | 支持前缀/后缀/替换/正则/大小写/序号与撤销 | 增加"移动到子文件夹" |
| 配置 | `QSettings` 持久化输入/输出目录、窗口几何信息与常用规则 | 需要时增加配置导出/导入 |
