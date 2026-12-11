# PrismSheet

PrismSheet 是一款 Windows 本地 Excel 批处理工具，基于 PySide6、pandas、openpyxl 与 xlrd。文件只在当前电脑处理，不上传数据，可替代日常台账整理中的重复操作。

## 功能与适用场景

- **多表合并**：把多个工作簿合并为单 Sheet 或多 Sheet；支持勾选“合并每个文件的全部工作表”；可选 pandas 极速模式或 openpyxl 样式保真模式；表头行支持一键“自动识别”；保存目录与文件命名分开填写，提供 `+日期`、`+时间`、`用目录名` 快捷命名筹码，省略 `.xlsx` 会自动补全。
- **按列拆分**：按部门、区域、人员等列值拆成多个文件或同一文件的多个 Sheet；支持表头行“自动识别”、拆分依据列关键字模糊搜索（`QCompleter`）以及实时分组分布预览；空值归类名称可自定义（默认 `未分类`）。
- **批量重命名**：支持前缀、后缀、文本替换、正则、大小写转换与递增序号；支持“+今日日期”、“+年月”、“去空格”、“清空规则”快捷筹码与防抖“实时预览”；先预览冲突再执行，支持互换/链式改名及执行后一键“撤销上次”。
- **批量输入与快捷操作**：拖入文件或整个文件夹，支持 `Ctrl+V` 粘贴本地文件/路径、`Delete` 移除、右键菜单、按名称/修改时间排序、上移/下移调整处理顺序、按文件名快速过滤；自动忽略 `~$`、`.~`、`~WRL*.tmp` 临时锁文件。
- **公式与非法输入防护**：内置纯 Python 安全公式求值器（无 `eval`），优先读取 Excel 缓存值，缺少缓存时在本地安全求值；遇到公式错误码（`#DIV/0!`、`#REF!`、`#N/A` 等）、循环引用、外部工作簿引用或未知函数时按策略阻止或告警；自动保留文本 `"NA"`/`"NULL"`/`"None"`，剥离非法 XML 控制字符并截断超长文本，强制将 `=` 开头的纯文本标记为字符串防止误转公式；识别密码加密工作簿并拦截 `.xls` 错误码。
- **输出保护**：输出先写临时文件再替换；目标重名自动追加序号，不静默覆盖源文件；拆分文件名同时约束完整路径长度；重命名拦截超长 Windows 完整路径及以点/空格结尾的非法名称。
- **办公体验**：Material Design 3 Bento 卡片式工作台，搭配顶部滑动分段胶囊导航、按钮按下涟漪、卡片悬停海拔抬升、平滑进度条与可折叠/导出运行日志；默认 `1240×860` 双栏完整呈现，窄窗口 `980×680` 自动重排为单列且仅保留纵向滚动；支持 M3 浅色/深色主题切换与快捷键（`Ctrl+1/2/3` 切页、`Ctrl+V` 粘贴）。

适合财务报表汇总、销售台账拆分、人事名单整理、批量资料命名等重复性工作。处理重要文件前仍建议备份，并先用少量样本核对结果。

## 界面与交互

- 三个模块复用同一套 M3 Bento 卡片、20px 卡片圆角、动态海拔投影与按钮层级（Filled / Tonal / Quiet / Chip）；顶部采用分段胶囊滑动导航，按钮支持按下涟漪反馈，底部日志面板带呼吸状态点，支持折叠/展开与一键导出日志。
- 默认 `1240×860` 下三页、两套主题均完整显示、无需页级滚动；最小 `980×680` 下自动按业务顺序重排为单列，不横向裁切、不压缩或遮挡卡片，可纵向滚动访问全部控件。
- 下拉框、数字微调框、复选框与单选框使用统一的 Material 绘制，并保留原生点击区域；拖放悬停、控件焦点、任务进度和中止状态均有即时视觉反馈。
- 重命名预览表会随窗口自动铺满可用宽度，同时保留手动调列宽能力；切换浅色/深色主题时卡片阴影、胶囊轨道与历史日志同步刷新。

## 直接使用 exe

打包产物位于 `dist/PrismSheet/PrismSheet.exe`，双击即可运行，无需安装 Python。发布或复制时请保留整个 `PrismSheet` 文件夹，不能只复制其中的 exe，否则会缺少运行依赖。目录版无需在启动时自解压组件，适合作为正式分发形式。

## 从源码运行

推荐 Windows 10/11 与 64 位 Python 3.11：

```powershell
cd C:\Coding\PrismSheet
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

无需激活虚拟环境。开发或打包时再安装 `requirements-dev.txt`：

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
```

## 一键打包

在系统 PowerShell 执行策略允许运行本地脚本时：

```powershell
powershell -File .\build.ps1
```

常用参数：`-Clean` 清理构建目录，`-SkipInstall` 跳过 pip，`-SmokeTest` 构建后做启动检查，`-Console` 生成保留控制台的调试版本。

如果本机执行策略为 `Restricted`，**不要绕过策略**。安装依赖后可直接调用等价的 PyInstaller 命令：

```powershell
.\.venv\Scripts\python.exe scripts\make_icon.py
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean PrismSheet.spec
```

`PrismSheet.spec` 使用绝对源码/图标路径，显式声明 pandas、openpyxl、xlrd 隐式依赖，排除 WebEngine、QML/Quick、Qt3D、tkinter、matplotlib、scipy、pytest 等无关模块，同时过滤 PySide6 hook 额外收集的对应 DLL，并关闭 UPX。`EXE` 设置 `exclude_binaries=True`，再由 `COLLECT` 生成完整 onedir 目录。默认 `console=False`，不会弹出黑色控制台窗口；图标 `assets/icon.ico` 会嵌入 exe 并随目录发布。旧 `assets/PrismSheet.ico` 保留但不参与新构建。

调试启动错误可设置 `$env:PRISMSHEET_CONSOLE = "1"` 后重新执行上述 PyInstaller 命令。无控制台版本的未处理异常记录于 `%TEMP%\PrismSheet\crash.log`。

## 使用注意与排错

### Excel / WPS 占用

- 处理前关闭 Excel/WPS 中已打开的**输入文件和输出文件**，尤其是同名结果文件。
- 出现“文件正被 Excel/WPS 占用”或“无法写入目标位置”时，关闭对应工作簿后重试，并检查输出目录权限。
- 不要处理 `~$` 开头的 Office 临时锁文件；程序收集文件时会自动跳过它们。

### `.xls` 与样式边界

- 旧版 `.xls` 由 xlrd 读取，但 **不支持样式保真**；相关任务会自动降级为纯数据处理。需要保留样式时，请先用 Excel/WPS 另存为 `.xlsx`。
- 极速模式只保留数据，不保留字体、底色、边框、列宽等样式。
- 保真模式覆盖常见单元格样式、数字格式、列宽行高、合并单元格等；图表、图片、批注、条件格式、数据验证等不在保留范围内。
- `.xlsm` 输出统一为 `.xlsx`，宏不会保留。
- 公式单元格默认“读取公式实际值 · 异常阻止”：优先读取上次保存的缓存值；若缺少缓存值（例如脚本导出的文件），会在本地安全求值（支持常用数学、聚合、逻辑、文本、查找与日期函数）；遇到 `#DIV/0!` / `#REF!` 等错误单元格、循环引用或外部工作簿引用时会精准报错并阻止执行，也可在界面将策略切为“读取公式实际值 · 异常告警”或“禁止含公式文件”。
- 普通文本（例如 `=待核对`、`NA`、`NULL`）会保留为原始文本，不会被转成公式或误判为空值；XML 非法控制字符与超长文本会自动清洗截断并记录告警。

### 编号与异常文件

- 编号、身份证号等字段请先在 Excel/WPS 中保存为**文本**。双引擎均可保留文本的前导零和 18 位数字；Excel 数值单元格本身只有约 15 位有效数字，已发生的数值精度损失无法由工具恢复。
- 合并时若“来源列名称”与输入表的现有列重名，程序会停止并提示换名，避免覆盖原始列或生成重复表头。批量重命名会拦截以点或空格结尾的新文件名，避免 Windows 静默截断造成假成功。
- 批量合并遇到完全空白或损坏的 `.xlsx` 时会记录错误并跳过该文件；批次中有有效数据时，仅表头文件也会跳过。全部文件无有效数据时明确报错，不生成空结果。拆分只有单个源文件，无法读取或无数据行时直接报错。
- 加密或密码保护的 Excel 请先解除保护后再处理；程序不会尝试破解密码。

### Defender / 杀毒软件误报

PyInstaller 目录版无需在启动时自解压组件，但未签名或新发布的程序仍可能触发 SmartScreen/Defender 提示。这不一定代表文件有问题：

1. 只运行自己从可信源码构建或可信渠道获取的 exe，并核对构建产物。
2. 将被拦截的文件和检测结果提交给安全软件厂商复核，或更新病毒库后重试。
3. 仅在确认文件可信且了解风险后，按单位安全策略设置排除项；不要关闭实时防护。
4. 需要分发时，使用可信代码签名证书并保留构建记录，可减少“未知发布者”提示，但不能保证所有引擎均不误报。

## 开发与验证

```powershell
.\.venv\Scripts\python.exe tests\test_core.py
.\.venv\Scripts\python.exe tests\test_edge_cases.py
.\.venv\Scripts\python.exe tests\test_final_audit.py
.\.venv\Scripts\python.exe tests\test_formula_and_validation.py
.\.venv\Scripts\python.exe tests\test_ui_smoke.py
.\.venv\Scripts\python.exe scripts\make_sample_data.py sample_data
```

更详细的模块划分、双引擎行为与打包说明见 [`docs/TECHNICAL_DESIGN.md`](docs/TECHNICAL_DESIGN.md)。
