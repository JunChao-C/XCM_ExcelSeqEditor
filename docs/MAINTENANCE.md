# ExcelSeqEditor 维护手册

适用版本：1.1.1，Windows x64，C# 12 / .NET 8 / WPF。操作说明见 [README](../README.md)。下文源码路径均相对于 Git 仓库根目录（本地工作区的 `Software`），运行时路径相对于正在使用的 EXE。

## 1. 先判断改动属于哪一层

| 需求 | 首选入口 | 注意事项 |
| --- | --- | --- |
| 新增普通 Method、修改枚举或默认参数 | 工具 → Method 管理 | 只影响该程序目录。已有步骤不会批量改写，TestStand 端仍需实现对应动作 |
| 新增继电器工站、信号或 DO 卡 | 工具 → 继电器工站管理 | 同时检查 DOWrite 的 Module 枚举，不要用配方目录推断卡号 |
| 更改多表闭合查询 | Core 的 `RelayReview.cs` 和 App 的 `RelayReviewWindow.xaml(.cs)` | 查询只分析当前内存中的步骤，不能写回配置、步骤或设备 |
| 更改新用户的初始 Method | `src/ExcelSeqEditor.Core/Defaults.json` | 嵌入为 Methods.json，已有本地配置优先；不要在升级时覆盖现场配置 |
| 新协议、数组规则、限值计算 | Core 的 `Methods.cs`、`Validation.cs`、`Plan.cs` | 保持显示、保存、回读和 TestStand 解析一致，先写测试 |
| 修改 Excel 布局或删除工作表行为 | Core 的 `SequenceBook.cs` | 同步改读取、输出、回读比较和样例，禁止只改表头 |
| 修改界面行为 | `src/ExcelSeqEditor.App` | 采用部分 MVVM；步骤命令和继电器管理有 ViewModel，主窗口仍使用事件和分部类 |

### 主窗口定位

- `MainWindow.xaml(.cs)`：菜单、打开保存、工作表、选中项、校验和定位。编辑触发约 230 ms 延迟校验，保存前同步校验。切换工作表时先计算位置，再绑定列表，防止拖动后残留旧序号。
- `UIPalette.cs` 负责插入位置、拖动指示线和边缘滚动；`StepListViewModel.cs` 处理复制、粘贴和移动。`MoveTo(source, gap)` 的 gap 是移除源行**之前**的间隙索引（0 到 Count）；向下移动时目标索引减一。
- 步骤表格在 `PreviewKeyDown` 中通过 `StepClipboardKey` 先处理 Ctrl+C/V，避免和 DataGrid 自带的单元格剪贴板命令冲突。不要将拦截范围扩大到窗口，否则参数框的文本复制粘贴也会受影响。右键和按键共用相同的命令。复制保留原行号用于移动公式，粘贴生成新 ID，不把源表的 SourceRow 当作目标表模板。
- `UIInspector.cs` 根据参数定义生成表单、同步原文和实时计数；`UIRelays.cs`、`RelayPicker.xaml.cs` 处理映射后的输出值。修改数组分词时同步检查 `Methods.ListItems`、`IsHexByte` 与 `ArrayCount`。
- `MethodIcon.cs` 决定 Method 图标；`Assets/ExcelSeqEditor.ico` 同时用于窗口、EXE 和安装包。源文件为同目录 SVG，改完需重新导出多尺寸 ICO，构建不会自动转换。

## 2. 工作簿与保存约定

使用 ZIP 和 XML 直接读写 `.xlsx`，不需要 Excel COM。首行从 A 列开始，字段名、大小写、顺序必须匹配。以下每个字段占一列：

```text
Main（A:E）
Index TestItem Worksheet Enable Comment

步骤表（A:P）
Index StepType StepName Enable StopOnFail UIDisplay ResultRecord InputParameter MeasVal LimitItem CompType LimitLow LimitHigh SpecType Unit Comment
```

- Main 的 Worksheet 指向实际表名，不可重复。编辑现有表时表名只读。删除后须先保存才能复用原名。只有 StepName 的行作为尾注保留在表尾，不参与步骤排序。
- `Step.Cells` 使用从 0 开始的列索引。显示号 Position 从 1 开始，Excel 行号 Row 从 2 开始；SourceRow 用于定位原行格式。默认导出步骤 Index = Position − 1。Main 的 Index 独立保留。
- D:G 必须是 0 或 1。启用且 StepType 为空报错；禁用且为空不报此错，其他字段仍校验。未知 Method 保留原文并提醒。重复 StepName、空 Unit 不阻止保存。
- 比较代码支持 EQ、EQT、NE、GT、LT、GE、LE、GTLT、GELE、GELT、GTLE、LTGT、LEGE、LEGT、LTGE，另可留空。Excel 写入短代码，不写显示符号。
- L/M/N 支持数值和有限的公式（数字或 N 列引用，可带一次加减乘除及百分比操作数）。N 列不能再引用 N 列。移动或复制后相对引用如 `=N12-0.5` 随行变化，绝对行 `=N$12-0.5` 不变。保留公式并写入计算缓存；不支持任意 Excel 函数、跨表运算或其他步骤列的公式。

保存流程：校验 → 在目标目录生成 `.seq_<GUID>.xlsx` → 以原包为基础写入修改 → 重新打开并比较字段和表清单 → 覆盖原路径前核对原文件字节 → 替换目标。删除步骤表还会处理相关 XML、关系和局部名称。不要假定任意图表、外部引用或宏都能被自动修复。**没有 Excel 自动备份**；正式变更先另存为并用 TestStand 核对读取值。

## 3. 配置与扩展

### Method

`MethodCatalog.cs` 校验配置，`MethodExchange.cs` 负责 Excel / JSON 交换。首次运行从内置 26 项生成 `Config/Methods.json`，此后读取本地完整定义，不是与内置库叠加。保留原定义时用管理窗口合并，导入预览默认只选新项。同名勾选即替换定义，导入到草稿后仍需“保存并应用”。

例如测试端新增一个只接收整数的延时动作，可在 JSON 中定义为：

```json
[
  {
    "Name": "ExampleDelay",
    "Category": "通用",
    "Format": "Single",
    "Parameters": [
      { "Key": "时间", "Type": "Int", "Min": "0", "Default": "100", "Unit": "ms" }
    ]
  }
]
```

请通过管理窗口导入示例，不要用它覆盖整个配置文件。单值输出 `100`；`None` 无参数，`KeyValue` 按字段顺序拼接，默认分隔符为 `|`。条件 `When` 只能引用排在前面的无条件 Enum 或 Bool，例如 `IoMode=CAN FD`。名称以已验证的 TestSeq 为准。导出完整 Excel 时 E 列 DefinitionJson 包含元数据；仅凭三列示例推断类型可能丢失范围、枚举和条件，迁移优先用 JSON。

普通 CAN Data 上限 8 字节，CAN FD 允许 0–8、12、16、20、24、32、48、64。CAN FD+BRS 的计数上限也显示 64，但当前 `Methods.Problem` 的 FD 长度检查只匹配 `CAN FD`，使用 BRS 时需另核长度。CANClose 的旧值 `Module=CAN2` 在导出时会转成 `CAN2` 并提示。

### 继电器

`RelayImport.cs` 扫描工作表的信号、模块和通道表头。导入预览中核对局部模块与实际 DO 卡关系，尤其是使用 G 列辅助标注的表。映射以 `(Module, Channel)` 为唯一键；卡号会归一化，如 `do01` → `DO1`。跨工站复用同一个卡号会报错。NC 和停用信号不能作为普通新信号选择。

`RelayWrite.cs` 只解码符合 `Module=DO1|CH=[13 12]|Val=[0 1]` 格式的配对输出。映射只影响显示与选择，写回仍是卡号、通道和状态。切换 DO 卡需重选，取消不会修改原步骤。遇到重复通道或格式不匹配，先检查原文。部分未改动的历史 CH 异常仅提醒，编辑后可能转为错误。

### 跨工作表的最终闭合查询

入口为 `UIRelays.ReviewRelays`。窗口带入主界面当前选中的表，但查询中的勾选与 Main 启用标志相互独立。“仅已启用”只改变选择范围。窗口按 `Plan.Projects` 中的顺序筛选所选表；`RelayReview.Analyze` 按传入顺序遍历，不按勾选先后、文件名或 Excel 的 Index 排序。

用一份以规范卡号和通道为键的字典贯穿所有工作表，初始为空，表示没有已知置 1 的输出。只处理启用的步骤。识别依据是 StepType 和 InputParameter，不是步骤名称。

| 指令 | 对累计状态的影响 |
| --- | --- |
| DOWrite，Val 为 1 | 添加或更新对应键，保存最后写入的表和界面步骤号。重复置 1 不重复计数 |
| DOWrite，Val 为 0 | 只移除对应卡的指定通道，不影响其他通道或同号的其他卡 |
| DOOFF，输入 DO2 等卡号 | 清除整张卡，模拟移除全断时依然执行 |
| DOOFF，输入 All | 默认清空所有卡并记录最后全断位置。开启模拟时仅累计跳过次数，不修改原步骤 |
| 通道重复、CH/Val 不等长或无法解码 | 记录来源及原因；整张受影响卡的既有状态不再可信。卡号也无法识别时清除全部已知状态，随后正常写入可重新建立对应通道状态 |

结果 `SequenceEnd` 按板卡编号和通道号排序。映射缺失、停用或 NC 会提示，但不会隐去已知置 1 的通道。搜索只作用于最终结果。双击通过 Project 和 Position 回到原步骤。查询不读取硬件反馈、不追踪未选表、不模拟 TestStand 分支或提前停止。现场新增能改变输出的 Method 时，单独导入定义不能让分析器理解其行为，须同步扩展解析逻辑与测试。

### 恢复与排障

| 现象 | 检查与处理 |
| --- | --- |
| 继电器查询显示 0 路 | 清除搜索，查看执行顺序、最后全断位置和异常提示。前表曾置 1 不保证最终仍闭合。只在需要预览时勾选模拟移除，不能把“无可确认闭合”当作实物已断开 |
| Ctrl+V 不插入步骤 | 确认焦点在目标步骤行而非参数输入框。核对状态栏是否出现复制提示、是否已切换到另一工作簿。排查时从单元格触发预览按键事件，不能只验证命令本身 |
| 启动后 Method 变回默认，或继电器信号消失 | 确认运行的是哪个 EXE，检查它旁边的 `Config/Methods.json` 与 `Config/RelayMap.json`。新目录没有现场映射是正常的 |
| JSON 解析失败 | 关闭所有实例，另存损坏文件。从 `Config/Backup` 选同类型最近可用文件，恢复到原文件名后重启。首次写入前没有旧版；无备份时可移走错误配置再启动并导入已知良好的导出文件 |
| 提示配置或原文件被修改 | 先导出草稿或另存当前序列，再重新加载最新文件、核对差异。不要直接覆盖另一个操作员的更改 |
| 不能保存或提示表头不匹配 | 核对表头、目录写权限、Excel 占用及校验面板。查看程序目录下的 `Logs/editor.log`（仅部分异常写入），反馈时附版本和复现步骤，先去除现场敏感数据 |

配置按程序目录共享，不按配方或工作表切换。升级或转移设备前单独备份 Config 和实际配方。回退时先退出应用，恢复旧程序及与它对应的配置副本；回退程序不会还原已经保存的 Excel。

## 4. 构建、验证与发布

在 Windows x64 上使用 PowerShell。需要 .NET 8 SDK 和 Windows Desktop 组件；安装包另需 Inno Setup（本次使用 7.1.0，包含 `Languages/ChineseSimplified.isl`）。首次还原需要 NuGet 源或完整的本地缓存。先退出正在使用对应输出目录的程序。

```powershell
dotnet restore ExcelSeqEditor.sln
dotnet test ExcelSeqEditor.sln -c Release --no-restore
dotnet build src/ExcelSeqEditor.App/ExcelSeqEditor.App.csproj -c Release --no-restore
```

普通构建位于 `src/ExcelSeqEditor.App/bin/Release/net8.0-windows/`，依赖 .NET 8 Desktop Runtime 及同目录文件，不能只拷走这个 EXE。测试使用 `tests/ExcelSeqEditor.Tests/Fixtures/Baseline.xlsx` 的副本。如果仓库旁有 `../Users/Method.xlsx`，测试会额外使用它作为参考表；独立检出则由内置定义生成临时参考表。切换测试来源请使用干净的构建目录，避免旧的 Method.xlsx 留在 bin。

运行发布脚本（将示例路径替换为本机 ISCC.exe；已加入 PATH 时可省略 -Iscc）：

```powershell
.\installer\build-release.ps1 -Version 1.1.1 -Iscc 'C:\Program Files (x86)\Inno Setup 7\ISCC.exe'
```

脚本先执行 win-x64 自包含单文件发布，再编译 `installer/ExcelSeqEditor.iss`，最后输出两个文件的 SHA-256。WPF 未启用裁剪。自包含 EXE 首次运行会解压本机库，需要用户临时目录可写。发布目录被 Git 忽略，推送源码不会发布二进制文件。

| 产物 | 用途 |
| --- | --- |
| `publish/portable/ExcelSeqEditor.exe` | 可单独复制的免安装程序。建议复制到新目录再做首次启动测试 |
| `publish/installer/ExcelSeqEditor-1.1.1-win-x64-Setup.exe` | 按用户安装，包含上述 EXE、README 和维护手册。当前脚本不签名 |

### 发布检查清单

1. 更改版本时统一脚本参数、默认版本及文档中的文件名。保持安装脚本 AppId 不变，才能识别已有安装。不要将安装清单改为递归复制整个目录。
2. 运行所有测试，检查 `git status` 和 `git diff --check`。只提交代码、必要的测试夹具、文档和脚本，不上传用户配方、实际配置、日志、证书或安装产物。
3. 在独立可写目录运行免安装版；在测试账户检查安装、开始菜单、桌面快捷方式及卸载。升级前后比对两个配置文件，确认不会覆盖。分发前按现场要求完成签名及校验。
4. 用副本验证：第 5 步移到第 2 步后序号连续；同表 Ctrl+C 后连续两次 Ctrl+V 应增加两行且逐次选中新行；跨表粘贴后公式引用正确；CAN 及 DOWrite 数量实时变化；删除工作表后另存、重开并核对 Main。
5. 使用仓库的 Baseline 样例副本，勾选 WakeUpTest、UDS、CANTest。按原步骤推算最终为 0 路，最后全断在 CANTest 第 124 步；模拟移除 5 条全断后应为 10 路，包括 WakeUpTest 第 12 步写入的 DO2 / CH3。用 `RelayReviewTests.cs` 检查跨表继承、指定卡清除和异常输入，用 `WindowTests.cs` 检查选择、搜索与定位相关界面。最后在 TestStand 测试环境核对参数字符串和限值读取结果。
