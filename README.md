# ExcelSeqEditor · 测试序列编辑器

在 Windows 上编辑供 TestStand 读取的 `TestSeq.xlsx`。可以拖动步骤、按表单填写参数、查看继电器信号并在保存前校验序列。程序直接读写工作簿，不依赖本机 Excel，也不执行测试或控制设备。

> 首次使用建议先**另存为**，在副本上检查结果。程序没有撤销功能，覆盖保存 Excel 时不会生成备份。不同配方下的工作簿可以同名，保存前请核对确认框中的完整路径。

## 选择运行方式

以下为 Windows x64 发布产物，均自带 .NET 运行环境。源码仓库不包含二进制发布目录。

| 方式 | 文件 | 使用说明 |
| --- | --- | --- |
| 安装版 | `publish/installer/ExcelSeqEditor-1.0.0-win-x64-Setup.exe` | 中文向导，默认安装至 `%LOCALAPPDATA%\Programs\ExcelSeqEditor`，可创建桌面快捷方式 |
| 免安装版 | `publish/portable/ExcelSeqEditor.exe` | 将 EXE 放在可写的独立目录后双击运行。第一次运行会在旁边创建配置 |

两个目录各用自己的配置，不会自动同步。已有现场配置的用户可按下文迁移。更新安装版前请保存工作并关闭程序。可从 Windows“已安装的应用”卸载；用户生成的配置、备份和日志不会随程序删除。

## 第一次编辑

1. 用 **文件 → 打开 Excel** 或拖入已有的 `.xlsx`。工作簿必须有 `Main` 及其中引用的步骤表。也可以把工作簿路径作为程序的第一个命令行参数。
2. 左侧选择工作表。右键可新建、编辑、复制、移动或删除。按住 Ctrl 或 Shift 多选后可批量启停工作表，不会修改各步骤的启用状态。新建和复制的工作表默认禁用。
3. 从右侧搜索 Method，拖到中间的蓝色插入线处。也可双击 Method 插入到选中步骤下方。拖动已有步骤的行号或文字可排序，按 Esc 取消拖动。
4. 下方“步骤设置”编辑名称、标志和参数。“编辑原文”用于直接修改 `InputParameter`；“返回表单”要求参数可被当前定义解析。“限值与测量”设置比较方式、上下限和单位。
5. 运行 **工具 → 序列校验**，双击校验结果定位。错误阻止保存，提醒允许保存。保存时再次核对目标文件、编号策略和待删除的表。

界面 `#` 从 1 开始，始终表示当前顺序。保存时默认按每张步骤表从 0 重排 Excel 的 `Index`。若勾选“文件 → 保留原 Index”，请自行核对新增、复制后的空号与重号。删除工作表并保存会同时移除实际工作表和 Main 中的对应记录，至少须保留一张测试表。

快捷键：`Ctrl+O` 打开，`Ctrl+S` 保存，`Ctrl+Shift+S` 另存为。步骤列表获得焦点时，`Ctrl+C` / `Ctrl+V` 可跨工作表复制并粘贴到所选行下方，`Ctrl+D` 复制当前行，`Alt+↑/↓` 移动，`Delete` 删除。

## 常用输入

| 内容 | 示例与规则 |
| --- | --- |
| CAN 报文 | Data 框中输入 `A5 00 01 FF`，表单自动补方括号。普通 CAN 显示 `4 / 8 字节`，CAN FD 和 CAN FD+BRS 显示 `4 / 64 字节`。只有完整的两位十六进制数计入字节数 |
| CANClose | 只填写 `CAN2`，不要写 `Module=CAN2`。CANOpen 使用键值对 |
| DOWrite | `Module=DO2|CH=[2 12]|Val=[1 0]` 表示 CH2 置 1、CH12 置 0。按顺序配对，两个数组数量必须相等。已映射时可直接“选择信号”，查看总路数及置 1、置 0 数量 |
| 限值 | 例如 N12 为规格值 `2.1`，L12 填 `=N12-0.5`，结果为 `1.6`。保存时写入公式和计算结果，供 TestStand 读取结果。单位可为空 |

数组用半角空格分隔；原文模式需要保留方括号和键名。实时统计只辅助核对数量，不代替序列校验。启用步骤必须填写 StepType，禁用步骤允许留空；未知 Method 会提醒，重复步骤名允许保留。

## 自定义 Method 和继电器

- **工具 → Method 管理**：新增、复制或导入 Excel / JSON。Excel 的首张表从 A 列开始为 `StepType`、`InputParameter`（或 `InputParam`）、说明。导入默认仅选新增项，勾选同名项会替换定义。核对参数类型、顺序、默认值和导出预览，再点“保存并应用”。新增普通 Method 无需重新编译，实际名称和参数仍要与 TestStand 程序一致。
- **工具 → 继电器工站管理**：导入包含 `SigName`、`DO_Module`、`DO_Num` 的 Excel 或已导出的 JSON。确认工站、实际 DO 卡和通道后保存。每张 DO 卡只能归属一个工站；不同配方按 DO 卡号和通道匹配，不按文件名切换。增加卡号后还需检查 DOWrite 的 Module 可选值。

配置存放在 **EXE 所在目录**，不是配方目录。首次启动使用内置 Method，继电器映射初始为空。更换电脑或运行方式时：

1. 关闭源程序和目标程序。先保留目标目录原配置，避免丢失其自定义项。
2. 将原来的 `Config/Methods.json` 和 `Config/RelayMap.json`（如有）复制到新 EXE 旁的 `Config` 文件夹。若只想合并部分定义，请改用上述管理窗口导入。
3. 重启后核对一个 CAN 步骤和一个 DOWrite 步骤。配置更新前的旧版本保存在 `Config/Backup`，这不是 Excel 备份。

## 从源码运行

在 Windows 上安装 .NET 8 SDK（含 Windows Desktop 组件），在仓库根目录执行：

```powershell
dotnet test ExcelSeqEditor.sln -c Release
dotnet run --project src/ExcelSeqEditor.App/ExcelSeqEditor.App.csproj -c Release
```

项目结构、工作簿规范、配置扩展、故障处理和安装包构建见 [维护手册](docs/MAINTENANCE.md)。
