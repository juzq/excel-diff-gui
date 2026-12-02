# Excel 对比与合并

在 Windows 上打开两份 .xlsx 查看差异并直接合并。程序默认最大化，完整发布目录中的 **ExcelDiff.exe** 可直接运行。请一起保留该目录内的 DLL 和运行时文件。

## 独立使用

1. 在起始页选择两份工作簿，或把两份 .xlsx 拖进窗口。当前窗口也可按 Ctrl+O 选择两份文件。
2. 左侧默认仅显示有变化的工作表，取消勾选「仅变化」可查看全部。表头显示各版本实际的 Excel 列字母，第一列显示各自的 Excel 行号。使用「内容差异」「顺序变化」「主键问题」筛选，按 F7 / Shift+F7 跳到下一处或上一处。
3. 如果表头不准确、存在重名列或需要联合主键，打开「表头、主键与列配对…」。把列写成 A, B 即可选联合主键。工作表改名时先在左侧点「配对…」。行键设置保存在本机。
4. 在提供内容的一侧右键。右键单元格、列标题、行号或表格左上角的「行号」表头，分别合并单元格、整列、整行或整张工作表。选择「合并……到左侧/右侧」后立即写入目标侧文件。若该位置在来源侧缺少整行、整列或工作表，菜单会注明目标侧将被删除。
5. 右上角「撤销」与「恢复」按当前会话的操作顺序写回文件。可连续撤销到打开本次比较时的状态。撤销后执行新的合并会清除后续恢复记录。快捷键为 Ctrl+Z 和 Ctrl+Y。

## TortoiseSVN

运行 [安装.bat](./安装.bat) 会显示按当前发布位置生成的两个命令。有 TortoiseSVN 时会打开其设置。将命令填入 **外部程序 → 差异查看器 / 合并工具 → 高级**，分别新增或更新 **.xlsx** 专用项。

```text
"C:\Tools\ExcelDiff\ExcelDiff.exe" diff --left %base --right %mine
"C:\Tools\ExcelDiff\ExcelDiff.exe" merge --base %base --mine %mine --theirs %theirs --output %merged
```

- 将示例中的可执行文件路径替换为实际发布位置。占位符原样填写，TortoiseSVN 会为实际文件路径生成引号。
- 历史比较通过两个版本直接打开。svn 临时文件即使带 .tmp 或修订后缀，也按包内容识别。已配置老入口的调用方仍可用 `excel_diff.bat "左文件" "右文件"`。
- 工作副本的「编辑冲突」需要 TortoiseSVN 实际提供原版、我方、对方和写回路径。共同原版用于判断冲突和展示原值。通过右键明确选择要合并的范围，写入左侧时使用客户端指定的目标。窗口在写入后保持打开，可继续处理或撤销。
- 关闭时，客户端指定的目标有已应用的写入且未发现剩余冲突，程序返回 0。实测 TortoiseSVN 1.14.9 在写回后仍保留冲突状态，检查结果后可在客户端标记已解决。

## 源码构建

需要 Windows x64 和 .NET 10 SDK。清理工作区时可以删除 `tmp`，其中保存项目中间文件和测试输出。

```powershell
dotnet test .\ExcelDiff.slnx
dotnet publish .\src\ExcelDiff.App -c Release -r win-x64 --self-contained true -o .\release
```

真实配置表用例可以通过环境变量 `EXCELDIFF_REAL_MINE` 和 `EXCELDIFF_REAL_THEIRS` 指定输入。验收结果见 [首版验收记录](./首版验收记录.md)。
