# Excel Case Preview

在 Windows 桌面 Excel 中选中一条测试用例，右侧窗格显示对应的录屏、批注截图或测试回执。用例表维持正常行高，筛选和排序后仍按编号查找材料。

## 使用

1. 在装有 64 位桌面 Excel 的 Windows 上，使用 PowerShell 在仓库根目录执行 `./desktop/build.ps1`。需要 .NET Framework 4.8 和 Office 互操作程序集。构建只生成文件。
2. 保存并关闭 Excel。将 `desktop/dist` 下的文件放在一起，在 Windows 文件资源管理器里双击 `CaseLensSetup.exe` 并确认安装。仅注册到当前 Windows 用户。关闭 Excel 后再次运行同一安装程序即可卸载。升级前请使用原安装包卸载旧版。
3. 从资源管理器直接打开按[工作簿格式](docs/format.md)制作的 .xlsx，选中用例行的文字单元格。动图自动播放，截图可翻页或轮播。点击画面放大，按 Esc 返回。
4. 点右侧窗格的关闭按钮后，在当前工作簿窗口内换行、筛选或切换工作表都不会主动展开。双击 B 列的用例编号可重新打开，再次双击可收起。关闭文件再打开时恢复默认预览。

如果没有预览，请先在 Excel 的「文件 → 选项 → 加载项 → 管理 COM 加载项 → 转到」检查“用例预览”是否已启用。安装或升级后需保存工作并完全退出 Excel 再重新打开。

在 Windows 桌面 Excel 的表格区域，按住 Ctrl 和 Shift 再转动滚轮可[横向滚动](https://support.microsoft.com/en-us/accessibility/excel/keyboard-shortcuts-in-excel)。加载项不拦截键盘和鼠标消息。

从带应用包标识的宿主直接运行安装程序时，Windows 可能隔离加载项文件和注册表。安装程序会提示改用资源管理器。构建后可用 `./desktop/tests/Test-PanePreference.ps1` 测试窗格关闭和重新打开的状态，不会启动 Excel 或安装插件。

## 归档

归档只需一个 .xlsx 文件。没有加载项时仍可使用静态截图和普通单元格。请保留用例编号和隐藏的“演示资源”工作表。转为 CSV 或只复制一个工作表会丢失关联材料。

加载项仅读取工作簿中的用例和媒体，在本地校验并显示。隐藏表中的材料可被文件持有人读取，请在分发前检查敏感信息。仓库不包含任何实际项目工作簿。未签名安装包如受组织策略限制，请联系管理员审核。

已在 64 位 Windows 桌面 Excel 2024 验证。未验证 WPS、Mac 和网页版。

[MIT License](LICENSE)
