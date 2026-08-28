## Windows 便携版

本版本将 Windows 程序从 PyInstaller 单文件自解压模式改为文件夹模式，并以 ZIP 发布，以降低未签名、低下载量程序触发安全软件启发式误报的概率。

### 使用方法

1. 下载 `ppt-master-narration-wps-compilation-windows-x64-portable.zip`。
2. 完整解压 ZIP；不要只在压缩包预览窗口中运行程序。
3. 双击解压目录中的 `ppt-master-narration-wps-compilation.exe`。
4. 选择 PPTX 文件并点击“开始转换”。

程序离线运行，不会上传 PPTX。输出默认保存在原文件旁，文件名后增加 `-wps`。

### 安全说明

- 构建由公开的 GitHub Actions 工作流完成，未使用 UPX。
- 下载后可使用随附的 `.sha256` 文件核对 ZIP 完整性。
- 程序目前没有商业代码签名，因此 Windows 仍可能显示“未知发布者”。
- 如果安全软件报告恶意程序，请不要关闭防护或直接添加白名单，请提交 Issue 供维护者复核。
