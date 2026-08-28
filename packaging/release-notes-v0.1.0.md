# Windows GUI v0.1.0

首个 Windows 可执行版本。

## 使用方法

1. 下载 `ppt-master-narration-wps-compilation.exe`。
2. 双击运行，点击“选择文件…”并选择带旁白的 `.pptx`。
3. 点击“开始转换”。程序默认在原文件旁生成 `原文件名-wps.pptx`。

## 特性

- 单文件 Windows EXE，无需安装 Python、PowerPoint 或 WPS。
- 完全离线处理，不上传 PPTX。
- 不覆盖原文件；输出已存在时会先询问。
- 只修复旁白音频在 WPS 中的自动播放，不处理字体、版式或全部动画兼容差异。

Release 同时提供 SHA-256 校验文件和第三方许可声明。
