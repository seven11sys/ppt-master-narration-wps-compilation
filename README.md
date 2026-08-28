# WPS PPTX Narration Compatibility

一个离线的 Codex Skill，用于修复ppt-master生成的带旁白音频的 PPTX 在 WPS 演示中不能随页面自动播放的问题。

它只处理旁白自动播放，不处理字体替换、版式偏移、动画速度或其他 PowerPoint/WPS 兼容差异。输入文件不会被覆盖，默认在同一目录输出 `<文件名>-wps.pptx`。

## Windows 便携版

普通用户可从 [最新 Release](https://github.com/seven11sys/ppt-master-narration-wps-compilation/releases/latest) 下载 `ppt-master-narration-wps-compilation-windows-x64-portable.zip`。完整解压后，双击文件夹内的 `ppt-master-narration-wps-compilation.exe`，选择 PPTX，再点击“开始转换”即可；无需安装 Python。

Release 同时提供 `.sha256` 文件用于校验下载内容。程序目前没有商业代码签名，Windows 可能显示“未知发布者”。如果安全软件报告恶意程序，请不要关闭防护或直接添加白名单；请在 Issue 中附上版本、检测名称和文件 SHA-256，等待复核。

## 使用

```bash
python3 skills/wps-pptx-narration/scripts/convert_wps_narration.py input.pptx
```

仅检查、不写入文件：

```bash
python3 skills/wps-pptx-narration/scripts/convert_wps_narration.py input.pptx --check
```

指定输出文件：

```bash
python3 skills/wps-pptx-narration/scripts/convert_wps_narration.py input.pptx -o output.pptx
```

转换器仅使用 Python 标准库，不要求安装 PowerPoint、WPS 或第三方 Python 包。

## Skill

Skill 入口位于 [`skills/wps-pptx-narration/SKILL.md`](skills/wps-pptx-narration/SKILL.md)。转换脚本也可以脱离 Codex 单独运行。

## 验证依据

现有动画页面的转换结构来自生成原版与 WPS 手工修改版的逐页 OOXML 对比，而不是直接照搬原仓库实现。详细依据、与上游方案的差别和已知限制见 [`implementation-notes.md`](skills/wps-pptx-narration/references/implementation-notes.md)。

`example/` 被 Git 忽略，因为 PPTX 样例可能包含非公开幻灯片内容和旁白音频。完整样例回归仅在本地存在该目录时运行；不依赖样例的合成测试仍可独立运行。

## 测试

```bash
PYTHONPYCACHEPREFIX=/tmp/wps-pptx-narration-pycache \
python3 -m unittest discover \
  -s skills/wps-pptx-narration/tests -v
```

## 第三方来源

WPS 音频时间轴方案参考并改编自 PPT Master。再发布或封装可执行程序时需保留 [`THIRD_PARTY_NOTICES.md`](skills/wps-pptx-narration/THIRD_PARTY_NOTICES.md)。
