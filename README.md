# Word 文档智能排版工具（Word-Formatter-Pro）

批量排版公文、报告和日常文档，统一标题、字体、行距、缩进和页边距。支持直接套用已有公文的格式，生成新的 `.docx` 文件，保留原件。

**[GitHub 下载](https://github.com/cwyalpha/Word-Formatter-Pro/releases)** · **[Gitee 下载](https://gitee.com/cwyalpha/Word-Formatter-Pro/releases)**

![软件截图](https://raw.githubusercontent.com/cwyalpha/Word-Formatter-Pro/main/screenshot.png)

## 快速上手

| 系统 | 运行方式 |
| --- | --- |
| Windows | 双击 `.exe` |
| macOS（Apple 芯片） | 解压 `macOS-arm64.app.zip`，打开 `.app` |
| 统信 UOS / 银河麒麟 | 选择对应架构的 `.AppImage`，授予执行权限后运行 |

1. 拖入文件或文件夹，也可以直接粘贴文本。
2. 使用默认公文格式，或在右侧调整排版选项。
3. 点击 **开始排版**，选择输出位置。

支持 `.docx`、`.txt` 和 `.md`。处理 `.doc`、`.wps` 需要转换工具，Windows 可用 WPS 或 Word，macOS 和 Linux 可用 LibreOffice。

## 套用样本文档格式（实验性）

点击 **从样本文档提取格式**，选择一份或多份同类公文。在预览中勾选要采用的格式，点击 **应用配置**。常用格式可保存为 JSON 模板，方便下次复用。

应用前请先保存当前设置。未勾选的项目会采用默认值。

[命令行用法](skills/doc-format/references/cli-reference.md) · [Skill](skills/doc-format/SKILL.md) · [MIT 许可证](LICENSE)

## Star History

<a href="https://www.star-history.com/?repos=cwyalpha%2Fword-formatter-pro&type=date&legend=top-left">
 <picture>
   <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/chart?repos=cwyalpha/word-formatter-pro&type=date&theme=dark&legend=top-left" />
   <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/chart?repos=cwyalpha/word-formatter-pro&type=date&legend=top-left" />
   <img alt="Star History Chart" src="https://api.star-history.com/chart?repos=cwyalpha/word-formatter-pro&type=date&legend=top-left" />
 </picture>
</a>
