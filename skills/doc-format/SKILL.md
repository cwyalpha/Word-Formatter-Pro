---
name: doc-format
description: 公文格式排版工具。将 doc/docx/wps/txt/md 文档按照公文排版习惯自动格式化，输出标准 docx。支持智能识别标题层级（一、/（一）/1./（1））、题目/副标题、附件格式化、图表标题识别、页面边距、页码、行距、字体字号、TXT/MD 空行模式、自定义配置和目录批量处理。支持从现有文档中提取排版格式。当用户需要排版公文、格式化文档、统一文档格式、调整字体字号行距边距时使用此技能。关键词：公文排版、文档格式化、字体设置、标题层级、格式统一、排版工具。
---

# doc-format — 公文格式排版工具

使用 `scripts/wfp_cli.py` 将文档按公文排版规则格式化为标准 `.docx`。原始文件不原地修改，Word/WPS 类文档会先复制或转换到临时副本，再执行排版。

## 核心能力

- 支持 `.docx`、`.doc`、`.wps`、`.txt`、`.md`。
- 支持单文件、多文件、重复 `-i`、位置参数输入，以及一个或多个目录；目录输入默认递归扫描，输出目录保留原结构。
- 自动识别题目、副标题、四级标题、二级标题段内正文、图/表标题、附件标识。
- 行距支持默认磅值模式和 Word 倍数模式；段落缩进支持厘米和字符两种单位。
- 可选题目/一级标题/二级标题强制加粗、表格内容自动调整、数字和字母单独字体、符号标准化。
- TXT/MD 支持三种空行模式：不改动任何空行；删除单个空行，多个空行保留至 1 个空行；保留单个空行，多个空行保留至 1 个空行。
- TXT/MD 中手写数字编号（如 `1.`、`1.2.3`）按源文档保留，不自动递增重排。
- 支持自动读取当前目录 `wfp_config.json`、指定 JSON 配置文件、内联 JSON、`--set key=value` 和便利开关覆盖配置。

## 按公文样本提取配置（实验性）

用户要求“读取这份文件的格式”“按这几份公文的常用格式排版”或“制作单位配置”时，先区分参考样本与待排版文件。可使用一份或多份同类 DOCX，也可使用本机转换器支持的 DOC、WPS。TXT 和 Markdown 可作为排版输入，不能提供 Word 页面和字体样式。

```bash
python scripts/wfp_cli.py extract-config "参考通知.docx" "参考方案.wps" -o "单位模板.json" -v
python scripts/wfp_cli.py format "待排版.docx" --config "单位模板.json" -o "排版结果.docx"
```

1. 只要求提取时，完成第一步后交付配置并摘要列出主要格式。避免覆盖原件、已有配置或默认文件。如需从指定基础配置补齐缺项，在第一步加 `--config 基础配置.json`。
2. 读取标准错误中的统计。每份去重样本每项最多一票，缺项不计票。多份有效样本至少两票且严格过半才自动采用，只有一份有效样本时采用其可靠结果。投票相持、样本不足和异常缩进等需复核的项沿用基础配置。所有样本失败时停止，勿复用旧的同名文件。
3. 需要按样本排版时，按第二步生成输出副本。用户明确指定的格式优先，可在第二步加 `--set`。表格调整、独立数字字母字体、落款等功能开关沿用配置。对照原文复核发文字号与主标题、段内标题、缩进、页码、附件和表格。报告涉及关键项的冲突、默认回退和旧格式转换风险。

## 使用前检查

1. 确认脚本路径：脚本位于本 Skill 目录下的 `scripts/wfp_cli.py`。如果当前工作目录不是 Skill 目录，使用 `SKILL.md` 所在目录推导脚本绝对路径，或先 `cd` 到 Skill 目录。
2. 检查输入：如果用户没有给出文件或目录，请先要求提供输入路径；告知支持 `.docx/.doc/.wps/.txt/.md`，目录默认递归处理。
3. 检查配置：CLI 会自动读取当前工作目录的 `wfp_config.json`。如果用户指定 `--config` 或明确给出配置文件，使用用户指定配置；否则说明将使用当前目录配置或内置默认配置。
4. 检查转换条件：Windows 处理 `.doc/.wps` 时优先使用 WPS/Word 和 pywin32；macOS/Kylin/Linux 或 COM 不可用时，CLI 会尝试调用 LibreOffice `soffice` 转为 `.docx`。如果未安装 LibreOffice，旧格式文件会记录为跳过，继续处理 `.docx/.txt/.md`；如用户必须处理旧格式，再提示安装 LibreOffice、用 `--soffice` 指定路径，或先另存为 `.docx`。

## 常用命令

```bash
# 单文件
python scripts/wfp_cli.py format -i report.docx

# 指定输出文件
python scripts/wfp_cli.py format -i report.docx -o report_final.docx

# 目录批量处理，默认递归并保留目录结构
python scripts/wfp_cli.py format -i ./documents -o ./documents_formatted

# 多文件
python scripts/wfp_cli.py format -i a.docx -i b.txt c.md -o ./formatted_output

# 目录批量处理，只处理当前目录
python scripts/wfp_cli.py format -i ./documents -o ./documents_formatted --no-recursive

# 使用自定义配置
python scripts/wfp_cli.py format -i input.docx --config ./wfp_config.json

# macOS/Kylin/Linux 或 COM 不可用时，可指定 soffice 处理 .doc/.wps 转换
python scripts/wfp_cli.py format -i old.doc --soffice /Applications/LibreOffice.app/Contents/MacOS/soffice

# 临时覆盖配置
python scripts/wfp_cli.py format -i input.docx --set body_size=12 --enable-table-formatting

# 正文行距改为 1.5 倍
python scripts/wfp_cli.py format -i input.docx --set line_spacing_unit=multiple --set line_spacing_multiple=1.5

# 段落缩进改为字符单位
python scripts/wfp_cli.py format -i input.docx --set paragraph_indent_unit=chars --set left_indent_chars=0 --set right_indent_chars=0 --set first_line_indent_chars=2

# 内联 JSON 覆盖配置
python scripts/wfp_cli.py format -i input.docx --config-json "{\"force_a4\": true, \"line_spacing\": 30}"

# TXT/MD 文件转换
python scripts/wfp_cli.py format -i draft.md 

# 查看默认配置
python scripts/wfp_cli.py show-config

# 保存默认配置模板
python scripts/wfp_cli.py save-config

# 显示 LibreOffice 安装提示
python scripts/wfp_cli.py install-help

# 运行内置单元测试
python scripts/wfp_cli.py test
```

## 配置处理流程

当用户要求调整字体、字号、边距、行距、表格、符号等配置时：

1. 运行 `show-config` 了解当前配置来源和值。
2. 将用户自然语言需求映射到配置字段。
3. 用 `save-config --set ...` 或便利开关保存到当前目录 `wfp_config.json`，或保存到用户指定路径。
4. 再运行 `format` 处理文档。

用户只要求一次性临时调整时，可用 `--config-json` 或 `--set` 直接运行 `format`。

行距字段默认使用磅值：正文 `line_spacing`、题目 `title_line_spacing`、副标题 `subtitle_line_spacing`、表格 `table_line_spacing`。如需倍数行距，将对应 `*_line_spacing_unit` 设为 `multiple`，并设置对应 `*_line_spacing_multiple`；倍数默认 `1.0`。

段落缩进默认使用厘米：`paragraph_indent_unit=cm` 时读取 `left_indent_cm/right_indent_cm`。如需按字符缩进，设为 `paragraph_indent_unit=chars`，并使用 `left_indent_chars/right_indent_chars/first_line_indent_chars`。

## 输出行为

- 成功生成的 `.docx` 绝对路径写入 stdout。
- 详细日志仅在使用 `-v/--verbose` 时写入 stderr。
- 退出码 `0` 表示没有失败；macOS/Kylin/Linux 未安装 LibreOffice 导致的 `.doc/.wps` 跳过会写入 stderr，但不会阻止其他文件处理。非 `0` 表示没有找到可处理文件或至少一个文件失败。
- 目录处理中单个文件失败不会阻止后续文件继续处理。
- 处理失败时，最终回复应说明失败文件和错误原因。

## 智能缩进与 AI 复核

默认使用智能缩进（`first_line_indent_mode=smart`），首行默认 2 字符。用户明确要求保留原有顶格时使用 `preserve`，要求抬头也缩进时使用 `all`。使用 `--set first_line_indent_chars=0` 可取消普通正文的首行缩进。

使用智能模式后，建议 AI 对照原文和输出抽查以下位置。可以通过 `-v` 查看段落判定日志，读取 DOCX 段落属性时还要考虑继承样式、字符单位和悬挂缩进。

- 主文和各附件开头的主送机关、讲话称谓是否保留原有顶格或缩进，跨段抬头有无漏识别。
- 正文、无标点短段和四级小标题是否按配置缩进。确认“现将有关事项通知如下：”等引导语没有被当作抬头。
- 居中和右对齐段落、附件清单续项、落款、日期、特殊列表是否保留了预期布局。

发现可疑段落时，指出文件、段落位置和建议，避免整篇强制覆盖。若只能检查 XML 或无法预览，说明检查范围，不声称已验证渲染效果。复核在当前环境进行，无需把文档上传到第三方服务。

## 落款的 AI 复核与局部修正

- 针对每份主文、独立文稿和附件正文，对照原文检查署名和日期。结合文末位置、附注、抄送、印发信息、附件分界及 `-v` 日志判断漏判。区分正文日期、文首作者日期与成文日期。
- 未开启专项排版且用户没有要求调整时，只报告疑点、文件和位置。用户明确要求调整落款或已启用专项排版时，可在用户指定的处理范围内，对高置信度漏判的单一机关和独立静态日期，仅在输出副本上做局部修正。遵循用户选定的排法、间距和日期规范化选项，并报告调整位置及修改内容。
- 盖章类型不明、联合署名、个人签名、同段署名日期、图片印章、动态日期域、修订或复杂表格均保留原样，提示用户复核。不得增删或改写机关名称、改变日期含义、添加、识别或移动印章。
- 修正后逐项核对原始文字、图片、超链接与其他关系、分页和分节。使用实际渲染检查署名和日期相对位置、是否同页、是否与正文重叠。无法渲染时说明限制，并请用户在 Word/WPS 检查。

## 完成后必读

每次完成格式化后，都要提醒用户打开输出文件抽查题目、副标题、标题层级、附件、图/表标题、页码和表格。

如果处理过 `.doc/.wps` 或 Word/WPS 类文档，尤其要检查自动编号。自动编号未能确认转换成功时，编号文本、段落缩进、字体字号可能没有正常格式化；如果编号无法单独选中，说明可能仍是 Word/WPS 自动编号，必要时请将其转为手写文本编号后重新运行工具。

表格内容自动调整、符号标准化属于更容易影响版面的增强项，重要文件建议在副本上检查效果。

## Reference Files

- 需要完整命令格式、参数说明、更多命令示例时，读取 `references/cli-reference.md`。
- 需要把用户配置需求映射到字段、查看字号对照时，读取 `references/config-reference.md`。
- 需要说明默认排版规则、标题识别、页面段落、TXT/MD、表格和附件规则时，读取 `references/formatting-rules.md`。

## Agent 使用准则

1. 没有输入时不要直接运行 `format`。
2. 用户询问配置时运行 `show-config`，不要凭记忆列配置。
3. 用户提出配置修改时，优先保存配置，再用该配置处理文档。
4. 用户只要求一次性临时调整时，可用 `--config-json` 或 `--set` 直接运行 `format`。
5. 目录输入默认递归；只有用户明确要求“只处理当前目录”时才加 `--no-recursive`。
6. macOS/Kylin/Linux 或 COM 不可用环境下，可以处理 `.doc/.wps` 的前提是 LibreOffice `soffice` 可用；LibreOffice 不可用时旧格式会跳过，不要承诺可转换自动编号。
7. 处理结束后必须提示用户检查自动编号所在标题和段落的转换效果，并提醒用户如启用了表格内容自动调整、数字和字母单独字体、符号标准化，应重点抽查版面。
