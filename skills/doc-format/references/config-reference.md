# Config Reference

## 从已有文档生成配置

`extract-config` 生成与 `format --config` 兼容的完整 JSON。未确定的选项使用指定基础配置，未指定时读取当前目录的 `wfp_config.json`，其余使用内置默认。桌面版“保存为默认”的文件不会自动用于 CLI。

提取时将行距单位与对应数值、左右缩进与其单位作为一组。超过 4 字符的首行缩进需人工复核，CLI 不自动采纳。样本可以提供表格和西文字体值，是否使用仍由 `enable_table_formatting`、`use_custom_english_font` 控制。详见 [提取示例](cli-reference.md)。

## 根据用户需求修改配置

当用户要求调整字体、字号、边距、行距、表格、符号等配置时：

1. 运行 `show-config` 了解默认配置字段和值。
2. 将用户自然语言需求映射到配置字段。
3. 使用 `save-config --set ...` 或便利开关保存到当前目录 `wfp_config.json`，或保存到用户指定路径。
4. 使用 `format` 处理文档；CLI 会自动读取当前目录的 `wfp_config.json`。

用户只要求一次性临时调整时，可用 `--config-json` 或 `--set` 直接运行 `format`。

## 常见自然语言到配置字段

| 用户需求 | 配置字段或命令 |
|---|---|
| 正文字体改为宋体 | `--set body_font=宋体` |
| 正文字号改为小四 | `--set body_size=12` |
| 题目字体改为华文中宋 | `--set title_font=华文中宋` |
| 题目字号改为小二 | `--set title_size=18` |
| 一级标题字体改为黑体 | `--set h1_font=黑体` |
| 二级标题字体改为楷体 | `--set h2_font=楷体` |
| 三级标题用黑体三号、加粗 | `--set h3_font=黑体 --set h3_size=16 --set h3_bold=bold` |
| 三级标题恢复跟随正文，保留原加粗 | `--set h3_font=inherit --set h3_size=inherit --set h3_bold=preserve` |
| 三级标题强制不加粗 | `--set h3_bold=normal` |
| 仅加粗“一是”“二是”等序词 | `--set enumeration_bold_mode=marker` |
| 加粗短引领句，或关闭分项加粗 | `--set enumeration_bold_mode=lead`，默认 `off` |
| 单机关落款按盖章排法 | `--set enable_signature_formatting=true --set signature_layout=sealed` |
| 单机关落款按不盖章排法 | `--set enable_signature_formatting=true --set signature_layout=unsealed` |
| 启用落款排版后同时处理附件正文 | `--set signature_include_attachments=true` |
| 启用落款排版后规范静态日期 | `--set signature_normalize_date=true` |
| 落款段前自定义 12 磅 | `--set signature_before_spacing_mode=custom --set signature_before_spacing=12 --set signature_before_spacing_unit=pt` |
| 页码字体改为 Times New Roman | `--set page_number_font="Times New Roman"` |
| 正文行距改为 30 磅 | `--set line_spacing=30` |
| 正文行距改为 1.5 倍 | `--set line_spacing_unit=multiple --set line_spacing_multiple=1.5` |
| 题目行距改为 33 磅 | `--set title_line_spacing=33` |
| 题目行距改为 1 倍 | `--set title_line_spacing_unit=multiple --set title_line_spacing_multiple=1.0` |
| 副标题行距改为 33 磅 | `--set subtitle_line_spacing=33` |
| 缩进改为字符单位，首行 2 字符 | `--set paragraph_indent_unit=chars --set first_line_indent_chars=2` |
| 正文左右缩进各 1 字符 | `--set paragraph_indent_unit=chars --set left_indent_chars=1 --set right_indent_chars=1` |
| 题目强制加粗 | `--set title_bold=true` |
| 一级/二级标题强制加粗 | `--set h1_bold=true --set h2_bold=true` |
| 强制 A4 | `--set force_a4=true` |
| 不设置大纲级别 | `--set set_outline=false` |
| 不启用附件格式化 | `--set enable_attachment_formatting=false` |
| 启用表格内容自动调整 | `--enable-table-formatting` |
| 启用表格智能对齐 | `--set table_smart_align=true` |
| 数字和字母使用 Times New Roman | `--enable-custom-english-font --english-font "Times New Roman"` |
| 启用符号标准化 | `--normalize-punctuation` |
| TXT/MD 不改动任何空行 | `--set blank_line_mode="不改动任何空行"` |
| TXT/MD 删除单个空行，多个空行保留至 1 个 | `--set blank_line_mode="删除单个空行，多个空行保留至1个空行"` |
| TXT/MD 保留单个空行，多个空行保留至 1 个 | `--set blank_line_mode="保留单个空行，多个空行保留至1个空行"` |

旧配置中的 `remove_blank_lines` 仍可读取；如未提供 `blank_line_mode`，CLI 会按旧字段映射到新的 TXT/MD 空行模式。

行距默认沿用旧版磅值模式：`line_spacing_unit/title_line_spacing_unit/subtitle_line_spacing_unit/table_line_spacing_unit` 默认为 `pt`。切换为 `multiple` 后，对应的 `*_line_spacing_multiple` 默认按 `1.0` 单倍行距解释。

`first_line_indent_mode` 支持 `smart`（默认，自动保护抬头）、`preserve`（保留 Word 原有顶格）、`all`（普通段落含抬头全部缩进）。`first_line_indent_chars` 独立于左右缩进单位，设为 0 时显式取消首行缩进。示例为 `--set first_line_indent_mode=smart --set first_line_indent_chars=2`。

段落缩进默认沿用旧版厘米模式：`paragraph_indent_unit=cm` 时读取 `left_indent_cm/right_indent_cm`。需要字符单位时改为 `chars`，并设置 `left_indent_chars/right_indent_chars/first_line_indent_chars`，其中首行缩进默认 2 字符。

## 常用字号对照

| 字号名称 | pt 值 |
|---|---:|
| 一号 | 26 |
| 小一 | 24 |
| 二号 | 22 |
| 小二 | 18 |
| 三号 | 16 |
| 小三 | 15 |
| 四号 | 14 |
| 小四 | 12 |
| 五号 | 10.5 |
| 小五 | 9 |

## 配置文件示例

```json
{
    "body_font": "宋体",
    "body_size": 12,
    "line_spacing_unit": "multiple",
    "line_spacing_multiple": 1.5,
    "paragraph_indent_unit": "chars",
    "first_line_indent_chars": 2,
    "force_a4": true,
    "enable_table_formatting": true,
    "use_custom_english_font": true,
    "english_font": "Times New Roman",
    "normalize_punctuation": true,
    "blank_line_mode": "删除单个空行，多个空行保留至1个空行"
}
```

配置文件不需要包含所有字段；只写需要覆盖默认值的字段即可。若使用 `save-config` 导出的完整模板，可直接在模板中修改对应值。

## 使用配置处理文档

```bash
# 保存配置到当前目录 wfp_config.json
python scripts/wfp_cli.py save-config \
  --set body_font=宋体 \
  --set body_size=12 \
  --set line_spacing_unit=multiple \
  --set line_spacing_multiple=1.5 \
  --enable-table-formatting \
  --english-font "Times New Roman" \
  --normalize-punctuation

# 使用当前目录自动配置
python scripts/wfp_cli.py format -i ./documents -o ./documents_formatted

# 使用指定配置文件
python scripts/wfp_cli.py format -i input.docx --config ./wfp_config.json

# 使用内联 JSON 临时覆盖
python scripts/wfp_cli.py format -i input.docx --config-json "{\"force_a4\": true, \"line_spacing_unit\": \"multiple\", \"line_spacing_multiple\": 1.5}"

# 使用 --set 临时覆盖
python scripts/wfp_cli.py format -i input.docx --set force_a4=true --set title_size=18
```
