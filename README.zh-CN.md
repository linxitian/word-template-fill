# Word Template Fill · 沿用 Word 模板排版

[English](README.md) · **简体中文**

把 Word 空表、报告模板或一份排好版的范文交给 Codex，再附上素材或初稿。**Word Template Fill** 会沿用原有格式，另存一份可编辑的 DOCX。固定栏位留在原处，正文可以按新内容增减段落、自然分页。

| 原始模板 | 填写结果 |
| :---: | :---: |
| ![观鸟调查空表，含调查地点、现场观察提示和一行示例数据](docs/template-zh.png) | ![柳塘湿地调查记录，正文写成两段，表格扩展为三行鸟类记录](docs/filled-zh.png) |

这份虚构的观鸟记录把一段提示文字换成了两段观察笔记，表格也从一行数据扩到了三行。两张整页预览均由 LibreOffice 导出。你可以用仓库里的文件[复现这个示例](#复现示例)。

## 在 Codex 中使用

附上模板和素材，告诉 Codex 哪些内容可以改、哪些区域需要保留。下载这份[空白调查表](examples/bird-survey-zh.docx)后，就可以这样试。

> 请用 `$word-template-fill` 填写附件中的观鸟调查表。2026 年 5 月 16 日清晨，柳塘湿地，阴。东岸浅滩有 12 只绿头鸭在芦苇丛中觅食，溢洪道旁站着 1 只苍鹭，另有 6 只家燕贴着开阔水面低飞。现场观察写成两段，每个鸟种在表格中占一行，保留页脚，另存为新的 DOCX。

| 使用场景 | 处理方式 |
| --- | --- |
| 填写表单 | 逐处填写空栏、文字片段和简单内容控件，保留标签、下划线和周围的格式。 |
| 依照范文写新报告 | 先写好内容，再沿用模板里的标题、正文行距、编号和插图样式。 |
| 给已有稿件排版 | 从模板中同类文字提取字体和行距。可以明确要求只调格式，原文一字不改。 |
| 核对成品 | 按填写计划核对文件改动，再用导出的 PDF 检查缺字、字体变化和位置偏移。 |

## 安装

仓库根目录就是技能目录。在 macOS 或 Linux 上，运行以下命令即可安装到 [Codex 个人技能目录](https://developers.openai.com/codex/skills/)。示例已在 Python 3.12 下验证。

```sh
mkdir -p "$HOME/.agents/skills"
git clone https://github.com/linxitian/word-template-fill.git "$HOME/.agents/skills/word-template-fill"
cd "$HOME/.agents/skills/word-template-fill"
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
```

如果 Codex 使用了其他 Python 环境，可以让它用技能目录下的 `.venv/bin/python` 运行脚本。如果技能没有出现在列表中，重启 Codex 后输入 `$word-template-fill`。

## 复现示例

在技能目录中激活上面的虚拟环境，运行以下命令。[填写计划](examples/bird-survey-zh.json)中记录了模板的 SHA-256 摘要、要替换的字段、可借用格式的段落和要新增的表格行。

```sh
python scripts/template.py inspect examples/bird-survey-zh.docx
python scripts/template.py fill examples/bird-survey-zh.docx examples/bird-survey-zh.json survey.docx
python scripts/template.py check examples/bird-survey-zh.docx examples/bird-survey-zh.json survey.docx
```

打开 `survey.docx` 即可查看结果。本例中，`check` 输出的 `changed` 应只有 `word/document.xml`。脚本会拒绝覆盖已有文件，再次运行时请换一个输出文件名。换用自己的模板时，先运行 `inspect --json`，再根据新文件的摘要和段落编号编写计划。

## 核对版面

用相同的软件、字体和导出设置，将模板和成品分别导出为 PDF。优先用收件人实际使用的 Word 或 WPS，逐页检查文字是否截断、分页是否合理、图和题注是否在同一页。

- [`visible.py`](scripts/visible.py) 会列出在 PDF 中找不到的 Word 原文片段。
- [`layout.py`](scripts/layout.py) 可对比两份 PDF 中指定文字的位置、字体、行距和水平线。

`check` 会重放填写计划，逐一比对文档部件。它无法判断文字是否可见，也不能确认敏感信息已被清除。被替换的原图仍可能留在 DOCX 文件包中。

支持直接输入 **DOCX** 和 **DOTX**。旧版 **DOC** 请先另存为 DOCX 副本，并核对转换前后的版面。带数字签名、编辑保护或宏的文件请用支持相应功能的原生编辑器处理。

详见[技能说明](SKILL.md)和[操作指南](references/operations.md)。[中文填写计划](examples/bird-survey-zh.json)和[英文填写计划](examples/bird-survey-en.json)演示了相同的操作。

## 贡献者

由 [@linxitian](https://github.com/linxitian) 创建和维护。欢迎提交改进建议和代码。请在示例和问题报告中使用虚构数据。

## 许可证

[MIT](LICENSE) © 2026 linxitian
