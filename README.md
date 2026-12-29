# Markdown 报告转 Word

将中文 Markdown 报告转换为可编辑的 DOCX。可以在 Codex 中调用 `$md-report-to-docx`，也可以在命令行独立运行转换脚本。

默认使用 A4 纸张，中文采用宋体，英文和数字采用 Times New Roman。正文为小四号、1.5 倍行距，首行缩进两个汉字。表格使用黑色实线边框，表头与正文均无底色。代码块保留为可编辑文本。

## 安装

在 Windows PowerShell 中运行以下命令，将技能安装到个人 Codex 技能目录。已有同名技能时，请先检查本地修改，避免覆盖。

```powershell
git clone https://github.com/3284552971/md-report-to-docx.git "$HOME\.codex\skills\md-report-to-docx"
Set-Location "$HOME\.codex\skills\md-report-to-docx"
python -m pip install -r requirements.txt
```

建议使用 Python 3.11 或更高版本。请在运行脚本的同一 Python 环境中安装依赖。仅转换文档时，安装 `python-docx` 即可。Windows 逐页预览还需要 LibreOffice、Pillow 和 pypdfium2。

## 在 Codex 中使用

重新启动 Codex，在报告所在目录发起请求，例如

> 请用 $md-report-to-docx 将报告.md 转成 Word，按附件模板排版，检查每一页的图片、表格和分页。

提供模板时，技能会先核对模板要求。命令行转换器使用[默认排版规则](references/default-format.md)，不直接读取 Word 模板。

## 在命令行中使用

在仓库根目录运行以下命令，将 `input.md` 换成报告路径。图片路径相对于 Markdown 文件所在目录解析。

```powershell
python scripts/convert_md_report.py input.md output.docx
```

首个 `#` 标题作为报告题目，`##` 和 `###` 对应一、二级章节标题，更深层级合并为二级标题。可用 `--title "报告题目"` 指定题目，或用 `--no-page-number` 关闭页码。

转换器会检查三级标题和表格边框。要在 Windows 中检查实际分页，可继续运行

```powershell
python scripts/render_docx_windows.py output.docx --output-dir render
```

打开 `render` 目录中的逐页 PNG，检查字体、图表位置、文字裁切和空白页。若脚本未找到 LibreOffice，可用 `--soffice` 指定 `soffice.exe` 的完整路径。
