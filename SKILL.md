---
name: md-report-to-docx
description: Convert Markdown reports into polished DOCX files and visually verify them. Use when the user asks to turn an .md report, experiment report, course report, analysis report, or defense document into Word. Prefer an explicit supplied report template; otherwise apply this user's default Chinese report typography, two-level heading limit, bilingual fonts, and solid-line tables.
---

# Markdown Report to DOCX

Convert the report, inspect the resulting pages, and deliver the final DOCX.

## Resolve Formatting Authority

1. Inspect all supplied requirement files, examples, and report templates.
2. Apply explicit template rules before this skill's defaults.
3. Use [default-format.md](references/default-format.md) only for unspecified properties.
4. Never allow more than two chapter heading levels in the final report.

## Prepare Markdown

Use this Markdown hierarchy:

- First `#` heading: report title.
- `##`: first-level chapter heading.
- `###`: second-level chapter heading.
- `####` and deeper: rewrite or collapse into `###`; do not create a third-level Word heading.

Remove placeholder text, local absolute paths, internal tool citations, and unsupported raw HTML. Confirm that every referenced figure and table exists.

## Convert

Use the bundled workspace Python runtime and run:

```powershell
<workspace-python> scripts\convert_md_report.py input.md output.docx
```

Useful options:

```powershell
<workspace-python> scripts\convert_md_report.py input.md output.docx --title "报告题目"
<workspace-python> scripts\convert_md_report.py input.md output.docx --no-page-number
```

The converter handles headings, paragraphs, emphasis, links, lists, blockquotes, fenced code, Markdown tables, local images, captions, references, and page-break markers. Render fenced code as editable plain text without shading, text boxes, or images. Keep table header and body cells visually uniform and apply no cell fill color.

## Verify

1. Review the converter's structural audit. Fix any heading, font, or table-border failure.
2. On Windows, render with the bundled wrapper:

```powershell
<workspace-python> scripts\render_docx_windows.py output.docx --output-dir render
```

On other systems, use the Documents skill's `render_docx.py`.
3. Inspect every page image at 100% zoom.
4. Check title and heading hierarchy, mixed Chinese/English fonts, code text, table borders and fill colors, image scaling, page breaks, clipping, and blank-page artifacts.
5. Iterate until the latest render is clean.

If LibreOffice is unavailable, complete structural validation and state that visual render QA could not be performed.

## Deliver

Return only the final DOCX unless the user requests the source Markdown, PDF, or render images.
