# Default Report Format

Apply these defaults only when no supplied template or requirement file specifies the property.

## Page

- Paper: A4 portrait.
- Margins: 2.54 cm on all sides.
- Page number: centered in the footer, beginning on the first page.

## Title and Headings

- Report title: centered, bold, 18 pt (小二); Chinese in SimSun, Latin letters and numbers in Times New Roman.
- First-level heading: left aligned, bold, 16 pt (三号); Chinese in SimSun, Latin in Times New Roman.
- Second-level heading: left aligned, bold, 14 pt (四号); Chinese in SimSun, Latin in Times New Roman.
- Permit at most two chapter heading levels. Do not create Heading 3 or deeper styles.
- Keep headings with the following paragraph and avoid a heading alone at the bottom of a page.

Markdown mapping:

- First `#`: report title.
- `##`: first-level heading.
- `###`: second-level heading.
- `####` and deeper: collapse to second-level heading after checking that the wording remains clear.

## Body

- Size: 12 pt (小四).
- Chinese font: SimSun.
- English letters, Arabic numerals, and Latin punctuation: Times New Roman.
- Alignment: justified.
- First-line indent: 2 Chinese characters (24 pt at 12 pt body size).
- Line spacing: 1.5 lines.
- Paragraph spacing: 0 pt before and after unless separation is needed around figures, tables, or code.

## Tables

- Use black solid single-line borders for all outside and inside borders.
- Do not use dashed, dotted, missing, or decorative borders.
- Use the same table-content typography for header and body cells; do not bold text solely because it is in the header row.
- Apply no fill color or shading to any header or body cell.
- Table text: Chinese SimSun, Latin Times New Roman, 10.5 pt by default.
- Vertically center all cells. Center short values; left-align narrative text.
- Let rows expand automatically and repeat the header row when a table spans pages.
- Choose column widths according to content rather than equal widths.

## Figures and Captions

- Center figures and scale them within the text area without distortion.
- Put captions below figures and above tables.
- Center captions in 10.5 pt SimSun/Times New Roman.
- Keep captions with their corresponding figure or table where possible.

## References

- Use a first-level heading named `参考文献`.
- Use 10.5 pt SimSun/Times New Roman, single line spacing, and a 2-character hanging indent.
- Preserve the citation style already used by the report. If none exists, use a consistent numbered list such as `[1]`.

## Other Content

- Lists: body fonts and 1.5 line spacing; use real Word numbering or bullets.
- Code: preserve it as editable plain text rather than an image or text box; use Consolas 10 pt, single spacing, no first-line indent, and no fill color or shading.
- Blockquotes or notes: body fonts, left indent, no first-line indent, restrained gray shading.
- Hyperlinks: preserve clickable targets while keeping surrounding body typography.
