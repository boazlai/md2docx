# Markdown to DOCX

`md2docx` converts meeting-minutes Markdown directly into a Word document. It
uses a dedicated renderer and does not run the Resumx HTML/PDF pipeline.

```bash
md2docx meeting-minutes.md
md2docx meeting-minutes.md --output ./minutes.docx
```

By default, the DOCX is written beside the Markdown input with the same base
name. The output path must end in `.docx`; if the extension is omitted, it is
added automatically.

## Supported Markdown

- Headings and paragraphs
- **Bold**, _italic_, underlined text, inline code, hard line breaks, and
  clickable HTTP(S) or `mailto:` links
- Ordered and unordered lists, including nesting up to nine levels
- Standard Markdown tables with header rows, visible borders, and alignment
  markers
- Definition lists rendered as paragraphs aligned with a left tab stop; labels
  are not bold unless Markdown makes them bold
- Whole-paragraph indentation with `{.indent}`
- Centered paragraphs with `{.justify-center}`

For example:

```markdown
[Important]{.underline}

Indented paragraph. {.indent}

Present:
: Alice
: Bob

Secretary:
: **Vanessa**

Manual spacing:&nbsp;&nbsp;Alice

| Topic  | Owner |
| :----- | ----: |
| Budget | Alice |
```

Images, code blocks, blockquotes, raw HTML, strikethrough, and other unsupported
block or inline constructs produce an error instead of being silently omitted.

## Global Word styles

Optional YAML frontmatter configures document-wide settings only. Values for
`font-size` and `paragraph-spacing` are points; margin values are centimeters.

```yaml
---
docx:
  style:
    font-family: Times New Roman
    font-size: 12
    line-height: 1.15
    paragraph-spacing: 0
    page-size: A4
    orientation: portrait
    margins:
      top: 2.54
      right: 2.54
      bottom: 2.54
      left: 2.54
---
# Board Meeting Minutes
```

Defaults are A4 portrait, Times New Roman 12 pt, 1.15 line spacing, no extra
paragraph spacing, and 2.54 cm margins. `paragraph-spacing` is the number of
points added after each paragraph (for example, `12` means 12 pt); small values
such as `2` create very little visible separation. A blank Markdown line creates
an empty Word paragraph, independently of this setting. The `docx.style` object
rejects unknown keys. External CSS and other per-element styling are not
supported; `.underline`, `.indent`, and `.justify-center` are the supported
Markdown classes.

Use `&nbsp;` as a manual Word tab; repeated entities insert repeated tabs using
Word's default tab stops. Definition lists retain their existing left tab stop.
A line ending in supported block attributes is rendered as its own paragraph,
even when adjacent to other lines without a blank Markdown line; no empty
paragraph is added. Nested Markdown list levels provide structural indentation.
`{.indent}` adds a fixed 0.5-inch left indent to the whole paragraph. The
renderer does not shrink or expand content to fit a target page count.
