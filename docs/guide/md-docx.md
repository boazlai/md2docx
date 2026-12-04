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
- **Bold**, _italic_, underlined and ~~strikethrough~~ text, highlighted text,
  inline code, hard line breaks, and clickable HTTP(S) or `mailto:` links
- Ordered and unordered lists, including nesting up to nine levels. Ordered
  list markers start at the left margin, with list text at the 1-cm mark
- Standard Markdown tables with header rows, visible borders, and alignment
  markers
- Definition lists rendered as paragraphs aligned with a left tab stop; labels
  are not bold unless Markdown makes them bold
- Definition lists can be wrapped in `:::definition-list` and `:::` to end the
  list before following plain text. Inside the wrapper, blank lines separate
  definition lists and render as empty Word paragraphs; other content is not
  allowed
- Style attributes on whole paragraphs and selected inline text
- Paragraph alignment and indentation with `{text-align: center}` and
  `{indent: 1}`
- Page breaks with `:::page-break:::`

For example:

```markdown
*Important*

Indented paragraph. {indent: 1}

Centered paragraph. {text-align: center}

Present:
: Alice
: Bob

Secretary:
: **Vanessa**

:::definition-list
Present:
: Alice

Secretary:
: Bob
:::
Notes

Manual spacing:&nbsp;&nbsp;Alice

| Topic  | Owner |
| :----- | ----: |
| Budget | Alice |
```

Images, code blocks, blockquotes, raw HTML, and other unsupported block or
inline constructs produce an error instead of being silently omitted.

## Global Word styles

Optional YAML frontmatter configures document-wide settings. Values for
`font-size`, `paragraph-spacing`, `margin-top`, and `margin-bottom` are points;
page `margins` are centimeters. A numeric `indent` applies that many
nonbreaking-space widths to the whole paragraph, including wrapped lines; each
`&nbsp;` is `0.5in`. It can also be a measurement such as `0.5in`, `1cm`, or
`12pt`. `highlight` accepts common
predefined color names, hex colors, and `rgb()` values.
`text-align` accepts `left`, `center`, `right`, or `justify` and applies to
paragraphs and table cells unless Markdown provides a more specific alignment.

```yaml
---
style:
  font-family: Times New Roman
  font-size: 12
  line-height: 1.15
  text-align: left
  indent: 0.5in
  highlight: yellow
  margin-top: 0
  margin-bottom: 6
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
paragraph spacing, left text alignment, and 2.54 cm margins.
`paragraph-spacing` is the number of points added after each paragraph (for
example, `12` means 12 pt); small values such as `2` create very little visible
separation. A blank Markdown line creates an empty Word paragraph,
independently of this setting. Unknown or invalid global style keys and values
are ignored with a warning. The former `docx.style` form is also accepted for
compatibility; top-level `style` takes precedence when both are present.
External CSS is not supported.

### Scoped attributes

The same attributes can be set globally in `style` frontmatter, on a paragraph
by placing them at the end of its line, or on selected inline text:

```markdown
This paragraph is centered. {text-align: center, indent: 2}

[Review this text]{highlight: rgb(255, 0, 0)}
```

Block attributes include `text-align`, `indent`, `line-height`, `margin-top`,
`margin-bottom`, `font-family`, and `font-size`. Inline attributes include
`highlight`, `font-family`, and `font-size`. Valueless `{bold}`, `{italic}`,
`{underline}`, and `{strikethrough}` are supported at either scope. More
specific attributes override global values. Markdown formatting is available
as `**bold**`, `_italic_`, `*underline*`, `~~strikethrough~~`, and
`==highlight==`; the highlight default is yellow. A global `highlight` style
sets the default color for `==highlight==` rather than highlighting all text.
`font-size` uses points. A `highlight` value accepts predefined names (including `red`, `blue`, `green`,
`yellow`, `black`, and `white`), `#RGB`/`#RRGGBB`, or `rgb(0, 0, 0)`.

Use the page-break marker on a line by itself:

```markdown
Content on this page.

:::page-break:::

Content on the next page.
```

Use `&nbsp;` as a manual Word tab; repeated entities insert repeated tabs using
Word's default tab stops. Definition lists retain their existing left tab stop.
A line ending in supported block attributes is rendered as its own paragraph,
even when adjacent to other lines without a blank Markdown line; no empty
paragraph is added. Nested Markdown list levels provide structural indentation.
The renderer does not shrink or expand content to fit a target page count.
