# md2docx

`md2docx` converts Markdown meeting minutes directly into a Word document. It
does not use external CSS or try to fit content to a target page count.
The renderer is extracted from [Resumx](https://github.com/resumx/resumx) and
is distributed under Apache-2.0.

## Run from source

Requires Node.js 20 or later and pnpm.

```sh
pnpm install
pnpm build
node dist/md-docx.js meeting-minutes.md
node dist/md-docx.js meeting-minutes.md --output minutes.docx
```

By default, the DOCX is written next to the Markdown file. The output path must
end in `.docx`.

## Markdown and styling

The renderer supports paragraphs, headings, lists, Markdown tables, definition
lists, bold, italic, underline, links, and nested lists. A blank Markdown line
is preserved as an empty Word paragraph.

Use `&nbsp;` to insert a manual Word tab. Repeated entities insert repeated tab
characters. Definition-list labels use a left tab stop; labels are not bold
unless the Markdown makes them bold.

Supported block classes are `{.underline}`, `{.indent}`, and
`{.justify-center}`. `.indent` applies a whole-paragraph left indent. When
adjacent lines have block attributes, each line gets its own Word paragraph
without requiring a blank line between them.

Document-wide Word settings can be supplied in YAML frontmatter:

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

See the [Markdown-to-DOCX guide](docs/guide/md-docx.md) for the full list of
supported syntax and style options.

## License

Apache-2.0. See [LICENSE](LICENSE).
