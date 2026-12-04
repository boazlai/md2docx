import { inflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { renderMarkdownToDocx } from './docx-renderer.js'

function getDocumentXml(docx: Buffer): string {
	let offset = 0

	while (offset + 30 <= docx.length) {
		if (docx.readUInt32LE(offset) !== 0x04034b50) {
			offset += 1
			continue
		}

		const flags = docx.readUInt16LE(offset + 6)
		const compression = docx.readUInt16LE(offset + 8)
		const compressedSize = docx.readUInt32LE(offset + 18)
		const fileNameLength = docx.readUInt16LE(offset + 26)
		const extraLength = docx.readUInt16LE(offset + 28)
		const fileNameStart = offset + 30
		const dataStart = fileNameStart + fileNameLength + extraLength
		const fileName = docx.toString(
			'utf8',
			fileNameStart,
			dataStart - extraLength,
		)

		if (fileName === 'word/document.xml') {
			if (flags & 0x08) {
				throw new Error('DOCX document entry uses a data descriptor')
			}
			const compressedData = docx.subarray(
				dataStart,
				dataStart + compressedSize,
			)
			if (compression === 0) return compressedData.toString('utf8')
			if (compression === 8)
				return inflateRawSync(compressedData).toString('utf8')
			throw new Error(`Unsupported DOCX compression method: ${compression}`)
		}

		offset = dataStart + compressedSize
	}

	throw new Error('DOCX is missing word/document.xml')
}

describe('renderMarkdownToDocx', () => {
	it('creates a DOCX from meeting-minutes Markdown', async () => {
		const document = await renderMarkdownToDocx(`# Board Meeting

## Attendees

- Alice
  - Chair
- Bob

## Decisions

1. Approve the plan
   1. Begin in June

Agenda
: Review the project plan

| Topic | Owner |
|:------|------:|
| Budget | Alice |

[Supporting material](https://example.com/agenda)
`)

		expect(document.subarray(0, 4).toString('ascii')).toBe('PK\u0003\u0004')
	})

	it('renders underlined spans with Word underline formatting', async () => {
		const document = await renderMarkdownToDocx(
			'This is [underlined text]{.underline}.',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:u w:val="single"/>')
		expect(xml).not.toContain('{.underline}')
	})

	it('underlines all text in a paragraph with the .underline class', async () => {
		const document = await renderMarkdownToDocx(
			'Whole paragraph underlined. {.underline}',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:u w:val="single"/>')
		expect(xml).not.toContain('{.underline}')
	})

	it('renders .indent as a whole-paragraph Word indent', async () => {
		const document = await renderMarkdownToDocx('Indented paragraph. {.indent}')
		const xml = getDocumentXml(document)

		expect(xml).toMatch(/<w:ind[^>]*w:left="720"/)
		expect(xml).not.toContain('w:firstLine="720"')
		expect(xml).not.toContain('{.indent}')
	})

	it('renders each &nbsp; entity as a Word tab', async () => {
		const document = await renderMarkdownToDocx('Present:&nbsp;&nbsp;Alice')
		const xml = getDocumentXml(document)

		expect(xml.match(/<w:tab\/>/g)).toHaveLength(2)
		expect(xml).not.toContain('\u00a0')
	})

	it('applies line attributes without requiring a blank line', async () => {
		const document = await renderMarkdownToDocx(
			'**THE UNIVERSITY OF HONG KONG** {.justify-center}\nSCHOOL OF GOVERNANCE AND POLICY {.underline .justify-center}',
		)
		const xml = getDocumentXml(document)

		expect(xml.match(/<w:p(?:\s|>)/g)).toHaveLength(2)
		expect(xml.match(/<w:jc w:val="center"\/>/g)).toHaveLength(2)
		expect(xml).toContain('<w:u w:val="single"/>')
		expect(xml).not.toContain('{.justify-center}')
		const paragraphs = [...xml.matchAll(/<w:p(?:\s[^>]*)?>.*?<\/w:p>/g)].map(
			match => match[0],
		)
		expect(paragraphs[0]).not.toContain('<w:u')
		expect(paragraphs[1]).toContain('<w:u w:val="single"/>')
	})

	it('centers a paragraph using the .justify-center class', async () => {
		const document = await renderMarkdownToDocx(
			'Centered paragraph. {.justify-center}',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:jc w:val="center"/>')
	})

	it('uses paragraph-spacing as points of space after each paragraph', async () => {
		const document = await renderMarkdownToDocx('Paragraph.', {
			'paragraph-spacing': 12,
		})
		const xml = getDocumentXml(document)

		expect(xml).toContain('w:after="240"')
	})

	it('preserves Markdown blank lines as empty Word paragraphs', async () => {
		const document = await renderMarkdownToDocx(
			'First paragraph.\n\nSecond paragraph.',
		)
		const xml = getDocumentXml(document)

		expect(xml.match(/<w:p(?:\s|>)/g)).toHaveLength(3)
	})

	it('preserves blank lines between Markdown list items', async () => {
		const document = await renderMarkdownToDocx(
			'1. First item\n\n2. Second item',
		)
		const xml = getDocumentXml(document)

		expect(xml.match(/<w:p(?:\s|>)/g)).toHaveLength(3)
	})

	it('renders definition lists with left tabs and without bolding labels', async () => {
		const document = await renderMarkdownToDocx('Present:\n: Alice\n: Bob', {
			'paragraph-spacing': 12,
		})
		const xml = getDocumentXml(document)

		expect(xml).not.toContain('<w:tbl')
		expect(xml).toContain('<w:tabs>')
		expect(xml).toContain('<w:tab/>')
		expect(xml).not.toContain('<w:b/>')
		expect(xml).toContain('w:after="240"')
	})

	it('allows Markdown to bold a definition-list label explicitly', async () => {
		const document = await renderMarkdownToDocx('**Present:**\n: Alice')
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:b/>')
	})

	it('preserves blank lines between definition-list labels', async () => {
		const document = await renderMarkdownToDocx(
			'Present:\n: Alice\n\nSecretary:\n: Vanessa',
		)
		const xml = getDocumentXml(document)

		expect(xml.match(/<w:p(?:\s|>)/g)).toHaveLength(3)
	})

	it('rejects unsupported Markdown classes instead of dropping them', async () => {
		await expect(
			renderMarkdownToDocx('Paragraph.\n{: .highlight}'),
		).rejects.toThrow('md-docx does not support Markdown class: highlight')
	})

	it.each([
		['code blocks', '```ts\nconst x = 1\n```'],
		['raw HTML', '<div>Not supported</div>'],
		['images', '![diagram](https://example.com/diagram.png)'],
		['unsupported links', '[click](ftp://example.com/file)'],
	])(
		'rejects unsupported %s instead of silently dropping it',
		async (_name, markdown) => {
			await expect(renderMarkdownToDocx(markdown)).rejects.toThrow()
		},
	)

	it('rejects margins that leave no printable area', async () => {
		await expect(
			renderMarkdownToDocx('# Minutes', {
				margins: { left: 11, right: 11 },
			}),
		).rejects.toThrow('DOCX margins must leave space for page content')
	})
})
