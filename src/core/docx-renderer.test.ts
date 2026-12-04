import { inflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { renderMarkdownToDocx } from './docx-renderer.js'

function getDocxEntry(docx: Buffer, entryName: string): string {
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

		if (fileName === entryName) {
			if (flags & 0x08) {
				throw new Error(`DOCX ${entryName} entry uses a data descriptor`)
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

	throw new Error(`DOCX is missing ${entryName}`)
}

function getDocumentXml(docx: Buffer): string {
	return getDocxEntry(docx, 'word/document.xml')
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

	it('renders scoped attributes and inline Markdown formatting', async () => {
		const document = await renderMarkdownToDocx(
			'Regular.\n\n[Custom highlight]{highlight: rgb(255, 0, 0)} [bold attribute]{bold} and ==default highlight==. {text-align: center, indent: 2}\n\n**bold** _italic_ *underline* ~~strike~~',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:jc w:val="center"/>')
		expect(xml).toContain('w:left="1440"')
		expect(xml).toMatch(/w:fill="ff0000"/i)
		expect(xml).toContain('w:fill="FFFF00"')
		expect(xml).toContain('<w:b/>')
		expect(xml).toContain('<w:i/>')
		expect(xml).toContain('<w:u w:val="single"/>')
		expect(xml).toContain('<w:strike/>')
	})

	it('accepts standard hex highlight colors', async () => {
		const document = await renderMarkdownToDocx(
			'[Highlighted]{highlight: #ffffff}',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('w:fill="FFFFFF"')
	})

	it('applies valueless and font attributes to inline spans', async () => {
		const document = await renderMarkdownToDocx(
			'[Bold]{bold} [Arial text]{font-family: Arial, font-size: 18pt}',
		)
		const xml = getDocumentXml(document)
		const runs = [...xml.matchAll(/<w:r>(.*?)<\/w:r>/g)].map(
			match => match[0],
		)

		expect(runs.find(run => run.includes('Bold'))).toContain('<w:b/>')
		expect(runs.find(run => run.includes('Arial text'))).toContain('w:ascii="Arial"')
		expect(runs.find(run => run.includes('Arial text'))).toContain(
			'<w:sz w:val="36"/>',
		)
	})

	it('applies global style defaults and lets line attributes override them', async () => {
		const document = await renderMarkdownToDocx(
			'Global ==defaults==.\n\nOverridden line. {text-align: right, indent: 0.5in, margin-top: 12, margin-bottom: 6, line-height: 1.5}',
			{
				'text-align': 'center',
				indent: 2,
				highlight: 'blue',
				'paragraph-spacing': 3,
			},
		)
		const xml = getDocumentXml(document)
		const paragraphs = [...xml.matchAll(/<w:p(?:\s[^>]*)?>.*?<\/w:p>/g)].map(
			match => match[0],
		)
		const overridden = paragraphs.find(paragraph =>
			paragraph.includes('Overridden line.'),
		)

		expect(paragraphs[0]).toContain('<w:jc w:val="center"/>')
		expect(paragraphs[0]).toContain('w:left="1440"')
		expect(overridden).toContain('<w:jc w:val="right"/>')
		expect(overridden).toContain('w:left="720"')
		expect(overridden).toContain('w:before="240"')
		expect(overridden).toContain('w:after="120"')
		expect(overridden).toContain('w:line="360"')
		expect(xml).toContain('w:fill="0000FF"')
	})

	it('renders the page-break wrapper as a Word page break', async () => {
		const document = await renderMarkdownToDocx(
			'First page.\n\n:::page-break:::\n\nSecond page.',
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:br w:type="page"/>')
		expect(xml).not.toContain(':::page-break:::')
	})

	it('does not rewrite attribute-like text inside inline code', async () => {
		const document = await renderMarkdownToDocx('`{text-align: center}`')
		const xml = getDocumentXml(document)

		expect(xml).toContain('{text-align: center}')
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

	it('renders a numeric indent as a whole-paragraph indent', async () => {
		const document = await renderMarkdownToDocx(
			'This entire paragraph is bold. {bold, indent: 1}',
			{ indent: 2 },
		)
		const xml = getDocumentXml(document)
		const paragraph = [...xml.matchAll(/<w:p(?:\s[^>]*)?>.*?<\/w:p>/g)]
			.map(match => match[0])
			.find(value => value.includes('This entire paragraph'))

		expect(paragraph).toContain('w:left="720"')
		expect(paragraph).toContain('<w:b/>')
		expect(paragraph).not.toContain('<w:t xml:space="preserve"> </w:t>')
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

	it.each([
		['left', 'left'],
		['center', 'center'],
		['right', 'right'],
		['justify', 'both'],
	] as const)(
		'applies global %s alignment to document paragraphs and table cells',
		async (textAlign, wordAlignment) => {
			const document = await renderMarkdownToDocx(
				'# Heading\n\nParagraph.\n\n1. List item\n\nPresent:\n: Alice\n\n| A | B |\n|---|---|\n| one | two |',
				{ 'text-align': textAlign },
			)
			const xml = getDocumentXml(document)
			const alignments = xml.match(
				new RegExp(`<w:jc w:val="${wordAlignment}"\\/>`, 'g'),
			)

			expect(alignments?.length).toBeGreaterThan(7)
		},
	)

	it('lets paragraph and table alignment override the global alignment', async () => {
		const document = await renderMarkdownToDocx(
			'Regular paragraph.\n\nCentered paragraph. {.justify-center}\n\n| Left | Right |\n|:-----|------:|\n| one | two |',
			{ 'text-align': 'justify' },
		)
		const xml = getDocumentXml(document)

		expect(xml).toContain('<w:jc w:val="both"/>')
		expect(xml).toContain('<w:jc w:val="center"/>')
		expect(xml).toContain('<w:jc w:val="left"/>')
		expect(xml).toContain('<w:jc w:val="right"/>')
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

	it('starts ordered list markers at the margin and text at one centimeter', async () => {
		const document = await renderMarkdownToDocx('1. First item\n2. Second item')
		const numberingXml = getDocxEntry(document, 'word/numbering.xml')

		expect(numberingXml).toMatch(
			/<w:ind[^>]*w:left="567"[^>]*w:hanging="567"\/>/,
		)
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

	it('ends a wrapped definition list before following plain text', async () => {
		const document = await renderMarkdownToDocx(
			':::definition-list\nPresent:\n: Alice\n\nSecretary:\n: Bob\n:::\nsdfg',
		)
		const xml = getDocumentXml(document)
		const paragraphs = [
			...xml.matchAll(/<w:p(?:\s[^>]*)?>(.*?)<\/w:p>/gs),
		].map(match => match[1] ?? '')
		const paragraphTexts = paragraphs.map(paragraph =>
			paragraph.replace(/<[^>]+>/g, ''),
		)
		const secretaryIndex = paragraphTexts.findIndex(text =>
			text.includes('Secretary:'),
		)
		const plainTextIndex = paragraphs.findIndex(paragraph =>
			paragraph.includes('sdfg'),
		)

		expect(secretaryIndex).toBe(2)
		expect(paragraphTexts).toEqual([
			'Present:Alice',
			'',
			'Secretary:Bob',
			'sdfg',
		])
		expect(plainTextIndex).toBe(secretaryIndex + 1)
		expect(paragraphs[plainTextIndex]).not.toContain('<w:tab')
		expect(xml).not.toContain(':::definition-list')
	})

	it('preserves a blank line immediately before a definition-list wrapper', async () => {
		const document = await renderMarkdownToDocx(
			'Minutes.\n\n:::definition-list\nPresent:\n: Alice\n:::',
		)
		const xml = getDocumentXml(document)
		const paragraphTexts = [
			...xml.matchAll(/<w:p(?:\s[^>]*)?>(.*?)<\/w:p>/gs),
		].map(match => (match[1] ?? '').replace(/<[^>]+>/g, ''))

		expect(paragraphTexts).toEqual(['Minutes.', '', 'Present:Alice'])
	})

	it('does not insert an empty paragraph between adjacent definition text lines', async () => {
		const document = await renderMarkdownToDocx(
			':::definition-list\nSecretary:\n: Ms. Vanessa SIT\nIn attendance:\n: Mr. Eric YIU\n:::',
		)
		const xml = getDocumentXml(document)
		const paragraphTexts = [
			...xml.matchAll(/<w:p(?:\s[^>]*)?>(.*?)<\/w:p>/gs),
		].map(match => (match[1] ?? '').replace(/<[^>]+>/g, ''))

		expect(paragraphTexts).toEqual([
			'Secretary:Ms. Vanessa SIT In attendance:',
			'Mr. Eric YIU',
		])
	})

	it('rejects non-list content inside a definition-list container', async () => {
		await expect(
			renderMarkdownToDocx(':::definition-list\nPlain text\n:::'),
		).rejects.toThrow(
			':::definition-list blocks may contain only definition lists and blank lines',
		)
	})

	it('rejects an unclosed definition-list container', async () => {
		await expect(
			renderMarkdownToDocx(':::definition-list\nPresent:\n: Alice'),
		).rejects.toThrow('Unclosed :::definition-list block')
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
