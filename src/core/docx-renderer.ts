import MarkdownIt from 'markdown-it'
import attrs from 'markdown-it-attrs'
import { dl } from '@mdit/plugin-dl'
import {
	AlignmentType,
	BorderStyle,
	Document,
	ExternalHyperlink,
	HeadingLevel,
	LevelFormat,
	LineRuleType,
	PageOrientation,
	Packer,
	Paragraph,
	Table,
	TableCell,
	TableRow,
	Tab,
	TabStopType,
	TextRun,
	UnderlineType,
	WidthType,
	type ILevelsOptions,
} from 'docx'
import { bracketedSpans } from '../lib/mdit-plugins/bracketed-span/index.js'
import type { DocxStyle } from './frontmatter.js'

type InlineFormat = {
	bold?: boolean
	italics?: boolean
	code?: boolean
	hyperlink?: boolean
	underline?: boolean
}

type InlineChild = TextRun | ExternalHyperlink
type DocxBlock = Paragraph | Table
type Token = ReturnType<MarkdownIt['parse']>[number]
type ParagraphAlignment = (typeof AlignmentType)[keyof typeof AlignmentType]

type TableCellData = {
	paragraphs: InlineChild[][]
	align: ParagraphAlignment
}

type RenderState = {
	numbering: Array<{ reference: string; levels: ILevelsOptions[] }>
	nextNumberingId: number
}

const markdown = new MarkdownIt({ html: true })
	.use(bracketedSpans)
	.use(dl)
	.use(attrs)

const PAGE_DIMENSIONS = {
	A4: { width: 11906, height: 16838 },
	Letter: { width: 12240, height: 15840 },
} as const

const headingLevels = [
	HeadingLevel.HEADING_1,
	HeadingLevel.HEADING_2,
	HeadingLevel.HEADING_3,
	HeadingLevel.HEADING_4,
	HeadingLevel.HEADING_5,
	HeadingLevel.HEADING_6,
]

const definitionTabStop = 2160

const noBorders = {
	top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
	bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
	left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
	right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
	insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
	insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
}

const visibleBorders = {
	top: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
	bottom: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
	left: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
	right: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
	insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
	insideVertical: { style: BorderStyle.SINGLE, size: 4, color: '808080' },
}

function tokenAt(tokens: Token[], index: number): Token {
	const token = tokens[index]
	if (!token) throw new Error('Unexpected end of Markdown token stream')
	return token
}

function findClosingToken(
	tokens: Token[],
	start: number,
	openType: string,
	closeType: string,
): number {
	let depth = 0
	for (let index = start; index < tokens.length; index += 1) {
		const token = tokenAt(tokens, index)
		if (token.type === openType) depth += 1
		if (token.type === closeType) {
			depth -= 1
			if (depth === 0) return index
		}
	}
	throw new Error(`Unclosed Markdown token: ${openType}`)
}

function readSupportedClasses(
	token: Token,
	supportedClasses: readonly string[],
): string[] {
	const unsupportedAttributes = (token.attrs ?? []).filter(
		([name, value]) => name !== 'class' && !(name === ':' && value === ''),
	)
	if (unsupportedAttributes.length) {
		throw new Error(
			`md-docx does not support Markdown attributes on ${token.type}`,
		)
	}

	const classes = token.attrGet('class')?.split(/\s+/).filter(Boolean) ?? []
	const unsupportedClasses = classes.filter(
		className => !supportedClasses.includes(className),
	)
	if (unsupportedClasses.length) {
		throw new Error(
			`md-docx does not support Markdown class: ${unsupportedClasses.join(' ')}`,
		)
	}

	return classes
}

function assertNoClassAttribute(token: Token): void {
	if (token.attrGet('class') !== null) {
		throw new Error(`md-docx does not support classes on ${token.type}`)
	}
}

function getParagraphSpacing(style: DocxStyle): number {
	return Math.round((style['paragraph-spacing'] ?? 0) * 20)
}

function createEmptyParagraph(style: DocxStyle): Paragraph {
	return new Paragraph({
		text: '',
		spacing: { after: getParagraphSpacing(style) },
	})
}

function appendEmptyParagraphs(
	blocks: DocxBlock[],
	previousEndLine: number | undefined,
	currentStartLine: number | undefined,
	style: DocxStyle,
): void {
	if (previousEndLine === undefined || currentStartLine === undefined) return

	for (let line = previousEndLine; line < currentStartLine; line += 1) {
		blocks.push(createEmptyParagraph(style))
	}
}

function getContentEndLine(token: Token): number | undefined {
	const map = token.map
	if (!map) return undefined
	return Math.max(map[1], map[0] + 1)
}

function makeTextRun(text: string, format: InlineFormat): TextRun {
	return new TextRun({
		text,
		bold: format.bold,
		italics: format.italics,
		underline: format.underline ? { type: UnderlineType.SINGLE } : undefined,
		font: format.code ? 'Consolas' : undefined,
		style: format.hyperlink ? 'Hyperlink' : undefined,
	})
}

function appendTextRuns(
	children: InlineChild[],
	text: string,
	format: InlineFormat,
): void {
	const parts = text.split('\u00a0')
	parts.forEach((part, index) => {
		if (part) children.push(makeTextRun(part, format))
		if (index < parts.length - 1) {
			children.push(new TextRun({ children: [new Tab()] }))
		}
	})
}

function renderInline(
	tokens: Token[],
	format: InlineFormat = {},
): InlineChild[] {
	const children: InlineChild[] = []

	for (let index = 0; index < tokens.length;) {
		const token = tokenAt(tokens, index)

		if (token.type === 'text') {
			appendTextRuns(children, token.content, format)
			index += 1
			continue
		}

		if (token.type === 'code_inline') {
			children.push(makeTextRun(token.content, { ...format, code: true }))
			index += 1
			continue
		}

		if (token.type === 'softbreak') {
			children.push(makeTextRun(' ', format))
			index += 1
			continue
		}

		if (token.type === 'hardbreak') {
			children.push(new TextRun({ break: 1 }))
			index += 1
			continue
		}

		if (token.type === 'span_open') {
			const classes = readSupportedClasses(token, ['underline'])
			if (!classes.includes('underline')) {
				throw new Error('md-docx supports only the .underline span class')
			}
			const closeIndex = findClosingToken(
				tokens,
				index,
				'span_open',
				'span_close',
			)
			children.push(
				...renderInline(tokens.slice(index + 1, closeIndex), {
					...format,
					underline: true,
				}),
			)
			index = closeIndex + 1
			continue
		}

		if (token.type === 'image') {
			throw new Error('md-docx does not support Markdown images')
		}

		if (
			token.type === 'html_inline'
			|| token.type === 'html_block'
			|| token.type === 's_open'
			|| token.type === 's_close'
		) {
			throw new Error('md-docx does not support raw HTML or strikethrough')
		}

		if (token.type === 'strong_open' || token.type === 'em_open') {
			const closeType =
				token.type === 'strong_open' ? 'strong_close' : 'em_close'
			const closeIndex = findClosingToken(tokens, index, token.type, closeType)
			const nestedFormat =
				token.type === 'strong_open' ?
					{ ...format, bold: true }
				:	{ ...format, italics: true }
			children.push(
				...renderInline(tokens.slice(index + 1, closeIndex), nestedFormat),
			)
			index = closeIndex + 1
			continue
		}

		if (token.type === 'link_open') {
			const closeIndex = findClosingToken(
				tokens,
				index,
				'link_open',
				'link_close',
			)
			const href = token.attrGet('href')
			if (!href || !isAllowedLink(href)) {
				throw new Error(
					`md-docx does not support this link target: ${href ?? ''}`,
				)
			}
			children.push(
				new ExternalHyperlink({
					link: href,
					children: renderInline(tokens.slice(index + 1, closeIndex), {
						...format,
						hyperlink: true,
					}),
				}),
			)
			index = closeIndex + 1
			continue
		}

		if (
			token.type === 'strong_close'
			|| token.type === 'em_close'
			|| token.type === 'link_close'
			|| token.type === 'span_close'
		) {
			index += 1
			continue
		}

		if (token.type === 'escape' || token.type === 'entity') {
			appendTextRuns(children, token.content, format)
			index += 1
			continue
		}

		throw new Error(
			`md-docx does not support inline Markdown token: ${token.type}`,
		)
	}

	return children
}

function isAllowedLink(href: string): boolean {
	try {
		const protocol = new URL(href).protocol
		return (
			protocol === 'http:' || protocol === 'https:' || protocol === 'mailto:'
		)
	} catch {
		return false
	}
}

function readInlineParagraph(
	tokens: Token[],
	start: number,
	style: DocxStyle,
): {
	paragraph: Paragraph
	children: InlineChild[]
	leftIndent?: number
	alignment?: ParagraphAlignment
	nextIndex: number
} {
	const inline = tokenAt(tokens, start + 1)
	const closing = tokenAt(tokens, start + 2)
	if (inline?.type !== 'inline' || closing?.type !== 'paragraph_close') {
		throw new Error('Unexpected Markdown paragraph structure')
	}

	const classes = readSupportedClasses(tokenAt(tokens, start), [
		'underline',
		'indent',
		'justify-center',
	])
	const leftIndent = classes.includes('indent') ? 720 : undefined
	const alignment =
		classes.includes('justify-center') ? AlignmentType.CENTER : undefined
	const children = renderInline(inline.children ?? [], {
		underline: classes.includes('underline'),
	})
	return {
		paragraph: new Paragraph({
			children,
			indent: leftIndent === undefined ? undefined : { left: leftIndent },
			alignment,
			spacing: {
				after: getParagraphSpacing(style),
			},
		}),
		children,
		leftIndent,
		alignment,
		nextIndex: start + 3,
	}
}

function makeNumberingLevels(
	startAt: number,
	listDepth: number,
): ILevelsOptions[] {
	const formats = [
		LevelFormat.DECIMAL,
		LevelFormat.LOWER_LETTER,
		LevelFormat.LOWER_ROMAN,
	]
	return Array.from({ length: 9 }, (_, level) => {
		const format = formats[level] ?? LevelFormat.DECIMAL
		const marker =
			level === 1 ? `(%${level + 1})`
			: level === 2 ? `(%${level + 1})`
			: `%${level + 1}.`

		return {
			level,
			format,
			text: marker,
			start: level === listDepth ? startAt : 1,
			alignment: AlignmentType.LEFT,
			style: {
				paragraph: {
					indent: { left: 720 * (level + 1), hanging: 360 },
				},
			},
		}
	})
}

function parseList(
	tokens: Token[],
	start: number,
	depth: number,
	state: RenderState,
	style: DocxStyle,
): { blocks: DocxBlock[]; endLine?: number; nextIndex: number } {
	if (depth > 8) {
		throw new Error('md-docx supports up to 9 levels of nested lists')
	}

	assertNoClassAttribute(tokenAt(tokens, start))
	const ordered = tokenAt(tokens, start).type === 'ordered_list_open'
	const closeType = ordered ? 'ordered_list_close' : 'bullet_list_close'
	const reference =
		ordered ? `md-docx-list-${state.nextNumberingId++}` : undefined
	if (reference) {
		const firstItem = tokenAt(tokens, start + 1)
		const firstNumber = Number.parseInt(firstItem?.info ?? '', 10)
		state.numbering.push({
			reference,
			levels: makeNumberingLevels(
				Number.isFinite(firstNumber) && firstNumber > 0 ? firstNumber : 1,
				depth,
			),
		})
	}

	const blocks: DocxBlock[] = []
	let index = start + 1
	let previousItemEndLine: number | undefined

	while (index < tokens.length && tokenAt(tokens, index).type !== closeType) {
		if (tokenAt(tokens, index).type !== 'list_item_open') {
			throw new Error('Unexpected Markdown list structure')
		}
		const itemToken = tokenAt(tokens, index)
		assertNoClassAttribute(itemToken)
		appendEmptyParagraphs(
			blocks,
			previousItemEndLine,
			itemToken.map?.[0],
			style,
		)
		index += 1
		let hasParagraph = false
		let previousChildEndLine: number | undefined

		while (
			index < tokens.length
			&& tokenAt(tokens, index).type !== 'list_item_close'
		) {
			const token = tokenAt(tokens, index)
			appendEmptyParagraphs(blocks, previousChildEndLine, token.map?.[0], style)
			if (token.type === 'paragraph_open') {
				const result = readInlineParagraph(tokens, index, style)
				const indent: { left?: number; hanging?: number } = {}
				if (hasParagraph) indent.left = 360 * (depth + 1)
				if (result.leftIndent !== undefined) {
					indent.left = (indent.left ?? 720 * (depth + 1)) + result.leftIndent
					if (!hasParagraph) indent.hanging = 360
				}
				const paragraph =
					hasParagraph ?
						new Paragraph({
							children: result.children,
							indent: Object.keys(indent).length ? indent : undefined,
							alignment: result.alignment,
							spacing: {
								after: getParagraphSpacing(style),
							},
						})
					:	new Paragraph({
							children: result.children,
							alignment: result.alignment,
							numbering:
								ordered ? { reference: reference!, level: depth } : undefined,
							bullet: ordered ? undefined : { level: depth },
							indent: Object.keys(indent).length ? indent : undefined,
							spacing: {
								after: getParagraphSpacing(style),
							},
						})
				blocks.push(paragraph)
				hasParagraph = true
				previousChildEndLine = token.map?.[1] ?? previousChildEndLine
				index = result.nextIndex
				continue
			}

			if (
				token.type === 'ordered_list_open'
				|| token.type === 'bullet_list_open'
			) {
				const nested = parseList(tokens, index, depth + 1, state, style)
				blocks.push(...nested.blocks)
				previousChildEndLine = nested.endLine ?? previousChildEndLine
				index = nested.nextIndex
				continue
			}

			throw new Error(
				`md-docx does not support ${token.type} inside a list item`,
			)
		}

		if (tokens[index]?.type !== 'list_item_close') {
			throw new Error('Unclosed Markdown list item')
		}
		if (!hasParagraph) {
			blocks.push(
				new Paragraph({
					text: '',
					numbering:
						ordered ? { reference: reference!, level: depth } : undefined,
					bullet: ordered ? undefined : { level: depth },
				}),
			)
			previousChildEndLine =
				getContentEndLine(itemToken) ?? previousChildEndLine
		}
		previousItemEndLine = previousChildEndLine ?? getContentEndLine(itemToken)
		index += 1
	}

	if (tokens[index]?.type !== closeType) {
		throw new Error('Unclosed Markdown list')
	}

	return { blocks, endLine: previousItemEndLine, nextIndex: index + 1 }
}

function parseDefinitionList(
	tokens: Token[],
	start: number,
	style: DocxStyle,
): { blocks: DocxBlock[]; endLine?: number; nextIndex: number } {
	assertNoClassAttribute(tokenAt(tokens, start))
	const blocks: DocxBlock[] = []
	let index = start + 1
	let previousRowEndLine: number | undefined
	let rowCount = 0

	while (index < tokens.length && tokenAt(tokens, index).type !== 'dl_close') {
		if (tokenAt(tokens, index).type !== 'dt_open') {
			throw new Error('Unexpected Markdown definition-list structure')
		}
		const termToken = tokenAt(tokens, index)
		assertNoClassAttribute(termToken)
		appendEmptyParagraphs(blocks, previousRowEndLine, termToken.map?.[0], style)
		const label = tokenAt(tokens, index + 1)
		if (label?.type !== 'inline' || tokens[index + 2]?.type !== 'dt_close') {
			throw new Error('Unexpected Markdown definition term')
		}
		rowCount += 1
		const labelChildren = renderInline(label.children ?? [])
		let rowEndLine = getContentEndLine(label)
		let hasDefinition = false
		index += 3

		while (tokens[index]?.type === 'dd_open') {
			assertNoClassAttribute(tokenAt(tokens, index))
			index += 1
			while (
				index < tokens.length
				&& tokenAt(tokens, index).type !== 'dd_close'
			) {
				const paragraphToken = tokenAt(tokens, index)
				if (paragraphToken.type !== 'paragraph_open') {
					throw new Error(
						'md-docx supports paragraphs only in definition-list values',
					)
				}
				const result = readInlineParagraph(tokens, index, style)
				appendEmptyParagraphs(
					blocks,
					rowEndLine,
					paragraphToken.map?.[0],
					style,
				)
				const children: InlineChild[] = []
				if (!hasDefinition) children.push(...labelChildren)
				children.push(
					new TextRun({ children: [new Tab()] }),
					...result.children,
				)
				blocks.push(
					new Paragraph({
						children,
						indent:
							result.leftIndent === undefined ?
								undefined
							:	{ left: result.leftIndent },
						alignment: result.alignment,
						tabStops: [{ type: TabStopType.LEFT, position: definitionTabStop }],
						spacing: { after: getParagraphSpacing(style) },
					}),
				)
				hasDefinition = true
				rowEndLine = paragraphToken.map?.[1] ?? rowEndLine
				index = result.nextIndex
			}
			if (tokens[index]?.type !== 'dd_close') {
				throw new Error('Unclosed Markdown definition value')
			}
			index += 1
		}

		if (!hasDefinition) {
			blocks.push(
				new Paragraph({
					children: labelChildren,
					spacing: { after: getParagraphSpacing(style) },
				}),
			)
		}
		previousRowEndLine = rowEndLine ?? getContentEndLine(termToken)
	}

	if (tokens[index]?.type !== 'dl_close') {
		throw new Error('Unclosed Markdown definition list')
	}
	if (rowCount === 0) {
		throw new Error('Markdown definition list must contain a term')
	}

	return {
		blocks,
		endLine: previousRowEndLine,
		nextIndex: index + 1,
	}
}

function parseTable(
	tokens: Token[],
	start: number,
	style: DocxStyle,
): { table: Table; nextIndex: number } {
	assertNoClassAttribute(tokenAt(tokens, start))
	const rows: TableCellData[][] = []
	let section: 'head' | 'body' = 'body'
	let index = start + 1

	while (
		index < tokens.length
		&& tokenAt(tokens, index).type !== 'table_close'
	) {
		const token = tokenAt(tokens, index)
		if (token.type === 'thead_open') {
			section = 'head'
			index += 1
			continue
		}
		if (token.type === 'tbody_open') {
			section = 'body'
			index += 1
			continue
		}
		if (token.type === 'thead_close' || token.type === 'tbody_close') {
			index += 1
			continue
		}
		if (token.type !== 'tr_open') {
			throw new Error('Unexpected Markdown table structure')
		}
		assertNoClassAttribute(token)

		const cells: TableCellData[] = []
		index += 1
		while (
			index < tokens.length
			&& tokenAt(tokens, index).type !== 'tr_close'
		) {
			const cellOpen = tokenAt(tokens, index)
			if (cellOpen.type !== 'th_open' && cellOpen.type !== 'td_open') {
				throw new Error('Unexpected Markdown table cell')
			}
			assertNoClassAttribute(cellOpen)
			const inline = tokenAt(tokens, index + 1)
			const cellClose = tokenAt(tokens, index + 2)
			if (
				inline?.type !== 'inline'
				|| cellClose?.type !== `${cellOpen.tag}_close`
			) {
				throw new Error('Unexpected Markdown table cell content')
			}
			cells.push({
				paragraphs: [
					renderInline(inline.children ?? [], {
						bold: section === 'head' || cellOpen.type === 'th_open',
					}),
				],
				align: getCellAlignment(cellOpen.attrGet('style')),
			})
			index += 3
		}
		if (tokens[index]?.type !== 'tr_close') {
			throw new Error('Unclosed Markdown table row')
		}
		rows.push(cells)
		index += 1
	}

	if (tokens[index]?.type !== 'table_close') {
		throw new Error('Unclosed Markdown table')
	}
	const firstRow = rows[0]
	if (!firstRow || firstRow.length === 0) {
		throw new Error('Markdown table must contain at least one cell')
	}
	if (rows.some(row => row.length !== firstRow.length)) {
		throw new Error('Markdown table rows must have the same number of cells')
	}

	return {
		table: createTable(rows, firstRow.length, true, getTableWidth(style)),
		nextIndex: index + 1,
	}
}

function getCellAlignment(style: string | null): ParagraphAlignment {
	if (style?.includes('text-align:center')) return AlignmentType.CENTER
	if (style?.includes('text-align:right')) return AlignmentType.RIGHT
	return AlignmentType.LEFT
}

function createTable(
	rows: TableCellData[][],
	columnCount: number,
	bordered: boolean,
	totalWidth: number,
	columnRatios?: number[],
): Table {
	const ratios =
		columnRatios?.length === columnCount ?
			columnRatios
		:	Array.from({ length: columnCount }, () => 1 / columnCount)
	const columnWidths = ratios.map((ratio, index) =>
		index === columnCount - 1 ?
			totalWidth
			- ratios
				.slice(0, -1)
				.reduce(
					(width, columnRatio) => width + Math.floor(totalWidth * columnRatio),
					0,
				)
		:	Math.floor(totalWidth * ratio),
	)
	const borders = bordered ? visibleBorders : noBorders

	return new Table({
		width: { size: totalWidth, type: WidthType.DXA },
		columnWidths,
		borders,
		rows: rows.map(
			row =>
				new TableRow({
					children: row.map(
						(cell, index) =>
							new TableCell({
								width: {
									size: columnWidths[index]!,
									type: WidthType.DXA,
								},
								borders,
								margins: { top: 70, bottom: 70, left: 90, right: 90 },
								children: cell.paragraphs.map(
									children =>
										new Paragraph({
											children,
											alignment: cell.align,
										}),
								),
							}),
					),
				}),
		),
	})
}

function parseBlocks(
	tokens: Token[],
	state: RenderState,
	style: DocxStyle,
): DocxBlock[] {
	const blocks: DocxBlock[] = []
	let index = 0
	let previousEndLine: number | undefined

	while (index < tokens.length) {
		const token = tokenAt(tokens, index)
		appendEmptyParagraphs(blocks, previousEndLine, token.map?.[0], style)
		if (token.type === 'paragraph_open') {
			const inline = tokenAt(tokens, index + 1)
			if (inline.type !== 'inline') {
				throw new Error('Unexpected Markdown paragraph structure')
			}
			const lineTokens = inline.content
				.split('\n')
				.map(line => markdown.parse(line, {}))
			const hasLineAttributes = lineTokens.some(
				line =>
					line[0]?.type === 'paragraph_open'
					&& line[0].attrGet('class') !== null,
			)

			if (hasLineAttributes) {
				blocks.push(
					...lineTokens.map(
						line => readInlineParagraph(line, 0, style).paragraph,
					),
				)
			} else {
				const result = readInlineParagraph(tokens, index, style)
				blocks.push(result.paragraph)
				index = result.nextIndex
			}
			previousEndLine = token.map?.[1] ?? previousEndLine
			if (hasLineAttributes) index += 3
			continue
		}

		if (token.type === 'heading_open') {
			const level = Number.parseInt(token.tag.slice(1), 10)
			const inline = tokenAt(tokens, index + 1)
			if (inline?.type !== 'inline') {
				throw new Error('Unexpected Markdown heading structure')
			}
			const classes = readSupportedClasses(token, [
				'underline',
				'indent',
				'justify-center',
			])
			const leftIndent = classes.includes('indent') ? 720 : undefined
			const alignment =
				classes.includes('justify-center') ? AlignmentType.CENTER : undefined
			blocks.push(
				new Paragraph({
					children: renderInline(inline.children ?? [], {
						underline: classes.includes('underline'),
					}),
					heading: headingLevels[level - 1],
					indent: leftIndent === undefined ? undefined : { left: leftIndent },
					alignment,
					spacing: {
						after: getParagraphSpacing(style),
					},
				}),
			)
			previousEndLine = token.map?.[1] ?? previousEndLine
			index += 3
			continue
		}

		if (
			token.type === 'ordered_list_open'
			|| token.type === 'bullet_list_open'
		) {
			const result = parseList(tokens, index, 0, state, style)
			blocks.push(...result.blocks)
			previousEndLine = result.endLine ?? previousEndLine
			index = result.nextIndex
			continue
		}

		if (token.type === 'dl_open') {
			const result = parseDefinitionList(tokens, index, style)
			blocks.push(...result.blocks)
			previousEndLine = result.endLine ?? previousEndLine
			index = result.nextIndex
			continue
		}

		if (token.type === 'table_open') {
			const result = parseTable(tokens, index, style)
			blocks.push(result.table)
			previousEndLine = token.map?.[1] ?? previousEndLine
			index = result.nextIndex
			continue
		}

		if (
			token.type === 'fence'
			|| token.type === 'code_block'
			|| token.type === 'blockquote_open'
			|| token.type === 'html_block'
			|| token.type === 'hr'
		) {
			throw new Error(`md-docx does not support Markdown ${token.type}`)
		}

		throw new Error(`md-docx does not support Markdown block: ${token.type}`)
	}

	return blocks
}

function resolvePage(style: DocxStyle) {
	const pageName = style['page-size'] ?? 'A4'
	const dimensions = PAGE_DIMENSIONS[pageName]
	const orientation = style.orientation ?? 'portrait'
	const width =
		orientation === 'portrait' ? dimensions.width : dimensions.height
	const height =
		orientation === 'portrait' ? dimensions.height : dimensions.width
	const margins = {
		top: Math.round((style.margins?.top ?? 2.54) * 567),
		right: Math.round((style.margins?.right ?? 2.54) * 567),
		bottom: Math.round((style.margins?.bottom ?? 2.54) * 567),
		left: Math.round((style.margins?.left ?? 2.54) * 567),
	}

	if (
		margins.left + margins.right >= width
		|| margins.top + margins.bottom >= height
	) {
		throw new Error('DOCX margins must leave space for page content')
	}

	return {
		size: {
			width,
			height,
			orientation:
				orientation === 'portrait' ?
					PageOrientation.PORTRAIT
				:	PageOrientation.LANDSCAPE,
		},
		margin: margins,
	}
}

function getTableWidth(style: DocxStyle): number {
	const page = resolvePage(style)
	return page.size.width - page.margin.left - page.margin.right
}

function makeDocument(markdownContent: string, style: DocxStyle): Document {
	const state: RenderState = { numbering: [], nextNumberingId: 1 }
	const blocks = parseBlocks(markdown.parse(markdownContent, {}), state, style)
	const fontFamily = style['font-family'] ?? 'Times New Roman'
	const fontSize = Math.round((style['font-size'] ?? 12) * 2)
	const lineSpacing = Math.round((style['line-height'] ?? 1.15) * 240)

	return new Document({
		sections: [
			{
				properties: { page: resolvePage(style) },
				children: blocks.length ? blocks : [new Paragraph({ text: '' })],
			},
		],
		styles: {
			default: {
				document: {
					run: { font: fontFamily, size: fontSize },
					paragraph: {
						spacing: {
							line: lineSpacing,
							lineRule: LineRuleType.AUTO,
							after: Math.round((style['paragraph-spacing'] ?? 0) * 20),
						},
					},
				},
				heading1: {
					run: { font: fontFamily, size: 32, bold: true },
					paragraph: {
						spacing: {
							before: 240,
							after: 120,
							line: lineSpacing,
							lineRule: LineRuleType.AUTO,
						},
					},
				},
				heading2: {
					run: { font: fontFamily, size: 28, bold: true },
					paragraph: {
						spacing: {
							before: 180,
							after: 120,
							line: lineSpacing,
							lineRule: LineRuleType.AUTO,
						},
					},
				},
				heading3: {
					run: { font: fontFamily, size: 26, bold: true },
					paragraph: {
						spacing: {
							before: 180,
							after: 120,
							line: lineSpacing,
							lineRule: LineRuleType.AUTO,
						},
					},
				},
				heading4: { run: { font: fontFamily, size: 24, bold: true } },
				heading5: { run: { font: fontFamily, size: 24, bold: true } },
				heading6: { run: { font: fontFamily, size: 24, bold: true } },
			},
		},
		numbering: { config: state.numbering },
	})
}

export async function renderMarkdownToDocx(
	markdownContent: string,
	style: DocxStyle = {},
): Promise<Buffer> {
	return Packer.toBuffer(makeDocument(markdownContent, style))
}
