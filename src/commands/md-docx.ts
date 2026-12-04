import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, resolve } from 'node:path'
import { parseFrontmatterFromString } from '../core/frontmatter.js'
import { renderMarkdownToDocx } from '../core/docx-renderer.js'

function getOutputPath(inputPath: string, requestedOutput?: string): string {
	const defaultOutput = resolve(
		dirname(inputPath),
		`${basename(inputPath, extname(inputPath))}.docx`,
	)
	const outputPath = resolve(requestedOutput ?? defaultOutput)
	const withExtension = extname(outputPath) ? outputPath : `${outputPath}.docx`

	if (extname(withExtension).toLowerCase() !== '.docx') {
		throw new Error('md-docx output files must use the .docx extension')
	}

	return withExtension
}

export async function renderMdDocxFile(
	inputFile: string,
	requestedOutput?: string,
): Promise<string> {
	const inputPath = resolve(inputFile)
	const source = (await readFile(inputPath, 'utf8')).replace(/^\uFEFF/, '')
	const parsed = parseFrontmatterFromString(source)

	if (!parsed.ok) {
		throw new Error(parsed.error)
	}

	if (parsed.config?.css?.length) {
		throw new Error(
			"md-docx does not accept CSS. Configure global Word styles under the 'docx.style' frontmatter key.",
		)
	}

	if (parsed.config?.pages !== undefined) {
		throw new Error(
			'md-docx does not support page fitting or the pages frontmatter field',
		)
	}

	if (parsed.config?.style !== undefined) {
		throw new Error(
			"md-docx does not support Resumx 'style' values. Configure global Word styles under 'docx.style'.",
		)
	}

	const unsupportedFields = [
		['output', parsed.config?.output],
		['icons', parsed.config?.icons],
		['validate', parsed.config?.validate],
		['vars', parsed.config?.vars],
		['sections', parsed.config?.sections],
		['tags', parsed.config?.tags],
		['extra', parsed.config?.extra],
	] as const
	const unsupportedField = unsupportedFields.find(
		([, value]) => value !== undefined,
	)
	if (unsupportedField) {
		throw new Error(
			`md-docx does not support '${unsupportedField[0]}' frontmatter`,
		)
	}

	if (
		parsed.config?.['bullet-order'] !== undefined
		&& parsed.config['bullet-order'] !== 'none'
	) {
		throw new Error(
			"md-docx does not support the 'bullet-order' frontmatter field",
		)
	}

	const outputPath = getOutputPath(inputPath, requestedOutput)
	const document = await renderMarkdownToDocx(
		parsed.content,
		parsed.config?.docx?.style,
	)

	await mkdir(dirname(outputPath), { recursive: true })
	await writeFile(outputPath, document)

	return outputPath
}
