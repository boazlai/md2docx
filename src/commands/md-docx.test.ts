import { afterEach, describe, expect, it } from 'vitest'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { renderMdDocxFile } from './md-docx.js'

describe('renderMdDocxFile', () => {
	let tempDir: string | undefined

	afterEach(async () => {
		if (tempDir) await rm(tempDir, { recursive: true, force: true })
		tempDir = undefined
	})

	it('writes a DOCX beside the Markdown source by default', async () => {
		tempDir = await mkdtemp(join(tmpdir(), 'md-docx-'))
		const inputPath = join(tempDir, 'minutes.md')
		await writeFile(inputPath, '\uFEFF# Meeting Minutes\n\nApproved.')

		const outputPath = await renderMdDocxFile(inputPath)
		const document = await readFile(outputPath)

		expect(outputPath).toBe(join(tempDir, 'minutes.docx'))
		expect(document.subarray(0, 4).toString('ascii')).toBe('PK\u0003\u0004')
	})

	it('rejects CSS frontmatter with a direct-renderer explanation', async () => {
		tempDir = await mkdtemp(join(tmpdir(), 'md-docx-'))
		const inputPath = join(tempDir, 'minutes.md')
		await writeFile(inputPath, '---\ncss: meeting.css\n---\n# Meeting Minutes')

		await expect(renderMdDocxFile(inputPath)).rejects.toThrow(
			'md-docx does not accept CSS',
		)
	})

	it('rejects page fitting frontmatter instead of ignoring it', async () => {
		tempDir = await mkdtemp(join(tmpdir(), 'md-docx-'))
		const inputPath = join(tempDir, 'minutes.md')
		await writeFile(inputPath, '---\npages: 1\n---\n# Meeting Minutes')

		await expect(renderMdDocxFile(inputPath)).rejects.toThrow(
			'md-docx does not support page fitting',
		)
	})

	it('rejects Resumx style frontmatter instead of treating it as Word styling', async () => {
		tempDir = await mkdtemp(join(tmpdir(), 'md-docx-'))
		const inputPath = join(tempDir, 'minutes.md')
		await writeFile(
			inputPath,
			'---\nstyle:\n  font-family: Arial\n---\n# Meeting Minutes',
		)

		await expect(renderMdDocxFile(inputPath)).rejects.toThrow(
			"md-docx does not support Resumx 'style' values",
		)
	})

	it('validates an explicit output extension', async () => {
		tempDir = await mkdtemp(join(tmpdir(), 'md-docx-'))
		const inputPath = join(tempDir, 'minutes.md')
		await writeFile(inputPath, '# Meeting Minutes')

		await expect(
			renderMdDocxFile(inputPath, join(tempDir, 'minutes.pdf')),
		).rejects.toThrow('md-docx output files must use the .docx extension')
	})
})
