#!/usr/bin/env node
import { Command } from 'commander'
import { renderMdDocxFile } from './commands/md-docx.js'

const program = new Command()

program
	.name('md2docx')
	.description('Render meeting-minutes Markdown directly to DOCX')
	.argument('<markdown-file>', 'Markdown file to convert')
	.option('-o, --output <path>', 'DOCX output path')
	.action(async (markdownFile: string, options: { output?: string }) => {
		try {
			const outputPath = await renderMdDocxFile(markdownFile, options.output)
			console.log(`Created ${outputPath}`)
		} catch (error) {
			console.error(
				`Failed to create DOCX: ${error instanceof Error ? error.message : String(error)}`,
			)
			process.exitCode = 1
		}
	})

await program.parseAsync(process.argv)
