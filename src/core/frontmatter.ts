import matter from 'gray-matter'
import { z } from 'zod'

const DocxStyleSchema = z
	.object({
		'font-family': z.string().trim().min(1).optional(),
		'font-size': z.number().positive().max(72).optional(),
		'line-height': z.number().min(0.5).max(4).optional(),
		'paragraph-spacing': z.number().min(0).max(72).optional(),
		'page-size': z.enum(['A4', 'Letter']).optional(),
		orientation: z.enum(['portrait', 'landscape']).optional(),
		margins: z
			.object({
				top: z.number().min(0).max(25).optional(),
				right: z.number().min(0).max(25).optional(),
				bottom: z.number().min(0).max(25).optional(),
				left: z.number().min(0).max(25).optional(),
			})
			.strict()
			.optional(),
	})
	.strict()

const FrontmatterSchema = z
	.object({
		docx: z
			.object({
				style: DocxStyleSchema.optional(),
			})
			.strict()
			.optional(),
		css: z.union([z.string(), z.array(z.string())]).optional(),
		pages: z.unknown().optional(),
		style: z.unknown().optional(),
		output: z.unknown().optional(),
		icons: z.unknown().optional(),
		validate: z.unknown().optional(),
		vars: z.unknown().optional(),
		sections: z.unknown().optional(),
		tags: z.unknown().optional(),
		extra: z.unknown().optional(),
		'bullet-order': z.unknown().optional(),
	})
	.strict()

export type DocxStyle = z.infer<typeof DocxStyleSchema>
type FrontmatterConfig = z.infer<typeof FrontmatterSchema>

export type ParseResult =
	| { ok: true; config: FrontmatterConfig | null; content: string }
	| { ok: false; error: string }

export function parseFrontmatterFromString(input: string): ParseResult {
	let parsed: matter.GrayMatterFile<string>
	try {
		parsed = matter(input, {})
	} catch (error) {
		const message = error instanceof Error ? error.message : String(error)
		return { ok: false, error: `Invalid YAML frontmatter: ${message}` }
	}

	const result = FrontmatterSchema.safeParse(parsed.data)
	if (!result.success) {
		return {
			ok: false,
			error: result.error.issues[0]?.message ?? 'Invalid frontmatter',
		}
	}

	const config = Object.keys(result.data).length > 0 ? result.data : null
	return { ok: true, config, content: parsed.content }
}
