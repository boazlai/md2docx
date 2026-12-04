import matter from 'gray-matter'
import { z } from 'zod'

const MarginSchema = z
	.object({
		top: z.number().min(0).max(25).optional(),
		right: z.number().min(0).max(25).optional(),
		bottom: z.number().min(0).max(25).optional(),
		left: z.number().min(0).max(25).optional(),
	})
	.strict()

const IndentSchema = z.union([
	z.number().int().min(0).max(32),
	z.string().regex(/^\d+(?:\.\d+)?(?:in|cm|mm|pt)$/i),
])

const DocxStyleSchema = z
	.object({
		'font-family': z.string().trim().min(1).optional(),
		'font-size': z.number().positive().max(72).optional(),
		'line-height': z.number().min(0.5).max(4).optional(),
		'paragraph-spacing': z.number().min(0).max(72).optional(),
		'text-align': z.enum(['left', 'center', 'right', 'justify']).optional(),
		indent: IndentSchema.optional(),
		highlight: z.string().trim().min(1).optional(),
		'margin-top': z.number().min(0).max(72).optional(),
		'margin-bottom': z.number().min(0).max(72).optional(),
		'page-size': z.enum(['A4', 'Letter']).optional(),
		orientation: z.enum(['portrait', 'landscape']).optional(),
		margins: MarginSchema.optional(),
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
		style: DocxStyleSchema.optional(),
		css: z.union([z.string(), z.array(z.string())]).optional(),
		pages: z.unknown().optional(),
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
	| {
			ok: true
			config: FrontmatterConfig | null
			content: string
			warnings: string[]
	  }
	| { ok: false; error: string }

function isRecord(value: unknown): value is Record<string, unknown> {
	return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function normalizeMargins(
	value: unknown,
	warnings: string[],
	stylePath: string,
): Record<string, unknown> | undefined {
	if (!isRecord(value)) {
		warnings.push(`Invalid value for ${stylePath}.margins; ignoring it.`)
		return undefined
	}

	const normalized: Record<string, unknown> = {}
	const shape = MarginSchema.shape
	for (const [key, margin] of Object.entries(value)) {
		if (!Object.hasOwn(shape, key)) {
			warnings.push(
				`Unrecognized ${stylePath}.margins key "${key}"; ignoring it.`,
			)
			continue
		}

		const result = shape[key as keyof typeof shape].safeParse(margin)
		if (!result.success) {
			warnings.push(`Invalid value for ${stylePath}.margins.${key}; ignoring it.`)
			continue
		}
		normalized[key] = result.data
	}

	return normalized
}

function normalizeDocxStyle(
	value: unknown,
	warnings: string[],
	stylePath: string,
): Record<string, unknown> | undefined {
	if (!isRecord(value)) {
		warnings.push(`Invalid value for ${stylePath}; ignoring it.`)
		return undefined
	}

	const normalized: Record<string, unknown> = {}
	const shape = DocxStyleSchema.shape
	for (const [key, styleValue] of Object.entries(value)) {
		if (!Object.hasOwn(shape, key)) {
			warnings.push(`Unrecognized ${stylePath} key "${key}"; ignoring it.`)
			continue
		}

		if (key === 'margins') {
			const margins = normalizeMargins(styleValue, warnings, stylePath)
			if (margins !== undefined) normalized.margins = margins
			continue
		}

		const result = shape[key as keyof typeof shape].safeParse(styleValue)
		if (!result.success) {
			warnings.push(`Invalid value for ${stylePath}.${key}; ignoring it.`)
			continue
		}
		normalized[key] = result.data
	}

	return normalized
}

export function parseFrontmatterFromString(input: string): ParseResult {
	let parsed: matter.GrayMatterFile<string>
	try {
		parsed = matter(input, {})
	} catch (error) {
		const message = error instanceof Error ? error.message : String(error)
		return { ok: false, error: `Invalid YAML frontmatter: ${message}` }
	}

	const warnings: string[] = []
	let frontmatter: unknown = parsed.data
	if (isRecord(frontmatter)) {
		const normalizedFrontmatter = { ...frontmatter }
		if (Object.hasOwn(frontmatter, 'style')) {
			normalizedFrontmatter.style = normalizeDocxStyle(
				frontmatter.style,
				warnings,
				'style',
			)
		}
		if (isRecord(frontmatter.docx) && Object.hasOwn(frontmatter.docx, 'style')) {
			normalizedFrontmatter.docx = {
				...frontmatter.docx,
				style: normalizeDocxStyle(
					frontmatter.docx.style,
					warnings,
					'docx.style',
				),
			}
		}
		frontmatter = normalizedFrontmatter
	}

	const result = FrontmatterSchema.safeParse(frontmatter)
	if (!result.success) {
		return {
			ok: false,
			error: result.error.issues[0]?.message ?? 'Invalid frontmatter',
		}
	}

	const config = Object.keys(result.data).length > 0 ? result.data : null
	return { ok: true, config, content: parsed.content, warnings }
}
