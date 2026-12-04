import { describe, expect, it } from 'vitest'
import { parseFrontmatterFromString } from './frontmatter.js'

describe('DOCX frontmatter', () => {
	it.each(['left', 'center', 'right', 'justify'] as const)(
		'accepts %s as the global text alignment',
		textAlign => {
			const result = parseFrontmatterFromString(`---
style:
  text-align: ${textAlign}
---
Minutes
`)

			expect(result.ok).toBe(true)
			if (result.ok) {
				expect(result.config?.style?.['text-align']).toBe(textAlign)
			}
		},
	)

	it('accepts global Word styles under style', () => {
		const result = parseFrontmatterFromString(`---
style:
  font-family: Arial
  font-size: 11
  line-height: 1.2
  paragraph-spacing: 6
  text-align: justify
  indent: 0.5in
  highlight: rgb(255, 0, 0)
  margin-top: 6
  margin-bottom: 12
  page-size: A4
  orientation: landscape
  margins:
    left: 2
    right: 2
---
# Minutes
`)

		expect(result.ok).toBe(true)
		if (result.ok) {
			expect(result.config?.style?.['font-family']).toBe('Arial')
			expect(result.config?.style?.['text-align']).toBe('justify')
			expect(result.config?.style?.indent).toBe('0.5in')
			expect(result.config?.style?.highlight).toBe('rgb(255, 0, 0)')
			expect(result.config?.style?.['margin-top']).toBe(6)
			expect(result.config?.style?.['margin-bottom']).toBe(12)
			expect(result.config?.style?.margins?.left).toBe(2)
		}
	})

	it('warns and ignores unrecognized keys and invalid global style values', () => {
		const result = parseFrontmatterFromString(`---
style:
  heading-color: red
  text-align: diagonal
---
# Minutes
`)

		expect(result.ok).toBe(true)
		if (result.ok) {
			expect(result.config?.style).toEqual({})
			expect(result.warnings).toEqual([
				'Unrecognized style key "heading-color"; ignoring it.',
				'Invalid value for style.text-align; ignoring it.',
			])
		}
	})

	it('continues to accept the legacy docx.style form', () => {
		const result = parseFrontmatterFromString(`---
docx:
  style:
    font-family: Arial
---
# Minutes
`)

		expect(result.ok).toBe(true)
		if (result.ok) {
			expect(result.config?.docx?.style?.['font-family']).toBe('Arial')
		}
	})
})
