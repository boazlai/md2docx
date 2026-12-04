import { describe, expect, it } from 'vitest'
import { parseFrontmatterFromString } from './frontmatter.js'

describe('DOCX frontmatter', () => {
	it('accepts global Word styles under docx.style', () => {
		const result = parseFrontmatterFromString(`---
docx:
  style:
    font-family: Arial
    font-size: 11
    line-height: 1.2
    paragraph-spacing: 6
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
			expect(result.config?.docx?.style?.['font-family']).toBe('Arial')
			expect(result.config?.docx?.style?.margins?.left).toBe(2)
		}
	})

	it('rejects per-element styling keys', () => {
		const result = parseFrontmatterFromString(`---
docx:
  style:
    heading-color: red
---
# Minutes
`)

		expect(result.ok).toBe(false)
	})
})
