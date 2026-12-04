---
style:
  font-family: Times New Roman
  font-size: 12
  line-height: 1.15
  paragraph-spacing: 6
  text-align: justify
  highlight: yellow
  margin-top: 0
  margin-bottom: 6
  page-size: A4
  orientation: portrait
  margins:
    top: 2.54
    right: 2.54
    bottom: 2.54
    left: 2.54
---
# Style Attribute Test

This paragraph uses global document styles. It demonstrates **bold**,
_italic_, *underline*, ~~strikethrough~~, and ==the global yellow highlight==.

This line overrides block styles. {text-align: center, indent: 0.5in, line-height: 1.5, margin-top: 12pt, margin-bottom: 6pt, font-family: Arial, font-size: 14pt}

This entire paragraph is bold. {bold, indent: 1, indent: 1in}

[Bold attribute]{bold}, [italic attribute]{italic}, [underline attribute]{underline}, and [strikethrough attribute]{strikethrough}.

Custom highlights: [named red]{highlight: red}, [hex purple]{highlight: #cc00ff}, and [RGB blue]{highlight: rgb(0, 80, 255)}.

Inline font overrides: [Arial, 18 point]{font-family: Arial, font-size: 18pt}.

## Alignment examples

Left aligned. {text-align: left}

Centered. {text-align: center}

Right aligned. {text-align: right}

Justified. {text-align: justify}

:::page-break:::

# Second Page

This page verifies the page-break marker. Global styles continue to apply here.
