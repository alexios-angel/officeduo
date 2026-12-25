# Changelog

Versions follow [Semantic Versioning](https://semver.org).

## 0.1.0 - unreleased

The first version.

- Files without a program: `.docx`, `.xlsx`, `.pptx`, `.odt`, `.ods` and `.odp`. Words, comments,
  tracked changes, cells and formulas, slides and notes, styles, sections, pictures, properties and
  the XML itself. What is not changed stays byte for byte, and what cannot be right is refused.
- Documents in LibreOffice, or in Word, Excel and PowerPoint, with one set of calls: PDF and other
  formats, pictures of pages, page counts, formulas worked out, charts, tracked changes.
- The command `officeduo` with `info`, `text`, `search`, `replace`, `comments`, `changes`, `compare`,
  `xpath`, `convert`, `images` and `engines`.
- Formats, engines and operations can be added from Python and from other packages.
