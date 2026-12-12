# Changelog

## Unreleased
- **A document's body size.** `points` (8 to 16, 11 when left out) scales the body, title, heading, caption, header
  and footer sizes. Test: `src/wordprocessing.test.ts`.
- **The library writes ECMA-376 WordprocessingML.** `writeWordprocessing` turns a `FolioDocument` (headings,
  paragraphs, tables, figures with their wrap, contents, page breaks, a running header and footer with page and
  section fields, a watermark, fonts and colours) into the bytes of a package Word and LibreOffice open; `zip` and
  `unzip` store entries uncompressed with a fixed date. Test: `src/wordprocessing.test.ts`.
