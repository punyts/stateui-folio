# Changelog

## Unreleased
- **A sheet writes conditional formats.** `FolioSheet.conditionalFormats` takes rules (`cellIs`, `expression`, text,
  blank, error, duplicate, `top10`, `aboveAverage`, `colorScale`, `dataBar`), each style written as a differential
  format. Test: `src/spreadsheet.test.ts`.
- **A workbook has several sheets.** Breaking: `writeSpreadsheet` takes a `FolioWorkbook` (`sheets` in tab order and
  the body `font`) and writes one tab each; a tab name another already has gets a number. Test: `src/spreadsheet.test.ts`
  "should write one tab per sheet in order …".
- **A sheet style's border is four sides.** Breaking: `border` is replaced by `borderTop`, `borderRight`,
  `borderBottom` and `borderLeft` (`thin`, or `thick` written as a medium line). Test: `src/spreadsheet.test.ts`.
- **The library writes ECMA-376 SpreadsheetML.** `writeSpreadsheet` turns a `FolioSheet` (cells with values,
  formulas, errors and styles, column widths, row heights, frozen panes and a body font) into the bytes of a workbook
  Excel and LibreOffice open, each distinct style written once. The sheet's export to a workbook uses it. Test:
  `src/spreadsheet.test.ts`.
- **A document's body size.** `points` (8 to 16, 11 when left out) scales the body, title, heading, caption, header
  and footer sizes. Test: `src/wordprocessing.test.ts`.
- **The library writes ECMA-376 WordprocessingML.** `writeWordprocessing` turns a `FolioDocument` (headings,
  paragraphs, tables, figures with their wrap, contents, page breaks, a running header and footer with page and
  section fields, a watermark, fonts and colours) into the bytes of a package Word and LibreOffice open; `zip` and
  `unzip` store entries uncompressed with a fixed date. Test: `src/wordprocessing.test.ts`.
