# @punyts/stateui-folio

Writes a document as an ECMA-376 WordprocessingML package and a sheet as an ECMA-376 SpreadsheetML package: the open
standards Word, Excel and LibreOffice read. DOM-free, Node-free and without dependencies, so it runs in the browser
runtime and on a server alike.

```ts
import { writeWordprocessing } from '@punyts/stateui-folio';

const bytes: Uint8Array = writeWordprocessing({
    title: 'Field notes',
    size: 'letter',
    orientation: 'portrait',
    margins: 'normal',
    footer: { start: [{ text: 'Field notes' }], end: [{ text: 'Page ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] },
    watermark: 'DRAFT',
    blocks: [
        { kind: 'heading', level: 1, number: '1', text: 'The site' },
        { kind: 'paragraph', text: 'The meadow lies north of the river.' }
    ]
});
```

## The model (`src/model.ts`)
- `FolioDocument`: `title`, `size` (`letter`, `a4`, `legal`), `orientation`, `margins` (`normal`, `narrow`, `wide`), an
  optional running `header` and `footer` (`{ start, end }`, each a list of inlines: `{ text }` or
  `{ field: 'page' | 'pages' | 'section' }`), `differentFirst` (the first page has neither), `watermark` (a text),
  `fonts` and `colors` (six hex digits), and the `blocks`.
- Blocks: `heading` (level 1 to 3, its number and text), `paragraph` (`style` normal, title, subtitle, quote or
  caption; `align`), `table` (`header` and `rows` of texts, an optional caption), `figure` (a PNG, its `width` as a
  share of the text width and its `aspect`, `wrap` inline, square, tight, behind or front, `side`, `alt`, an optional
  caption), `contents` (entries with their level, text and page) and `pageBreak`.

## What it writes (`src/wordprocessing.ts`)
- The page size and margins in `w:sectPr`; styles Normal, Title, Subtitle, Heading 1–3 (with outline levels), Quote,
  Caption, Header, Footer, TOC 1–3 and Table Grid, in the given fonts and colours.
- Header and footer parts with a right tab between their two ends; `page`, `pages` and `section` become the `PAGE`,
  `NUMPAGES` and `STYLEREF "Heading 1"` fields. The watermark is a VML text shape in the header, as Word stores one.
- Captions with `SEQ Figure` and `SEQ Table` fields; tables with a repeated header row; pictures inline or anchored
  with `wrapSquare`, `wrapTight` (with a polygon), `wrapNone` or `behindDoc`; the contents as a `TOC` field holding the
  current entries, which Word updates on open (`w:updateFields`).
- Texts are escaped (`escapeXml`), never inserted as markup.
- The zip (`src/zip.ts`) stores its entries uncompressed with a fixed date, so the same document gives the same bytes.

## Workbooks (`src/spreadsheet.ts`)
`writeSpreadsheet(workbook)` writes a workbook: `FolioWorkbook` has its `sheets` in tab order and the body `font`.
Each `FolioSheet` is one tab and has a `name` (cut to a tab name; a name another tab already has gets a number), `cells`
(`{ column, row, value, error?, formula?, style? }`, zero-based), `widths` and `heights` in pixels, `frozen`
(`{ rows, columns }`). A value is a number, text or boolean; a formula is written as a
spreadsheet program writes it, without the `=`, and the workbook asks for a full recalculation when it opens. A style
(`FolioSheetStyle`) takes bold, italic, underline, strike, wrap, `align`, `valign`, `size` in points, `color` and
`fill` as hex, a `numberFormat` code and `borderTop`, `borderRight`, `borderBottom` and `borderLeft` (`thin`, or `thick` written as a medium line); each distinct font, fill, border,
number format and cell format is written once. Texts are inline strings, escaped.
`conditionalFormats` (`FolioConditionalFormat`) lists rules in priority order, each with a `range` and a `rule`:
`cellIs` with an `operator` and `formulas`, `expression`, `containsText`, `notContainsText`, `beginsWith`, `endsWith` with
`text`, `containsBlanks`, `notContainsBlanks`, `containsErrors`, `notContainsErrors`, `duplicateValues`, `uniqueValues`,
`top10` (`rank`, `bottom`), `aboveAverage` (`below`), `colorScale` and `dataBar` (`colors` as hex); a `style`
(`FolioConditionalStyle`: bold, italic, underline, strike, `color`, `fill`) is written as a differential format.

```ts
import { writeSpreadsheet } from '@punyts/stateui-folio';

const bytes = writeSpreadsheet({
    sheets: [
        {
            name: 'Budget',
            cells: [
                { column: 0, row: 0, value: 'Rent', style: { bold: true } },
                { column: 1, row: 0, value: 1200, style: { numberFormat: '#,##0.00' } },
                { column: 1, row: 1, value: 1200, formula: 'SUM(B1:B1)' }
            ],
            frozen: { rows: 1, columns: 0 }
        },
        { name: 'Summary', cells: [{ column: 0, row: 0, value: 1200, formula: 'Budget!B2' }] }
    ]
});
```

## Tests
`npm test` runs `src/wordprocessing.test.ts`: the zip round trip and its CRC, the parts and the paper, escaping,
pictures and wraps, the header, footer, watermark and first page, the contents field, and the same bytes twice; and
`src/spreadsheet.test.ts`: the workbook's parts, cells, formulas, errors, styles, widths, heights and frozen panes.
