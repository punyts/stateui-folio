import { utf8 } from './utf8.js';
import { escapeXml } from './wordprocessing.js';
import { zip } from './zip.js';

/** How one cell looks: every key optional, colours as six hex digits after `#` */
export interface FolioSheetStyle {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    wrap?: boolean;
    align?: 'start' | 'center' | 'end';
    valign?: 'top' | 'middle' | 'bottom';
    /** Points */
    size?: number;
    color?: string;
    fill?: string;
    /** A number format code, such as `#,##0.00` or `yyyy-mm-dd` */
    numberFormat?: string;
    /** Each side's line: thin, or thick (a medium line in the workbook) */
    borderTop?: 'thin' | 'thick';
    borderRight?: 'thin' | 'thick';
    borderBottom?: 'thin' | 'thick';
    borderLeft?: 'thin' | 'thick';
}

/** One cell by its zero-based column and row: its value, the formula that gives it, and its style */
export interface FolioSheetCell {
    column: number;
    row: number;
    /** A number, text or boolean; null for none. A date is a number of days since 30 December 1899 */
    value: string | number | boolean | null;
    /** An error the cell shows instead of a value, such as `#N/A` or `#REF!` */
    error?: string;
    /** A formula as a spreadsheet program writes it, without the `=` */
    formula?: string;
    style?: FolioSheetStyle;
}

/** One sheet of a workbook */
export interface FolioSheet {
    /** The sheet's tab name; characters a tab name cannot hold are dropped, and it is cut to 31 */
    name: string;
    cells: readonly FolioSheetCell[];
    /** Widths in pixels by zero-based column */
    widths?: Readonly<Record<number, number>>;
    /** Heights in pixels by zero-based row */
    heights?: Readonly<Record<number, number>>;
    /** Rows above and columns before the scrolling part */
    frozen?: { rows: number; columns: number };
}

/** A workbook: its sheets in tab order, at least one, and the body font family every sheet uses */
export interface FolioWorkbook {
    sheets: readonly FolioSheet[];
    font?: string;
}

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEX = /^#?([0-9a-f]{6})$/i;

/** A column's letters: 0 is A, 26 is AA */
function letters(column: number): string {
    let name = '';
    for (let rest = column + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
    return name;
}
const reference = (column: number, row: number): string => `${letters(column)}${row + 1}`;
const argb = (color: string | undefined): string | undefined => {
    const found = color === undefined ? null : HEX.exec(color);
    return found === null ? undefined : `FF${(found[1] as string).toUpperCase()}`;
};

/** The styles part: each distinct font, fill, border and number format once, and one cell format for each style used */
class Styles {
    private readonly fonts: string[];
    private readonly fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    private readonly borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    private readonly formats: string[] = [];
    private readonly xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    private readonly fontName: string;

    constructor(font: string | undefined) {
        this.fontName = escapeXml((font ?? '').split(',')[0]?.replace(/["']/g, '').trim() || 'Calibri');
        this.fonts = [`<font><sz val="11"/><name val="${this.fontName}"/></font>`];
    }

    private static index(list: string[], item: string): number {
        const found = list.indexOf(item);
        if (found >= 0) return found;
        list.push(item);
        return list.length - 1;
    }

    /** The index of the cell format for a style; 0 for none */
    of(style: FolioSheetStyle | undefined): number {
        if (style === undefined || Object.keys(style).length === 0) return 0;
        const color = argb(style.color);
        const font =
            '<font>' +
            (style.bold ? '<b/>' : '') +
            (style.italic ? '<i/>' : '') +
            (style.strike ? '<strike/>' : '') +
            (style.underline ? '<u/>' : '') +
            `<sz val="${style.size ?? 11}"/>` +
            (color === undefined ? '' : `<color rgb="${color}"/>`) +
            `<name val="${this.fontName}"/></font>`;
        const fillColor = argb(style.fill);
        const fill = fillColor === undefined ? 0 : Styles.index(this.fills, `<fill><patternFill patternType="solid"><fgColor rgb="${fillColor}"/><bgColor indexed="64"/></patternFill></fill>`);
        const line = (side: string, weight: 'thin' | 'thick' | undefined): string =>
            weight === undefined ? `<${side}/>` : `<${side} style="${weight === 'thick' ? 'medium' : 'thin'}"><color auto="1"/></${side}>`;
        const drawn = style.borderTop ?? style.borderRight ?? style.borderBottom ?? style.borderLeft;
        const border =
            drawn === undefined
                ? 0
                : Styles.index(
                      this.borders,
                      `<border>${line('left', style.borderLeft)}${line('right', style.borderRight)}${line('top', style.borderTop)}${line('bottom', style.borderBottom)}<diagonal/></border>`
                  );
        const format = style.numberFormat === undefined ? 0 : 164 + Styles.index(this.formats, style.numberFormat);
        const horizontal = style.align === undefined ? '' : ` horizontal="${{ start: 'left', center: 'center', end: 'right' }[style.align]}"`;
        const vertical = style.valign === undefined ? '' : ` vertical="${{ top: 'top', middle: 'center', bottom: 'bottom' }[style.valign]}"`;
        const wrap = style.wrap ? ' wrapText="1"' : '';
        const alignment = horizontal + vertical + wrap === '' ? '' : `<alignment${horizontal}${vertical}${wrap}/>`;
        const xf =
            `<xf numFmtId="${format}" fontId="${Styles.index(this.fonts, font)}" fillId="${fill}" borderId="${border}" xfId="0"` +
            `${format === 0 ? '' : ' applyNumberFormat="1"'} applyFont="1"${fill === 0 ? '' : ' applyFill="1"'}${border === 0 ? '' : ' applyBorder="1"'}` +
            (alignment === '' ? '/>' : ` applyAlignment="1">${alignment}</xf>`);
        return Styles.index(this.xfs, xf);
    }

    xml(): string {
        const formats = this.formats.map((code, index) => `<numFmt numFmtId="${164 + index}" formatCode="${escapeXml(code)}"/>`).join('');
        return (
            `${XML_HEAD}<styleSheet xmlns="${MAIN}">` +
            (formats === '' ? '' : `<numFmts count="${this.formats.length}">${formats}</numFmts>`) +
            `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>` +
            `<fills count="${this.fills.length}">${this.fills.join('')}</fills>` +
            `<borders count="${this.borders.length}">${this.borders.join('')}</borders>` +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
            `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>` +
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
            '</styleSheet>'
        );
    }
}

function cellXml(cell: FolioSheetCell, style: number): string {
    const at = ` r="${reference(cell.column, cell.row)}"${style === 0 ? '' : ` s="${style}"`}`;
    const formula = cell.formula === undefined ? '' : `<f>${escapeXml(cell.formula)}</f>`;
    if (cell.error !== undefined) return `<c${at} t="e">${formula}<v>${escapeXml(cell.error)}</v></c>`;
    const { value } = cell;
    if (typeof value === 'number' && Number.isFinite(value)) return `<c${at}>${formula}<v>${value}</v></c>`;
    if (typeof value === 'boolean') return `<c${at} t="b">${formula}<v>${value ? 1 : 0}</v></c>`;
    if (typeof value === 'string' && value !== '') {
        if (formula !== '') return `<c${at} t="str">${formula}<v>${escapeXml(value)}</v></c>`;
        return `<c${at} t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
    }
    return formula === '' ? `<c${at}/>` : `<c${at}>${formula}</c>`;
}

function sheetXml(sheet: FolioSheet, styles: Styles): string {
    const rows = new Map<number, FolioSheetCell[]>();
    for (const cell of sheet.cells) {
        const list = rows.get(cell.row) ?? [];
        list.push(cell);
        rows.set(cell.row, list);
    }
    const heights = sheet.heights ?? {};
    for (const row of Object.keys(heights)) if (!rows.has(Number(row))) rows.set(Number(row), []);
    const data = [...rows.entries()]
        .sort((a, b) => a[0] - b[0])
        .map(([row, cells]) => {
            const height = heights[row];
            const size = height === undefined ? '' : ` ht="${Math.round(height * 0.75 * 100) / 100}" customHeight="1"`;
            const content = cells
                .sort((a, b) => a.column - b.column)
                .map((cell) => cellXml(cell, styles.of(cell.style)))
                .join('');
            return `<row r="${row + 1}"${size}>${content}</row>`;
        })
        .join('');
    const widths = Object.entries(sheet.widths ?? {})
        .map(([column, width]) => ({ column: Number(column), width }))
        .sort((a, b) => a.column - b.column)
        .map(({ column, width }) => `<col min="${column + 1}" max="${column + 1}" width="${Math.round((width / 7 + 0.71) * 100) / 100}" customWidth="1"/>`)
        .join('');
    const frozenRows = Math.max(0, Math.trunc(sheet.frozen?.rows ?? 0));
    const frozenColumns = Math.max(0, Math.trunc(sheet.frozen?.columns ?? 0));
    const pane =
        frozenRows + frozenColumns === 0
            ? ''
            : `<pane${frozenColumns > 0 ? ` xSplit="${frozenColumns}"` : ''}${frozenRows > 0 ? ` ySplit="${frozenRows}"` : ''} topLeftCell="${reference(frozenColumns, frozenRows)}" activePane="${
                  frozenRows > 0 && frozenColumns > 0 ? 'bottomRight' : frozenRows > 0 ? 'bottomLeft' : 'topRight'
              }" state="frozen"/>`;
    return (
        `${XML_HEAD}<worksheet xmlns="${MAIN}" xmlns:r="${DOC_RELS}">` +
        `<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>` +
        '<sheetFormatPr defaultRowHeight="15"/>' +
        (widths === '' ? '' : `<cols>${widths}</cols>`) +
        `<sheetData>${data}</sheetData>` +
        '</worksheet>'
    );
}

/** A sheet's tab name as a workbook allows it: no `[]:*?/\`, at most 31 characters, never empty */
function tabName(name: string): string {
    return name.replace(/[[\]:*?/\\]/g, '').trim().slice(0, 31) || 'Sheet1';
}

/**
 * A workbook as an ECMA-376 SpreadsheetML package (the bytes of the file): each sheet's cells with their values,
 * formulas and styles, column widths, row heights and frozen panes, one tab per sheet in order. Two tab names that are
 * the same once cut get a number. A spreadsheet program recalculates the formulas when it opens the file; the values
 * written are what it shows until then
 */
export function writeSpreadsheet(workbook: FolioWorkbook): Uint8Array {
    const styles = new Styles(workbook.font);
    const sheets = workbook.sheets.length > 0 ? workbook.sheets : [{ name: 'Sheet1', cells: [] }];
    const taken = new Set<string>();
    const names = sheets.map((sheet) => {
        const base = tabName(sheet.name);
        let name = base;
        for (let number = 2; taken.has(name.toLowerCase()); number++) name = `${base.slice(0, 31 - String(number).length - 1)} ${number}`;
        taken.add(name.toLowerCase());
        return name;
    });
    const worksheets = sheets.map((sheet) => sheetXml(sheet, styles));
    const files: Record<string, string> = {
        '[Content_Types].xml':
            `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
            worksheets.map((_xml, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
            '</Types>',
        '_rels/.rels': `${XML_HEAD}<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        'xl/workbook.xml':
            `${XML_HEAD}<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets>` +
            names.map((name, index) => `<sheet name="${escapeXml(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('') +
            '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>',
        'xl/_rels/workbook.xml.rels':
            `${XML_HEAD}<Relationships xmlns="${RELS}">` +
            worksheets.map((_xml, index) => `<Relationship Id="rId${index + 1}" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('') +
            `<Relationship Id="rId${worksheets.length + 1}" Type="${DOC_RELS}/styles" Target="styles.xml"/></Relationships>`
    };
    worksheets.forEach((xml, index) => {
        files[`xl/worksheets/sheet${index + 1}.xml`] = xml;
    });
    files['xl/styles.xml'] = styles.xml();
    return zip(Object.entries(files).map(([path, text]) => ({ path, data: utf8(text) })));
}
