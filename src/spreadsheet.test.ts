import { writeSpreadsheet } from './spreadsheet.js';
import { unzip } from './zip.js';

const decoder = new TextDecoder();

function parts(bytes: Uint8Array): Map<string, string> {
    return new Map(unzip(bytes).map((entry) => [entry.path, decoder.decode(entry.data)]));
}

describe('writeSpreadsheet', () => {
    it('should write a workbook package with its cells, formulas and errors', () => {
        // Arrange
        const sheet = {
            name: 'Budget: 2026?',
            cells: [
                { column: 0, row: 0, value: 'Rent & food' },
                { column: 1, row: 0, value: 1200 },
                { column: 1, row: 1, value: 1500, formula: 'SUM(B1:B1)+300' },
                { column: 2, row: 1, value: true },
                { column: 3, row: 1, value: null, error: '#N/A', formula: 'XLOOKUP("x",A1:A2,B1:B2)' },
                { column: 27, row: 2, value: 'label', formula: 'IF(B1>1,"label","no")' }
            ]
        };

        // Act
        const files = parts(writeSpreadsheet({ sheets: [sheet] }));
        const worksheet = files.get('xl/worksheets/sheet1.xml') ?? '';

        // Assert
        expect([...files.keys()].sort()).toEqual(['[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
        expect(files.get('xl/workbook.xml')).toContain('<sheet name="Budget 2026" sheetId="1" r:id="rId1"/>');
        expect(worksheet).toContain('<c r="A1" t="inlineStr"><is><t xml:space="preserve">Rent &amp; food</t></is></c>');
        expect(worksheet).toContain('<c r="B1"><v>1200</v></c>');
        expect(worksheet).toContain('<c r="B2"><f>SUM(B1:B1)+300</f><v>1500</v></c>');
        expect(worksheet).toContain('<c r="C2" t="b"><v>1</v></c>');
        expect(worksheet).toContain('<c r="D2" t="e"><f>XLOOKUP(&quot;x&quot;,A1:A2,B1:B2)</f><v>#N/A</v></c>');
        expect(worksheet).toContain('<c r="AB3" t="str">');
    });

    it('should write each distinct style once, each border side by its weight, with widths, heights and frozen panes', () => {
        // Arrange
        const bold = { bold: true, fill: '#ffeeaa', numberFormat: '#,##0.00', align: 'end' as const };
        const sheet = {
            name: 'Sheet',
            cells: [
                { column: 0, row: 0, value: 1, style: bold },
                { column: 1, row: 0, value: 2, style: { ...bold } },
                { column: 2, row: 0, value: 3, style: { italic: true, borderTop: 'thin' as const, borderBottom: 'thick' as const, color: '#c00000' } }
            ],
            widths: { 0: 140 },
            heights: { 4: 40 },
            frozen: { rows: 1, columns: 2 }
        };

        // Act
        const files = parts(writeSpreadsheet({ sheets: [sheet] }));
        const styles = files.get('xl/styles.xml') ?? '';
        const worksheet = files.get('xl/worksheets/sheet1.xml') ?? '';

        // Assert
        expect(styles).toContain('<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>');
        expect(styles).toContain('<cellXfs count="3">');
        expect(styles).toContain('<fgColor rgb="FFFFEEAA"/>');
        expect(styles).toContain('<color rgb="FFC00000"/>');
        expect(styles).toContain('<border><left/><right/><top style="thin"><color auto="1"/></top><bottom style="medium"><color auto="1"/></bottom><diagonal/></border>');
        expect(worksheet).toContain('<c r="A1" s="1"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" s="2"><v>3</v></c>');
        expect(worksheet).toContain('<col min="1" max="1" width="20.71" customWidth="1"/>');
        expect(worksheet).toContain('<row r="5" ht="30" customHeight="1"></row>');
        expect(worksheet).toContain('<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>');
    });

    it('should write one tab per sheet in order, numbering a tab name another already has', () => {
        // Arrange
        const sheets = [
            { name: 'Budget', cells: [{ column: 0, row: 0, value: 1 }] },
            { name: 'Costs', cells: [{ column: 0, row: 0, value: 2, formula: 'Budget!A1+1' }] },
            { name: 'budget', cells: [] }
        ];

        // Act
        const files = parts(writeSpreadsheet({ sheets }));

        // Assert
        expect(files.get('xl/workbook.xml')).toContain('<sheets><sheet name="Budget" sheetId="1" r:id="rId1"/><sheet name="Costs" sheetId="2" r:id="rId2"/><sheet name="budget 2" sheetId="3" r:id="rId3"/></sheets>');
        expect(files.get('xl/_rels/workbook.xml.rels')).toContain('<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>');
        expect(files.get('xl/worksheets/sheet2.xml')).toContain('<c r="A1"><f>Budget!A1+1</f><v>2</v></c>');
        expect(files.get('[Content_Types].xml')).toContain('/xl/worksheets/sheet3.xml');
    });
    it('should write conditional formats after the cells, with a differential format for each look and in priority order', () => {
        // Arrange
        const sheet = {
            name: 'Budget',
            cells: [{ column: 1, row: 1, value: 120 }],
            conditionalFormats: [
                { range: 'B2:B9', rule: 'cellIs' as const, operator: 'greaterThan' as const, formulas: ['100'], style: { bold: true, fill: '#FDE2E2', color: '#B91C1C' } },
                { range: 'C2:C9', rule: 'containsText' as const, text: 'late', style: { italic: true } },
                { range: 'B2:B9', rule: 'top10' as const, rank: 3, bottom: true, style: { bold: true, fill: '#FDE2E2', color: '#B91C1C' } },
                { range: 'D2:D9', rule: 'colorScale' as const, colors: ['#22C55E', '#EAB308', '#EF4444'] },
                { range: 'E2:E9', rule: 'dataBar' as const, colors: ['#3B82F6'] },
                { range: '$A$2:$A$9', rule: 'expression' as const, formulas: ['$B2>$C2'] }
            ]
        };

        // Act
        const files = parts(writeSpreadsheet({ sheets: [sheet] }));

        // Assert
        const xml = files.get('xl/worksheets/sheet1.xml') ?? '';
        expect(xml).toContain('</sheetData><conditionalFormatting sqref="B2:B9"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting>');
        expect(xml).toContain('<cfRule type="containsText" dxfId="1" priority="2" operator="containsText" text="late"><formula>NOT(ISERROR(SEARCH(&quot;late&quot;,C2)))</formula></cfRule>');
        expect(xml).toContain('<cfRule type="top10" dxfId="0" priority="3" rank="3" bottom="1"/>');
        expect(xml).toContain('<colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FF22C55E"/><color rgb="FFEAB308"/><color rgb="FFEF4444"/></colorScale>');
        expect(xml).toContain('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF3B82F6"/></dataBar>');
        expect(xml).toContain('<conditionalFormatting sqref="A2:A9"><cfRule type="expression" dxfId="2" priority="6"><formula>$B2&gt;$C2</formula></cfRule>');
        expect(files.get('xl/styles.xml')).toContain('<dxfs count="3"><dxf><font><b/><color rgb="FFB91C1C"/></font><fill><patternFill><bgColor rgb="FFFDE2E2"/></patternFill></fill></dxf><dxf><font><i/></font></dxf><dxf></dxf></dxfs>');
    });
});
