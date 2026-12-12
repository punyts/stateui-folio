import type { FolioDocument } from './model.js';
import { escapeXml, writeWordprocessing } from './wordprocessing.js';
import { crc32, unzip, zip } from './zip.js';

const decoder = new TextDecoder();

function parts(document: FolioDocument): Map<string, string> {
    return new Map(unzip(writeWordprocessing(document)).map((entry) => [entry.path, entry.path.endsWith('.png') ? `png:${entry.data.length}` : decoder.decode(entry.data)]));
}

const BASE: FolioDocument = { title: 'Primer', size: 'letter', orientation: 'portrait', margins: 'normal', blocks: [] };

describe('zip', () => {
    it('should give back the entries it stored, with their CRC-32', () => {
        // Arrange
        const entries = [
            { path: 'a.txt', data: new TextEncoder().encode('hello') },
            { path: 'dir/b.bin', data: new Uint8Array([0, 1, 2, 255]) }
        ];

        // Act
        const archive = zip(entries);
        const back = unzip(archive);

        // Assert
        expect(back.map((entry) => entry.path)).toEqual(['a.txt', 'dir/b.bin']);
        expect(Array.from(back[1]?.data ?? [])).toEqual([0, 1, 2, 255]);
        expect(crc32(new TextEncoder().encode('hello'))).toBe(0x3610a686);
    });
});

describe('writeWordprocessing', () => {
    it('should write the package parts with the paper, margins and styles of the document', () => {
        // Arrange
        const document: FolioDocument = { ...BASE, size: 'a4', orientation: 'landscape', margins: 'narrow', fonts: { body: "Cambria, Georgia, 'Times New Roman', serif" }, colors: { accent: '#2f5496' } };

        // Act
        const files = parts(document);

        // Assert
        expect([...files.keys()]).toEqual([
            '[Content_Types].xml',
            '_rels/.rels',
            'docProps/core.xml',
            'word/document.xml',
            'word/_rels/document.xml.rels',
            'word/styles.xml',
            'word/settings.xml',
            'word/header1.xml',
            'word/footer1.xml'
        ]);
        expect(files.get('word/document.xml')).toContain('<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>');
        expect(files.get('word/document.xml')).toContain('<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"');
        expect(files.get('word/styles.xml')).toContain('w:ascii="Cambria"');
        expect(files.get('word/styles.xml')).toContain('<w:color w:val="2F5496"/>');
        expect(files.get('docProps/core.xml')).toContain('<dc:title>Primer</dc:title>');
    });

    it('should scale the text sizes of every style to the body size of the document', () => {
        // Arrange
        const document: FolioDocument = { ...BASE, points: 12 };

        // Act
        const styles = parts(document).get('word/styles.xml') ?? '';

        // Assert
        expect(styles).toContain('<w:sz w:val="24"/>');
        expect(styles).toContain('<w:sz w:val="61"/>');
        expect(parts({ ...BASE, points: 40 }).get('word/styles.xml')).toContain('<w:sz w:val="32"/><w:szCs w:val="32"/><w:lang');
    });

    it('should write headings, paragraphs, a table with a header row and captions as SEQ fields, escaping every text', () => {
        // Arrange
        const document: FolioDocument = {
            ...BASE,
            blocks: [
                { kind: 'heading', level: 1, number: '1', text: 'What is <entanglement>?' },
                { kind: 'paragraph', text: 'A & B', align: 'center' },
                { kind: 'table', header: ['Bound', 'Value'], rows: [['Classical', '2']], caption: { label: 'Table', number: 1, text: 'CHSH bounds' } },
                { kind: 'pageBreak' }
            ]
        };

        // Act
        const xml = parts(document).get('word/document.xml') ?? '';

        // Assert
        expect(xml).toContain('<w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">1  What is &lt;entanglement&gt;?</w:t>');
        expect(xml).toContain('<w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">A &amp; B</w:t>');
        expect(xml).toContain('<w:trPr><w:tblHeader/></w:trPr>');
        expect(xml).toContain('<w:fldSimple w:instr=" SEQ Table \\* ARABIC ">');
        expect(xml).toContain('<w:br w:type="page"/>');
        expect(xml).not.toContain('<entanglement>');
    });

    it('should place a picture inline or anchored with the wrap asked for, and add it to the package', () => {
        // Arrange
        const png = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
        const document: FolioDocument = {
            ...BASE,
            blocks: [
                { kind: 'figure', png, width: 1, aspect: 0.5, wrap: 'inline', side: 'end', alt: 'Pair', caption: { label: 'Figure', number: 1, text: 'An entangled pair' } },
                { kind: 'figure', png, width: 0.5, aspect: 1, wrap: 'square', side: 'end', alt: 'EPR' },
                { kind: 'figure', png, width: 0.5, aspect: 1, wrap: 'behind', side: 'start', alt: 'Back' }
            ]
        };

        // Act
        const files = parts(document);
        const xml = files.get('word/document.xml') ?? '';

        // Assert
        expect(xml).toContain('<wp:inline');
        expect(xml).toContain('<wp:extent cx="5943600" cy="2971800"/>');
        expect(xml).toContain('<wp:wrapSquare wrapText="bothSides"/>');
        expect(xml).toContain('<wp:align>right</wp:align>');
        expect(xml).toContain('behindDoc="1"');
        expect(xml).toContain('<w:fldSimple w:instr=" SEQ Figure \\* ARABIC ">');
        expect(files.get('word/media/image3.png')).toBe('png:8');
        expect(files.get('word/_rels/document.xml.rels')).toContain('Target="media/image1.png"');
        expect(files.get('[Content_Types].xml')).toContain('<Default Extension="png" ContentType="image/png"/>');
    });

    it('should write the running header and footer with page fields, a watermark and a title page without them', () => {
        // Arrange
        const document: FolioDocument = {
            ...BASE,
            differentFirst: true,
            watermark: 'DRAFT',
            header: { start: [{ text: 'Quantum Entanglement' }], end: [{ field: 'section' }] },
            footer: { start: [{ text: 'December 2026' }], end: [{ text: 'Page ' }, { field: 'page' }, { text: ' of ' }, { field: 'pages' }] }
        };

        // Act
        const files = parts(document);

        // Assert
        expect(files.get('word/header1.xml')).toContain('string="DRAFT"');
        expect(files.get('word/header1.xml')).toContain('STYLEREF &quot;Heading 1&quot;');
        expect(files.get('word/footer1.xml')).toContain('<w:fldSimple w:instr=" PAGE ">');
        expect(files.get('word/footer1.xml')).toContain('<w:fldSimple w:instr=" NUMPAGES ">');
        expect(files.get('word/header2.xml')).not.toContain('DRAFT');
        expect(files.get('word/document.xml')).toContain('<w:titlePg/>');
        expect(files.get('word/document.xml')).toContain('<w:headerReference w:type="first" r:id="rIdHeader2"/>');
    });

    it('should write a table of contents as a TOC field holding the entries and their pages', () => {
        // Arrange
        const document: FolioDocument = {
            ...BASE,
            blocks: [{ kind: 'contents', entries: [{ level: 1, text: '1  Basics', page: 3 }, { level: 2, text: '1.1  States', page: 3 }] }]
        };

        // Act
        const xml = parts(document).get('word/document.xml') ?? '';

        // Assert
        expect(xml).toContain('TOC \\o "1-3"');
        expect(xml).toContain('<w:pStyle w:val="TOC2"/>');
        expect(xml.indexOf('fldCharType="begin"')).toBeLessThan(xml.indexOf('fldCharType="end"'));
    });

    it('should give the same bytes for the same document', () => {
        // Arrange and Act
        const first = writeWordprocessing({ ...BASE, blocks: [{ kind: 'paragraph', text: 'x' }] });
        const second = writeWordprocessing({ ...BASE, blocks: [{ kind: 'paragraph', text: 'x' }] });

        // Assert
        expect(Array.from(first)).toEqual(Array.from(second));
    });
});

describe('escapeXml', () => {
    it('should write the markup characters as entities and drop control characters', () => {
        // Arrange and Act
        const escaped = escapeXml(`<a href="x">'&'\u0001</a>`);

        // Assert
        expect(escaped).toBe('&lt;a href=&quot;x&quot;&gt;&apos;&amp;&apos;&lt;/a&gt;');
    });
});
