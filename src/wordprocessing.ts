import type { Block, Caption, ContentsBlock, FigureBlock, FolioDocument, Inline, Running, TableBlock } from './model.js';
import { utf8 } from './utf8.js';
import { zip } from './zip.js';
import type { ZipEntry } from './zip.js';

/** Twips (1/1440 inch) of each paper size, portrait: width and height */
const PAPER: Readonly<Record<FolioDocument['size'], readonly [number, number]>> = {
    letter: [12240, 15840],
    a4: [11906, 16838],
    legal: [12240, 20160]
};

/** Twips of each margin setting: top and bottom, then the sides */
const MARGIN: Readonly<Record<FolioDocument['margins'], readonly [number, number]>> = {
    normal: [1440, 1440],
    narrow: [720, 720],
    wide: [1440, 2160]
};

/** EMUs (the unit of DrawingML) in a twip */
const EMU_PER_TWIP = 635;

const NS = {
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    v: 'urn:schemas-microsoft-com:vml',
    o: 'urn:schemas-microsoft-com:office:office',
    w10: 'urn:schemas-microsoft-com:office:word'
} as const;

const REL = {
    document: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
    core: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
    styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
    settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
    header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
    footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
    image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
} as const;

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** Text made safe for XML: the five characters that mean markup are written as entities, and control characters dropped */
export function escapeXml(text: string): string {
    return text
        .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}

const namespaces = (...names: (keyof typeof NS)[]): string => names.map((name) => `xmlns:${name}="${NS[name]}"`).join(' ');

/** The first family of a CSS font list, without quotes; Calibri or Cambria when there is none */
function firstFamily(list: string | undefined, fallback: string): string {
    const first = (list ?? '').split(',')[0]?.trim().replace(/^['"]|['"]$/g, '') ?? '';
    return first === '' || /^(serif|sans-serif|monospace|system-ui)$/.test(first) ? fallback : first;
}

/** Six hex digits for a colour, or the fallback */
function hex(color: string | undefined, fallback: string): string {
    const value = (color ?? '').replace(/^#/, '');
    return /^[0-9a-fA-F]{6}$/.test(value) ? value.toUpperCase() : fallback;
}

const run = (text: string, props = ''): string =>
    `<w:r>${props === '' ? '' : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;

const field = (instruction: string, shown: string): string =>
    `<w:fldSimple w:instr="${escapeXml(` ${instruction} `)}">${run(shown)}</w:fldSimple>`;

const ALIGN = { start: 'left', center: 'center', end: 'right' } as const;
const STYLE = { normal: 'Normal', title: 'Title', subtitle: 'Subtitle', quote: 'Quote', caption: 'Caption' } as const;

function paragraph(style: string, content: string, extra = ''): string {
    return `<w:p><w:pPr><w:pStyle w:val="${style}"/>${extra}</w:pPr>${content}</w:p>`;
}

function captionParagraph(caption: Caption): string {
    const label = caption.label;
    const words = caption.text === '' ? '' : `. ${caption.text}`;
    return paragraph('Caption', `${run(`${label} `)}${field(`SEQ ${label} \\* ARABIC`, String(caption.number))}${run(words)}`, caption.label === 'Table' ? '<w:keepNext/>' : '');
}

/** The text width of the page in twips: the paper's width less both side margins */
function textWidth(document: FolioDocument): number {
    const [width, height] = PAPER[document.size];
    const across = document.orientation === 'landscape' ? height : width;
    return across - 2 * MARGIN[document.margins][1];
}

function table(block: TableBlock, width: number): string {
    const columns = Math.max(block.header.length, ...block.rows.map((row) => row.length), 1);
    const cellWidth = Math.floor(width / columns);
    const cell = (text: string, header: boolean): string =>
        `<w:tc><w:tcPr><w:tcW w:w="${cellWidth}" w:type="dxa"/></w:tcPr>${paragraph('Normal', run(text, header ? '<w:b/>' : ''), '<w:spacing w:after="0"/>')}</w:tc>`;
    const row = (cells: string[], header: boolean): string =>
        `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${Array.from({ length: columns }, (_, index) => cell(cells[index] ?? '', header)).join('')}</w:tr>`;
    const grid = `<w:tblGrid>${Array.from({ length: columns }, () => `<w:gridCol w:w="${cellWidth}"/>`).join('')}</w:tblGrid>`;
    const rows = [...(block.header.length > 0 ? [row(block.header, true)] : []), ...block.rows.map((cells) => row(cells, false))];
    const body = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${width}" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>${grid}${rows.join('')}</w:tbl>`;
    //a paragraph after a table keeps two tables, or a table and a page break, apart
    return `${block.caption ? captionParagraph(block.caption) : ''}${body}<w:p/>`;
}

interface Media {
    id: string;
    path: string;
    data: Uint8Array;
}

function picture(block: FigureBlock, media: Media, index: number, width: number): string {
    const cx = Math.round(Math.min(Math.max(block.width, 0.1), 1) * width * EMU_PER_TWIP);
    const cy = Math.round(cx * (Number.isFinite(block.aspect) && block.aspect > 0 ? block.aspect : 0.75));
    const name = `Picture ${index}`;
    const graphic =
        `<a:graphic ${namespaces('a')}><a:graphicData uri="${NS.pic}"><pic:pic ${namespaces('pic')}>` +
        `<pic:nvPicPr><pic:cNvPr id="${index}" name="${escapeXml(media.path.slice(media.path.lastIndexOf('/') + 1))}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${media.id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        '</pic:pic></a:graphicData></a:graphic>';
    const docPr = `<wp:docPr id="${index}" name="${name}" descr="${escapeXml(block.alt)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks ${namespaces('a')} noChangeAspect="1"/></wp:cNvGraphicFramePr>`;
    if (block.wrap === 'inline') {
        return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${docPr}${graphic}</wp:inline></w:drawing></w:r>`;
    }
    const distance = 114300;
    const wrap =
        block.wrap === 'square'
            ? '<wp:wrapSquare wrapText="bothSides"/>'
            : block.wrap === 'tight'
              ? '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>'
              : '<wp:wrapNone/>';
    return (
        `<w:r><w:drawing><wp:anchor distT="0" distB="${distance}" distL="${distance}" distR="${distance}" simplePos="0" relativeHeight="${251658240 + index}" behindDoc="${block.wrap === 'behind' ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1">` +
        `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>${block.side === 'start' ? 'left' : 'right'}</wp:align></wp:positionH>` +
        `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
        `${wrap}${docPr}${graphic}</wp:anchor></w:drawing></w:r>`
    );
}

function contents(block: ContentsBlock, width: number): string {
    const begin = '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>';
    const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const tabs = `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${width}"/></w:tabs>`;
    if (block.entries.length === 0) return `<w:p>${begin}${end}</w:p>`;
    return block.entries
        .map((entry, index) => {
            const first = index === 0 ? begin : '';
            const last = index === block.entries.length - 1 ? end : '';
            return paragraph(`TOC${entry.level}`, `${first}${run(entry.text)}<w:r><w:tab/></w:r>${run(String(entry.page))}${last}`, tabs);
        })
        .join('');
}

function blocksXml(document: FolioDocument, media: Media[]): string {
    const width = textWidth(document);
    let pictures = 0;
    return document.blocks
        .map((block: Block): string => {
            switch (block.kind) {
                case 'heading': {
                    const words = block.number === '' ? block.text : `${block.number}  ${block.text}`;
                    return paragraph(`Heading${block.level}`, run(words));
                }
                case 'paragraph':
                    return paragraph(STYLE[block.style ?? 'normal'], run(block.text), block.align === undefined || block.align === 'start' ? '' : `<w:jc w:val="${ALIGN[block.align]}"/>`);
                case 'table':
                    return table(block, width);
                case 'figure': {
                    const caption = block.caption ? captionParagraph(block.caption) : '';
                    if (block.png === undefined) return caption;
                    pictures += 1;
                    const item: Media = { id: `rIdImage${pictures}`, path: `media/image${pictures}.png`, data: block.png };
                    media.push(item);
                    const holder = paragraph('Normal', picture(block, item, pictures, width), block.wrap === 'inline' ? '<w:keepNext/><w:jc w:val="center"/>' : '');
                    return `${holder}${caption}`;
                }
                case 'contents':
                    return contents(block, width);
                case 'pageBreak':
                    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
            }
        })
        .join('');
}

function inlines(parts: readonly Inline[]): string {
    return parts
        .map((part) => {
            if ('text' in part) return run(part.text);
            if (part.field === 'page') return field('PAGE', '1');
            if (part.field === 'pages') return field('NUMPAGES', '1');
            return field('STYLEREF "Heading 1"', '');
        })
        .join('');
}

const WATERMARK_TYPE =
    '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas>' +
    ['sum #0 0 10800', 'prod #0 2 1', 'sum 21600 0 @1', 'sum 0 0 @2', 'sum 21600 0 @3', 'if @0 @3 0', 'if @0 21600 @1', 'if @0 0 @2', 'if @0 @4 21600', 'mid @5 @6', 'mid @8 @5', 'mid @7 @8', 'mid @6 @7', 'sum @6 0 @5']
        .map((eqn) => `<v:f eqn="${eqn}"/>`)
        .join('') +
    '</v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';

function watermark(text: string, font: string): string {
    return (
        `<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:pict>${WATERMARK_TYPE}` +
        '<v:shape id="Watermark" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f">' +
        `<v:fill opacity=".5"/><v:textpath style="font-family:&quot;${escapeXml(font)}&quot;;font-size:1pt" string="${escapeXml(text)}"/></v:shape></w:pict></w:r></w:p>`
    );
}

function runningPart(kind: 'hdr' | 'ftr', running: Running | undefined, width: number, mark: string): string {
    const style = kind === 'hdr' ? 'Header' : 'Footer';
    const line = running === undefined ? '' : paragraph(style, `${inlines(running.start)}<w:r><w:tab/></w:r>${inlines(running.end)}`, `<w:tabs><w:tab w:val="clear" w:pos="4680"/><w:tab w:val="clear" w:pos="9360"/><w:tab w:val="right" w:pos="${width}"/></w:tabs>`);
    const body = `${mark}${line}` || '<w:p/>';
    return `${XML_HEAD}<w:${kind} ${namespaces('w', 'r', 'v', 'o', 'w10')}>${body}</w:${kind}>`;
}

function styles(document: FolioDocument): string {
    const body = firstFamily(document.fonts?.body, 'Calibri');
    const heading = firstFamily(document.fonts?.heading, body);
    const text = hex(document.colors?.text, '1F1F1F');
    const accent = hex(document.colors?.accent, '2F5496');
    const muted = hex(document.colors?.muted, '595959');
    const points = typeof document.points === 'number' && Number.isFinite(document.points) ? Math.min(16, Math.max(8, document.points)) : 11;
    /** Half-points of a size given for 11-point body text, scaled to the document's body size */
    const sz = (at11: number): number => Math.round((at11 * points) / 11);
    const fonts = (family: string): string => `<w:rFonts w:ascii="${escapeXml(family)}" w:hAnsi="${escapeXml(family)}" w:eastAsia="${escapeXml(family)}" w:cs="${escapeXml(family)}"/>`;
    const style = (id: string, name: string, ppr: string, rpr: string, extra = ''): string =>
        `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>${extra}<w:qFormat/><w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;
    const headingStyle = (level: 1 | 2 | 3, size: number, color: string): string =>
        style(`Heading${level}`, `heading ${level}`, `<w:keepNext/><w:keepLines/><w:spacing w:before="${level === 1 ? 360 : 240}" w:after="120"/><w:outlineLvl w:val="${level - 1}"/>`, `${fonts(heading)}<w:b/><w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`);
    const toc = (level: 1 | 2 | 3): string => style(`TOC${level}`, `toc ${level}`, `<w:spacing w:after="60"/><w:ind w:left="${(level - 1) * 240}"/>`, '');
    return (
        `${XML_HEAD}<w:styles ${namespaces('w')}>` +
        `<w:docDefaults><w:rPrDefault><w:rPr>${fonts(body)}<w:color w:val="${text}"/><w:sz w:val="${sz(22)}"/><w:szCs w:val="${sz(22)}"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>` +
        '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
        style('Title', 'Title', '<w:spacing w:after="240"/>', `${fonts(heading)}<w:b/><w:color w:val="${accent}"/><w:sz w:val="${sz(56)}"/><w:szCs w:val="${sz(56)}"/>`) +
        style('Subtitle', 'Subtitle', '<w:spacing w:after="240"/>', `<w:color w:val="${muted}"/><w:sz w:val="${sz(28)}"/><w:szCs w:val="${sz(28)}"/>`) +
        headingStyle(1, sz(32), accent) +
        headingStyle(2, sz(26), text) +
        headingStyle(3, sz(24), text) +
        style('Quote', 'Quote', '<w:ind w:left="720" w:right="720"/>', `<w:i/><w:color w:val="${muted}"/>`) +
        style('Caption', 'caption', '<w:spacing w:before="60" w:after="200"/><w:jc w:val="center"/>', `<w:i/><w:color w:val="${muted}"/><w:sz w:val="${sz(18)}"/><w:szCs w:val="${sz(18)}"/>`) +
        style('Header', 'header', '<w:spacing w:after="0"/>', `<w:color w:val="${muted}"/><w:sz w:val="${sz(18)}"/><w:szCs w:val="${sz(18)}"/>`) +
        style('Footer', 'footer', '<w:spacing w:after="0"/>', `<w:color w:val="${muted}"/><w:sz w:val="${sz(18)}"/><w:szCs w:val="${sz(18)}"/>`) +
        toc(1) +
        toc(2) +
        toc(3) +
        '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>' +
        ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>`).join('') +
        '</w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
        '</w:styles>'
    );
}

function relationships(items: readonly { id: string; type: string; target: string }[]): string {
    return `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items
        .map((item) => `<Relationship Id="${item.id}" Type="${item.type}" Target="${escapeXml(item.target)}"/>`)
        .join('')}</Relationships>`;
}

/**
 * The bytes of `document` as an ECMA-376 WordprocessingML package, which Word, LibreOffice and Pages open: the blocks
 * in order, the paper size, orientation and margins, styles from the fonts and colours, a running header and footer
 * (page, page count and section as fields), a first page without them when `differentFirst`, a watermark on every
 * page that has the header, tables with a repeated header row, pictures (PNG) with their wrap, numbered captions as
 * SEQ fields and a table of contents as a TOC field. Word refreshes the fields when it opens the file. Text is
 * escaped; nothing in the model is written as markup. Pure: the same document always gives the same bytes
 */
export function writeWordprocessing(document: FolioDocument): Uint8Array {
    const encoder = { encode: utf8 };
    const width = textWidth(document);
    const [paperWidth, paperHeight] = PAPER[document.size];
    const landscape = document.orientation === 'landscape';
    const [vertical, sides] = MARGIN[document.margins];
    const media: Media[] = [];
    const body = blocksXml(document, media);
    const font = firstFamily(document.fonts?.heading ?? document.fonts?.body, 'Calibri');
    const mark = document.watermark === undefined || document.watermark.trim() === '' ? '' : watermark(document.watermark, font);
    const first = document.differentFirst === true;

    const section =
        '<w:sectPr>' +
        '<w:headerReference w:type="default" r:id="rIdHeader1"/>' +
        (first ? '<w:headerReference w:type="first" r:id="rIdHeader2"/>' : '') +
        '<w:footerReference w:type="default" r:id="rIdFooter1"/>' +
        (first ? '<w:footerReference w:type="first" r:id="rIdFooter2"/>' : '') +
        `<w:pgSz w:w="${landscape ? paperHeight : paperWidth}" w:h="${landscape ? paperWidth : paperHeight}"${landscape ? ' w:orient="landscape"' : ''}/>` +
        `<w:pgMar w:top="${vertical}" w:right="${sides}" w:bottom="${vertical}" w:left="${sides}" w:header="720" w:footer="720" w:gutter="0"/>` +
        (first ? '<w:titlePg/>' : '') +
        '</w:sectPr>';
    const documentXml = `${XML_HEAD}<w:document ${namespaces('w', 'r', 'wp', 'a', 'pic', 'v', 'o', 'w10')}><w:body>${body}${section}</w:body></w:document>`;

    const parts: { id: string; type: string; target: string }[] = [
        { id: 'rIdStyles', type: REL.styles, target: 'styles.xml' },
        { id: 'rIdSettings', type: REL.settings, target: 'settings.xml' },
        { id: 'rIdHeader1', type: REL.header, target: 'header1.xml' },
        { id: 'rIdFooter1', type: REL.footer, target: 'footer1.xml' },
        ...(first
            ? [
                  { id: 'rIdHeader2', type: REL.header, target: 'header2.xml' },
                  { id: 'rIdFooter2', type: REL.footer, target: 'footer2.xml' }
              ]
            : []),
        ...media.map((item) => ({ id: item.id, type: REL.image, target: item.path }))
    ];
    const overrides = [
        ['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
        ['/word/styles.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'],
        ['/word/settings.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'],
        ['/word/header1.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'],
        ['/word/footer1.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'],
        ...(first
            ? [
                  ['/word/header2.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'],
                  ['/word/footer2.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml']
              ]
            : []),
        ['/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml']
    ];
    const contentTypes =
        `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
        overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join('') +
        '</Types>';
    const core =
        `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">` +
        `<dc:title>${escapeXml(document.title)}</dc:title></cp:coreProperties>`;
    const settings = `${XML_HEAD}<w:settings ${namespaces('w')}><w:updateFields w:val="true"/><w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;

    const text = (path: string, value: string): ZipEntry => ({ path, data: encoder.encode(value) });
    const entries: ZipEntry[] = [
        text('[Content_Types].xml', contentTypes),
        text('_rels/.rels', relationships([
            { id: 'rId1', type: REL.document, target: 'word/document.xml' },
            { id: 'rId2', type: REL.core, target: 'docProps/core.xml' }
        ])),
        text('docProps/core.xml', core),
        text('word/document.xml', documentXml),
        text('word/_rels/document.xml.rels', relationships(parts)),
        text('word/styles.xml', styles(document)),
        text('word/settings.xml', settings),
        text('word/header1.xml', runningPart('hdr', document.header, width, mark)),
        text('word/footer1.xml', runningPart('ftr', document.footer, width, '')),
        ...(first ? [text('word/header2.xml', runningPart('hdr', undefined, width, '')), text('word/footer2.xml', runningPart('ftr', undefined, width, ''))] : []),
        ...media.map((item) => ({ path: `word/${item.path}`, data: item.data }))
    ];
    return zip(entries);
}
