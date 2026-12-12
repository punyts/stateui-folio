/** The paper sizes a document can have */
export const PAPER_SIZES = ['letter', 'a4', 'legal'] as const;
export type PaperSize = (typeof PAPER_SIZES)[number];

/** The margins a document can have: Word's normal (1 inch), narrow (half an inch) and wide (1.5 inches at the sides) */
export const MARGINS = ['normal', 'narrow', 'wide'] as const;
export type Margins = (typeof MARGINS)[number];

/** How text goes around a picture, as Word names it */
export const WRAPS = ['inline', 'square', 'tight', 'behind', 'front'] as const;
export type Wrap = (typeof WRAPS)[number];

/** A piece of a running header or footer: text, or a field Word fills in on each page */
export type Inline = { text: string } | { field: 'page' | 'pages' | 'section' };

/** A running header or footer: what sits at the start of its line and what sits at the end */
export interface Running {
    start: Inline[];
    end: Inline[];
}

/** The level-1 to level-3 heading of a section, with its outline number already worked out (`1.2`), or none */
export interface HeadingBlock {
    kind: 'heading';
    level: 1 | 2 | 3;
    number: string;
    text: string;
}

/** A paragraph in one of the document's styles */
export interface ParagraphBlock {
    kind: 'paragraph';
    text: string;
    style?: 'normal' | 'title' | 'subtitle' | 'quote' | 'caption';
    align?: 'start' | 'center' | 'end';
}

/** A caption: its label (`Figure`, `Table`), the number Word counts again in a SEQ field, and the words after it */
export interface Caption {
    label: 'Figure' | 'Table';
    number: number;
    text: string;
}

/** A table: its header row and its rows of cell texts, with an optional caption drawn above it */
export interface TableBlock {
    kind: 'table';
    header: string[];
    rows: string[][];
    caption?: Caption;
}

/** A picture with its caption below it */
export interface FigureBlock {
    kind: 'figure';
    /** The picture as PNG bytes; without it only the caption is written */
    png?: Uint8Array;
    /** Its width as a share of the text width, 0.1 to 1 */
    width: number;
    /** Its height over its width */
    aspect: number;
    wrap: Wrap;
    side: 'start' | 'end';
    alt: string;
    caption?: Caption;
}

/** One entry of a table of contents, with the page it is on */
export interface ContentsEntry {
    level: 1 | 2 | 3;
    text: string;
    page: number;
}

/** A table of contents: a TOC field holding the entries it showed when written; Word fills it again on demand */
export interface ContentsBlock {
    kind: 'contents';
    entries: ContentsEntry[];
}

/** The start of a new page */
export interface PageBreakBlock {
    kind: 'pageBreak';
}

export type Block = HeadingBlock | ParagraphBlock | TableBlock | FigureBlock | ContentsBlock | PageBreakBlock;

/** A whole document, as `writeWordprocessing` takes it */
export interface FolioDocument {
    title: string;
    size: PaperSize;
    orientation: 'portrait' | 'landscape';
    margins: Margins;
    header?: Running;
    footer?: Running;
    /** Leaves the first page without the header, footer and watermark, as a title page is */
    differentFirst?: boolean;
    /** A word laid faint and diagonal behind every page's text, such as DRAFT */
    watermark?: string;
    /** The body text size in points, 8 to 16 (11 when left out); headings, captions and the running header and footer scale with it */
    points?: number;
    /** The first family of each is used */
    fonts?: { body?: string; heading?: string };
    /** Colours as six hex digits, with or without `#` */
    colors?: { text?: string; accent?: string; muted?: string };
    blocks: Block[];
}
