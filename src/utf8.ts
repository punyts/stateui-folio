/** The UTF-8 bytes of `text`; written here so the library needs neither the DOM's nor Node's encoder types */
export function utf8(text: string): Uint8Array {
    const bytes: number[] = [];
    for (const char of text) {
        const code = char.codePointAt(0) as number;
        if (code < 0x80) bytes.push(code);
        else if (code < 0x800) bytes.push(0xc0 | (code >> 6), 0x80 | (code & 0x3f));
        else if (code < 0x10000) bytes.push(0xe0 | (code >> 12), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
        else bytes.push(0xf0 | (code >> 18), 0x80 | ((code >> 12) & 0x3f), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
    }
    return Uint8Array.from(bytes);
}

/** The text of UTF-8 `bytes` */
export function fromUtf8(bytes: Uint8Array): string {
    let text = '';
    for (let at = 0; at < bytes.length; ) {
        const first = bytes[at] as number;
        const need = first < 0x80 ? 0 : first < 0xe0 ? 1 : first < 0xf0 ? 2 : 3;
        let code = need === 0 ? first : first & (0x3f >> need);
        for (let index = 1; index <= need; index++) code = (code << 6) | ((bytes[at + index] as number) & 0x3f);
        text += String.fromCodePoint(code);
        at += need + 1;
    }
    return text;
}
