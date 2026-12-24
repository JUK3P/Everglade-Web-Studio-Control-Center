/* Pure IMAP helpers for the Everglade mail relay.
   No Cloudflare imports here, so Node can import this file for tests. */

const UTF8 = new TextDecoder('utf-8');

function toBytes(input) {
    if (input instanceof Uint8Array) return input;
    if (typeof input === 'string') return new TextEncoder().encode(input);
    return new Uint8Array(0);
}

function bytesToLatin1(bytes) {
    let out = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
        out += String.fromCharCode.apply(null, bytes.subarray(i, Math.min(i + chunk, bytes.length)));
    }
    return out;
}

/* Put quotes around an IMAP string and escape backslashes and quotes.
   Line breaks are replaced with spaces so a value cannot add a command. */
export function quoteImapString(value) {
    const text = String(value == null ? '' : value).replace(/[\r\n]+/g, ' ');
    return '"' + text.replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
}

/* Read message ids from a SEARCH response: "* SEARCH 4 11 12". */
export function parseSearchIds(input) {
    const text = typeof input === 'string' ? input : bytesToLatin1(toBytes(input));
    const ids = [];
    const seen = {};
    const re = /^\* SEARCH\b([^\r\n]*)$/gim;
    let m;
    while ((m = re.exec(text))) {
        m[1].split(/\s+/).forEach(function (part) {
            if (!/^\d+$/.test(part)) return;
            const n = Number(part);
            if (!seen[n]) {
                seen[n] = true;
                ids.push(n);
            }
        });
    }
    ids.sort(function (a, b) { return a - b; });
    return ids;
}

/* Join folded header lines (lines that start with a space or tab). */
export function unfoldHeaders(text) {
    const lines = String(text == null ? '' : text).split(/\r?\n/);
    const out = [];
    lines.forEach(function (line) {
        if (!line) return;
        if (/^[ \t]/.test(line) && out.length) {
            out[out.length - 1] += ' ' + line.trim();
        } else {
            out.push(line);
        }
    });
    return out;
}

function decodeQuotedPrintable(str) {
    const bytes = [];
    for (let i = 0; i < str.length; i++) {
        const ch = str[i];
        if (ch === '_') {
            bytes.push(32);
            continue;
        }
        if (ch === '=' && /^[0-9A-Fa-f]{2}$/.test(str.slice(i + 1, i + 3))) {
            bytes.push(parseInt(str.slice(i + 1, i + 3), 16));
            i += 2;
            continue;
        }
        const code = str.charCodeAt(i);
        if (code < 128) {
            bytes.push(code);
        } else {
            new TextEncoder().encode(ch).forEach(function (b) { bytes.push(b); });
        }
    }
    return new Uint8Array(bytes);
}

function decodeBase64(str) {
    try {
        const bin = atob(str.replace(/\s+/g, ''));
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        return bytes;
    } catch (e) {
        return new Uint8Array(0);
    }
}

function decodeCharset(bytes, charset) {
    const name = String(charset || 'utf-8').replace(/[^A-Za-z0-9._-]/g, '') || 'utf-8';
    try {
        return new TextDecoder(name).decode(bytes);
    } catch (e) {
        try {
            return UTF8.decode(bytes);
        } catch (e2) {
            return '';
        }
    }
}

/* Decode RFC 2047 encoded words, for example "=?UTF-8?B?SGVsbG8=?=". */
export function decodeMimeWords(text) {
    const src = String(text == null ? '' : text);
    const re = /=\?([^?]+)\?([bBqQ])\?([^?]*)\?=/g;
    const parts = [];
    let last = 0;
    let m;
    while ((m = re.exec(src))) {
        if (m.index > last) parts.push({ encoded: false, text: src.slice(last, m.index) });
        const charset = m[1];
        const enc = m[2].toUpperCase();
        const payload = m[3];
        const bytes = enc === 'B' ? decodeBase64(payload) : decodeQuotedPrintable(payload);
        parts.push({ encoded: true, text: decodeCharset(bytes, charset) });
        last = m.index + m[0].length;
    }
    if (last < src.length) parts.push({ encoded: false, text: src.slice(last) });

    let out = '';
    for (let i = 0; i < parts.length; i++) {
        const part = parts[i];
        if (!part.encoded && /^\s+$/.test(part.text)) {
            const prev = parts[i - 1];
            const next = parts[i + 1];
            if (prev && next && prev.encoded && next.encoded) continue;
        }
        out += part.text;
    }
    return out;
}

function parseHeaderBlock(block) {
    const result = { from: '', subject: '', date: 0 };
    unfoldHeaders(block).forEach(function (line) {
        const idx = line.indexOf(':');
        if (idx <= 0) return;
        const key = line.slice(0, idx).trim().toLowerCase();
        const value = line.slice(idx + 1).trim();
        if (key === 'from' && !result.from) {
            result.from = decodeMimeWords(value);
        } else if (key === 'subject' && !result.subject) {
            result.subject = decodeMimeWords(value);
        } else if (key === 'date' && !result.date) {
            const ms = Date.parse(value);
            result.date = isNaN(ms) ? 0 : ms;
        }
    });
    return result;
}

/* Read FETCH responses that ask for BODY.PEEK[HEADER.FIELDS (...)].
   Each message part is an IMAP literal "{N}" followed by N bytes of headers. */
export function parseFetchHeaders(input) {
    const bytes = toBytes(input);
    const latin1 = bytesToLatin1(bytes);
    const re = /\* (\d+) FETCH \(BODY\[HEADER\.FIELDS[^\]]*\] \{(\d+)\}\r?\n/g;
    const items = [];
    let m;
    while ((m = re.exec(latin1))) {
        const len = Number(m[2]);
        const start = m.index + m[0].length;
        const end = Math.min(start + len, bytes.length);
        const block = UTF8.decode(bytes.slice(start, end));
        items.push(parseHeaderBlock(block));
        re.lastIndex = end;
    }
    return items;
}
