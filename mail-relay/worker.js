/* Everglade mail relay - Cloudflare Worker.
   Reads recent iCloud Mail headers for one client email address over IMAP.
   The iCloud email and app-specific password come in each request body and
   are never stored in the Worker. */

import { connect } from 'cloudflare:sockets';
import { quoteImapString, parseSearchIds, parseFetchHeaders } from './imap.js';

const IMAP_HOST = 'imap.mail.me.com';
const IMAP_PORT = 993;
const IMAP_TIMEOUT_MS = 20000;
const DEFAULT_ORIGINS = 'https://juk3p.github.io';
const MAX_ITEMS = 8;
const MAIL_HREF = 'https://www.icloud.com/mail/';
const EMAIL_RE = /^\S+@\S+\.\S+$/;

function corsFor(request, env) {
    const origin = request.headers.get('Origin') || '';
    const configured = (env && env.ALLOWED_ORIGINS) || DEFAULT_ORIGINS;
    const list = String(configured).split(',').map(function (s) { return s.trim(); }).filter(Boolean);
    if (!origin) return { allowed: true, headers: {} };
    if (list.indexOf(origin) === -1) return { allowed: false, headers: {} };
    return {
        allowed: true,
        headers: {
            'Access-Control-Allow-Origin': origin,
            'Access-Control-Allow-Headers': 'Content-Type',
            'Access-Control-Allow-Methods': 'POST, OPTIONS',
            'Vary': 'Origin'
        }
    };
}

function jsonResponse(body, status, headers) {
    return new Response(JSON.stringify(body), {
        status: status,
        headers: Object.assign({ 'Content-Type': 'application/json; charset=utf-8' }, headers || {})
    });
}

class ImapConnection {
    constructor(socket) {
        this.socket = socket;
        this.writer = socket.writable.getWriter();
        this.reader = socket.readable.getReader();
        this.buf = new Uint8Array(0);
    }

    async fill() {
        const chunk = await this.reader.read();
        if (chunk.done) throw new Error('imap-closed');
        const value = chunk.value;
        if (value && value.length) {
            const next = new Uint8Array(this.buf.length + value.length);
            next.set(this.buf);
            next.set(value, this.buf.length);
            this.buf = next;
        }
    }

    async readLineBytes() {
        while (true) {
            for (let i = 0; i + 1 < this.buf.length; i++) {
                if (this.buf[i] === 13 && this.buf[i + 1] === 10) {
                    const line = this.buf.slice(0, i);
                    this.buf = this.buf.slice(i + 2);
                    return line;
                }
            }
            await this.fill();
        }
    }

    async readBytes(count) {
        while (this.buf.length < count) await this.fill();
        const out = this.buf.slice(0, count);
        this.buf = this.buf.slice(count);
        return out;
    }

    async send(text) {
        await this.writer.write(new TextEncoder().encode(text + '\r\n'));
    }

    /* Send one tagged command and collect the full response text, including
       any IMAP literal blocks ({N} followed by N bytes). */
    async command(tag, text) {
        await this.send(tag + ' ' + text);
        const dec = new TextDecoder('utf-8');
        const parts = [];
        let total = 0;
        function push(bytes) {
            parts.push(bytes);
            total += bytes.length;
        }
        while (true) {
            const lineBytes = await this.readLineBytes();
            push(lineBytes);
            push(new Uint8Array([13, 10]));
            const line = dec.decode(lineBytes);
            const literal = line.match(/\{(\d+)\}$/);
            if (literal) {
                push(await this.readBytes(Number(literal[1])));
            }
            if (line.indexOf(tag + ' ') === 0) {
                const all = new Uint8Array(total);
                let offset = 0;
                parts.forEach(function (part) {
                    all.set(part, offset);
                    offset += part.length;
                });
                return { text: dec.decode(all), status: line };
            }
        }
    }

    close() {
        try { this.reader.releaseLock(); } catch (e) { /* ignore */ }
        try { this.writer.releaseLock(); } catch (e) { /* ignore */ }
        try { this.socket.close(); } catch (e) { /* ignore */ }
    }
}

async function imapSearch(user, pass, email) {
    const socket = connect({ hostname: IMAP_HOST, port: IMAP_PORT }, { secureTransport: 'on' });
    const conn = new ImapConnection(socket);
    const timer = setTimeout(function () {
        try { conn.close(); } catch (e) { /* ignore */ }
    }, IMAP_TIMEOUT_MS);

    try {
        const greeting = new TextDecoder('utf-8').decode(await conn.readLineBytes());
        if (!/^\* (OK|PREAUTH)/i.test(greeting)) throw new Error('imap-greeting');

        const login = await conn.command('a1', 'LOGIN ' + quoteImapString(user) + ' ' + quoteImapString(pass));
        if (!/^a1 OK/i.test(login.status)) {
            const authErr = new Error('imap-auth');
            authErr.auth = /^a1 NO/i.test(login.status);
            throw authErr;
        }

        const select = await conn.command('a2', 'SELECT INBOX');
        if (!/^a2 OK/i.test(select.status)) throw new Error('imap-select');

        const search = await conn.command(
            'a3',
            'SEARCH OR FROM ' + quoteImapString(email) + ' TO ' + quoteImapString(email)
        );
        if (!/^a3 OK/i.test(search.status)) throw new Error('imap-search');

        const ids = parseSearchIds(search.text);
        const newest = ids.slice(-MAX_ITEMS);
        let items = [];

        if (newest.length) {
            const fetch = await conn.command(
                'a4',
                'FETCH ' + newest.join(',') + ' (BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])'
            );
            if (!/^a4 OK/i.test(fetch.status)) throw new Error('imap-fetch');
            items = parseFetchHeaders(fetch.text).map(function (item, index) {
                return {
                    from: item.from,
                    subject: item.subject || '(No subject)',
                    date: item.date,
                    snippet: '',
                    href: MAIL_HREF,
                    index: index
                };
            });
            items.sort(function (a, b) {
                return (b.date - a.date) || (b.index - a.index);
            });
            items = items.map(function (item) {
                return { from: item.from, subject: item.subject, date: item.date, snippet: item.snippet, href: item.href };
            });
        }

        try { await conn.command('a5', 'LOGOUT'); } catch (e) { /* ignore */ }
        return items;
    } finally {
        clearTimeout(timer);
        conn.close();
    }
}

export default {
    async fetch(request, env) {
        const cors = corsFor(request, env);

        if (request.method === 'OPTIONS') {
            if (!cors.allowed) return jsonResponse({ ok: false, error: 'origin' }, 403);
            return new Response(null, { status: 204, headers: cors.headers });
        }

        if (request.method !== 'POST') {
            return jsonResponse({ ok: false, error: 'method' }, 405, cors.allowed ? cors.headers : {});
        }

        if (!cors.allowed) return jsonResponse({ ok: false, error: 'origin' }, 403);

        const url = new URL(request.url);
        if (url.pathname !== '/' && url.pathname !== '/search') {
            return jsonResponse({ ok: false, error: 'not-found' }, 404, cors.headers);
        }

        let body = null;
        try { body = await request.json(); } catch (e) { body = null; }

        const email = body && typeof body.email === 'string' ? body.email.trim() : '';
        const user = body && typeof body.user === 'string' ? body.user.trim() : '';
        const pass = body && typeof body.pass === 'string' ? body.pass.trim() : '';

        if (!EMAIL_RE.test(email) || !EMAIL_RE.test(user) || !pass || pass.length > 200 || /[\r\n]/.test(pass)) {
            return jsonResponse({ ok: false, error: 'bad-request' }, 400, cors.headers);
        }

        try {
            const items = await imapSearch(user, pass, email);
            return jsonResponse({ ok: true, items: items }, 200, cors.headers);
        } catch (err) {
            if (err && err.auth) {
                return jsonResponse({ ok: false, error: 'auth' }, 401, cors.headers);
            }
            return jsonResponse({ ok: false, error: 'imap' }, 502, cors.headers);
        }
    }
};
