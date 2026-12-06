/**
 * Inline Markdown emission: formatted text tokens -> Markdown with correctly nested markers.
 * Pure, no DOM and no `obsidian` import.
 */
export interface Fmt {
	b?: boolean; i?: boolean; s?: boolean; u?: boolean; hl?: boolean; sup?: boolean; sub?: boolean; code?: boolean;
}

/** `raw` tokens are already Markdown (links, embeds, footnote refs) and are never escaped or wrapped in code. */
export interface Token { text: string; fmt: Fmt; raw?: boolean }

const ORDER: Array<keyof Fmt> = ['b', 'i', 's', 'hl', 'u', 'sup', 'sub'];
const OPEN: Record<string, string> = { b: '**', i: '*', s: '~~', hl: '==', u: '<u>', sup: '<sup>', sub: '<sub>' };
const CLOSE: Record<string, string> = { b: '**', i: '*', s: '~~', hl: '==', u: '</u>', sup: '</sup>', sub: '</sub>' };

export interface InlineOptions { underline: boolean }

/** Escapes characters that would otherwise turn plain Word text into Markdown or Obsidian syntax. */
export function escapeText(t: string): string {
	return t
		.replace(/[\uFDD0\uFDD1]/g, '') // reserved as internal markers
		.replace(/\\/g, '\\\\')
		.replace(/([*_`[\]<>$|])/g, '\\$1')
		.replace(/#(?=[^\s#])/g, '\\#') // "#word" would become a tag
		.replace(/==/g, '\\=\\=')
		.replace(/~~/g, '\\~\\~')
		.replace(/%%/g, '\\%\\%');
}

/** Escapes block-level markers at the start of a line (headings, quotes, lists, rules). */
export function escapeLineStart(line: string): string {
	return line
		.replace(/^(\s*)([-+])(?=\s|$)/, '$1\\$2')
		.replace(/^(\s*)(\d+)([.)])(?=\s|$)/, '$1$2\\$3')
		.replace(/^(\s*)(#{1,6})(?=\s|$)/, '$1\\$2')
		.replace(/^(\s*)(>)/, '$1\\$2')
		.replace(/^(\s*)(-{3,}|_{3,}|\*{3,})\s*$/, '$1\\$2')
		.replace(/^(\s*)(`{3,}|~{3,})/, '$1\\$2');
}

function codeSpan(t: string): string {
	let fence = '`';
	while (t.includes(fence)) fence += '`';
	const pad = t.startsWith('`') || t.endsWith('`') ? ' ' : '';
	return `${fence}${pad}${t}${pad}${fence}`;
}

const keyOf = (f: Fmt) => ORDER.map((k) => (f[k] ? k : '')).join('') + (f.code ? 'c' : '');
const same = (a: Fmt, b: Fmt) => keyOf(a) === keyOf(b);
const inter = (a: Fmt, b: Fmt): Fmt => {
	const out: Fmt = {};
	for (const k of ORDER) if (a[k] && b[k]) out[k] = true;
	return out;
};

function effective(f: Fmt, opts: InlineOptions): Fmt {
	const out: Fmt = { ...f };
	if (!opts.underline) delete out.u;
	if (out.sup && out.sub) delete out.sub;
	return out;
}

/**
 * Splits leading/trailing whitespace off formatted tokens (Markdown markers must touch text),
 * gives whitespace-only stretches the formatting shared by both neighbours, merges equal neighbours.
 */
export function normalize(tokens: Token[], opts: InlineOptions): Token[] {
	const split: Token[] = [];
	for (const tk of tokens) {
		if (!tk.text) continue;
		const fmt = effective(tk.fmt, opts);
		if (tk.raw || fmt.code) { split.push({ ...tk, fmt }); continue; }
		const m = /^(\s*)([\s\S]*?)(\s*)$/.exec(tk.text);
		const [, lead = '', core = '', trail = ''] = m ?? [];
		if (lead) split.push({ text: lead, fmt: {}, });
		if (core) split.push({ text: core, fmt });
		if (trail) split.push({ text: trail, fmt: {} });
	}
	// whitespace tokens inherit what both sides share, so "**a b**" stays one span
	for (let i = 0; i < split.length; i++) {
		const t = split[i];
		if (t.raw || t.fmt.code || t.text.trim()) continue;
		let p = i - 1; while (p >= 0 && !split[p].text.trim() && !split[p].raw) p--;
		let n = i + 1; while (n < split.length && !split[n].text.trim() && !split[n].raw) n++;
		const pf = p >= 0 && !split[p].raw && !split[p].fmt.code ? split[p].fmt : {};
		const nf = n < split.length && !split[n].raw && !split[n].fmt.code ? split[n].fmt : {};
		t.fmt = inter(pf, nf);
	}
	const merged: Token[] = [];
	for (const t of split) {
		const last = merged[merged.length - 1];
		if (last && !last.raw && !t.raw && same(last.fmt, t.fmt)) last.text += t.text;
		else merged.push({ ...t, fmt: { ...t.fmt } });
	}
	return merged;
}

/** Emits tokens as Markdown. Markers are opened/closed as a stack so overlapping formats nest correctly. */
export function emitInline(tokens: Token[], opts: InlineOptions): string {
	const list = normalize(tokens, opts);
	let out = '';
	const stack: Array<keyof Fmt> = [];
	const closeTo = (keep: (k: keyof Fmt) => boolean) => {
		// close from the top until every open marker is wanted; reopen the wanted ones we had to close
		let idx = stack.findIndex((k) => !keep(k));
		if (idx < 0) return;
		const reopen = stack.slice(idx).filter(keep);
		while (stack.length > idx) out += CLOSE[stack.pop() as string];
		for (const k of reopen) { out += OPEN[k as string]; stack.push(k); }
	};
	for (const t of list) {
		const f = t.raw ? {} : t.fmt;
		const want = (k: keyof Fmt) => !!f[k];
		if (t.raw) {
			// raw Markdown can sit inside emphasis (e.g. a bold link), so only close what it does not carry
			closeTo(() => true);
			out += t.text;
			continue;
		}
		closeTo(want);
		for (const k of ORDER) if (f[k] && !stack.includes(k)) { out += OPEN[k as string]; stack.push(k); }
		out += f.code ? codeSpan(t.text) : escapeText(t.text);
	}
	while (stack.length) out += CLOSE[stack.pop() as string];
	return out;
}

/** Plain text of tokens, for headings in links, titles and table-of-contents anchors. */
export function plainText(tokens: Token[]): string {
	return tokens.filter((t) => !t.raw).map((t) => t.text).join('');
}
