import { DocxPackage, isMonospaceFont, Rels, StyleInfo } from './package';
import { emitInline, escapeLineStart, Fmt, plainText, Token } from './inline';
import { attr, child, descendants, flag, kids, local, textOf } from './xml';
import { ommlPlainText, ommlToLatex } from './math';

export interface ConvertOptions {
	/** Pro: keep Word comments as CriticMarkup comments. */
	keepComments: boolean;
	/** Pro: keep tracked changes as CriticMarkup insertions/deletions instead of accepting them. */
	keepRevisions: boolean;
	/** Pro: equations as LaTeX ($...$). Free: equations as plain text. */
	equationsAsLatex: boolean;
	/** The Word "Title" style becomes a level-1 heading. */
	titleAsHeading: boolean;
	/** Keep underline as <u>…</u>. */
	underline: boolean;
	/** One list nesting level. */
	indent: string;
	/** Base for image file names, e.g. "Report" -> "Report-1.png". */
	mediaBaseName: string;
}

export const DEFAULT_CONVERT_OPTIONS: ConvertOptions = {
	keepComments: false, keepRevisions: false, equationsAsLatex: false, titleAsHeading: true, underline: true, indent: '\t', mediaBaseName: 'image',
};

export interface MediaFile { id: number; zipPath: string; name: string; ext: string; data: Uint8Array; alt: string }

export interface ConvertStats {
	paragraphs: number; headings: number; listItems: number; tables: number; images: number; footnotes: number; links: number;
	comments: number; revisions: number; equations: number; charts: number; textBoxes: number; tocSkipped: number; legacyImages: number;
	missingImages: number; nestedTables: number; words: number;
}

export interface ConvertResult {
	/** Markdown body. Images are placeholders `\uFDD0IMG<id>\uFDD0`; see `resolveMedia`. */
	body: string;
	media: MediaFile[];
	stats: ConvertStats;
	title: string;
	headings: string[];
}

export const IMG_RE = /\uFDD0IMG(\d+)\uFDD0/g;
const ANCHOR_RE = /\uFDD0A([^\uFDD0|]*)\|([^\uFDD0]*)\uFDD0/g;

type Rev = 'ins' | 'del' | undefined;
interface Item extends Token { link?: string; anchor?: string; rev?: Rev }

type Block =
	| { kind: 'para'; md: string }
	| { kind: 'heading'; level: number; md: string; plain: string }
	| { kind: 'list'; level: number; marker: string; md: string }
	| { kind: 'quote'; md: string }
	| { kind: 'code'; text: string }
	| { kind: 'math'; latex: string }
	| { kind: 'table'; md: string };

interface Field { instr: string; phase: 'instr' | 'result'; kind: 'link' | 'toc' | 'other'; href?: string; anchor?: string }

interface PartCtx { rels: Rels }

const EXT_OK = new Set(['png', 'jpg', 'jpeg', 'gif', 'bmp', 'svg', 'webp', 'avif', 'tif', 'tiff']);
const LEGACY = new Set(['emf', 'wmf', 'emz', 'wmz']);

export class DocxConverter {
	private stats: ConvertStats = {
		paragraphs: 0, headings: 0, listItems: 0, tables: 0, images: 0, footnotes: 0, links: 0, comments: 0, revisions: 0,
		equations: 0, charts: 0, textBoxes: 0, tocSkipped: 0, legacyImages: 0, missingImages: 0, nestedTables: 0, words: 0,
	};
	private media: MediaFile[] = [];
	private mediaByPath = new Map<string, MediaFile>();
	private fields: Field[] = [];
	private listCounters = new Map<string, number[]>();
	private noteOrder: Array<{ kind: 'footnote' | 'endnote'; id: string; n: number }> = [];
	private noteNumbers = new Map<string, number>();
	private anchors = new Map<string, string>();
	private pendingBlocks: Block[] = [];
	private headings: string[] = [];
	private seenComments = new Set<string>();

	constructor(private pkg: DocxPackage, private opts: ConvertOptions) {}

	convert(): ConvertResult {
		const body = child(this.pkg.document.documentElement, 'body');
		const blocks = body ? this.blocks(body, { rels: this.pkg.rels }) : [];
		let md = joinBlocks(blocks, this.opts.indent);
		const notes = this.renderNotes();
		if (notes) md += `\n\n${notes}`;
		md = this.resolveAnchors(md);
		const title = this.pkg.core.title || this.headings[0] || '';
		this.stats.comments = this.pkg.comments.size;
		return { body: md.trim() + '\n', media: this.media, stats: this.stats, title, headings: this.headings };
	}

	// ---------- blocks ----------

	private blocks(container: Element, ctx: PartCtx): Block[] {
		const out: Block[] = [];
		for (const el of kids(container)) {
			switch (local(el)) {
				case 'p': {
					const b = this.paragraph(el, ctx);
					if (b) out.push(b);
					if (this.pendingBlocks.length) { out.push(...this.pendingBlocks); this.pendingBlocks = []; }
					break;
				}
				case 'tbl': out.push(...this.table(el, ctx)); break;
				case 'sdt': {
					const gallery = attr(descendants(child(el, 'sdtPr') ?? el, 'docPartGallery')[0], 'val') ?? '';
					if (/table of contents/i.test(gallery)) { this.stats.tocSkipped++; break; }
					const content = child(el, 'sdtContent');
					if (content) out.push(...this.blocks(content, ctx));
					break;
				}
				case 'customXml': case 'smartTag': case 'ins': case 'moveTo':
					out.push(...this.blocks(el, ctx)); break;
				case 'del': case 'moveFrom':
					if (this.opts.keepRevisions) out.push(...this.blocks(el, ctx));
					break;
				case 'oMathPara': {
					const latex = this.mathBlock(el);
					if (latex) out.push(latex);
					break;
				}
				case 'AlternateContent': {
					const pick = child(el, 'Choice') ?? child(el, 'Fallback');
					if (pick) out.push(...this.blocks(pick, ctx));
					break;
				}
				default: break; // sectPr, bookmarks between paragraphs, etc.
			}
		}
		return out;
	}

	private styleChain(id: string | null): StyleInfo[] {
		const chain: StyleInfo[] = [];
		let cur = id ?? this.pkg.defaultParagraphStyle;
		for (let i = 0; cur && i < 12; i++) {
			const s = this.pkg.styles.get(cur);
			if (!s || chain.includes(s)) break;
			chain.push(s);
			cur = s.basedOn;
		}
		return chain;
	}

	private headingLevel(pPr: Element | null, chain: StyleInfo[]): number | 'title' | null {
		const direct = attr(child(pPr, 'outlineLvl'), 'val');
		if (direct !== null && /^\d$/.test(direct)) return Number(direct) < 9 ? Math.min(6, Number(direct) + 1) : null;
		for (const s of chain) {
			const n = s.name.trim();
			const m = /^heading\s*([1-9])$/i.exec(n) ?? /^heading([1-9])$/i.exec(s.id);
			if (m) return Math.min(6, Number(m[1]));
			if (/^title$/i.test(n)) return 'title';
			if (s.outlineLevel !== null && s.outlineLevel < 9) return Math.min(6, s.outlineLevel + 1);
		}
		return null;
	}

	private paragraph(p: Element, ctx: PartCtx): Block | null {
		const pPr = child(p, 'pPr');
		const chain = this.styleChain(attr(child(pPr, 'pStyle'), 'val'));
		const styleName = chain[0]?.name ?? '';
		// bookmarks inside the paragraph (targets of internal links)
		const bookmarks = kids(p).filter((k) => local(k) === 'bookmarkStart').map((b) => attr(b, 'name') ?? '').filter((n) => n && n !== '_GoBack');

		const items = this.inlineItems(p, ctx);
		if (items === 'skip') return null;
		const level = this.headingLevel(pPr, chain);
		const plain = plainText(items).replace(/\s+/g, ' ').trim();
		const hasRaw = items.some((t) => t.raw && t.text.trim());
		if (!plain && !hasRaw) return null;
		this.stats.paragraphs++;
		this.stats.words += plain ? plain.split(/\s+/).length : 0;

		if (level !== null && !(level === 'title' && !this.opts.titleAsHeading) && plain) {
			const lvl = level === 'title' ? 1 : level;
			this.stats.headings++;
			this.headings.push(plain);
			for (const b of bookmarks) this.anchors.set(b, plain);
			// headings carry no bold/italic markers (they are already styled)
			const md = this.renderItems(items.map((t) => (t.raw ? t : { ...t, fmt: { ...t.fmt, b: false, i: false } })), ' ');
			return { kind: 'heading', level: lvl, md, plain };
		}
		for (const b of bookmarks) this.anchors.set(b, plain);
		if (level === 'title' && plain) {
			return { kind: 'para', md: `**${this.renderItems(items, ' ')}**` };
		}

		// lists
		const numPr = child(pPr, 'numPr');
		let numId = attr(child(numPr, 'numId'), 'val');
		let ilvl = Number(attr(child(numPr, 'ilvl'), 'val') ?? NaN);
		if (numId === null) for (const s of chain) if (s.numId !== null) { numId = s.numId; if (Number.isNaN(ilvl)) ilvl = s.numLevel; break; }
		if (Number.isNaN(ilvl)) {
			// "List Bullet 2", "List Number 3": Word's built-in list styles carry the level in the name.
			const m = chain.map((s) => /^list (?:bullet|number|continue|paragraph)? ?(\d)$/i.exec(s.name)).find(Boolean);
			ilvl = m ? Math.max(0, Number(m[1]) - 1) : 0;
		}
		if (numId !== null && numId !== '0') {
			// Built-in "List Bullet 2" styles often point at a one-level list; use its level 0 format, keep the nesting.
			const defs = this.pkg.numbering.levels.get(numId);
			const lvl = defs?.get(ilvl) ?? defs?.get(0);
			if (lvl && lvl.format !== 'none') {
				this.stats.listItems++;
				const marker = lvl.format === 'bullet' ? (checkboxMarker(lvl.text) ?? '-') : `${this.nextNumber(numId, ilvl, lvl.start)}.`;
				return { kind: 'list', level: Math.min(ilvl, 8), marker, md: this.renderItems(items, '\n') };
			}
		}

		// code: a code-like style, or every visible character in a monospace font
		const codeStyle = chain.some((s) => /(code|source|preformatted|verbatim|plain text|listing|monospace)/i.test(s.name)) || chain.some((s) => s.monospace);
		const textItems = items.filter((t) => !t.raw && t.text.trim());
		if (codeStyle || (textItems.length && textItems.every((t) => t.fmt.code))) {
			return { kind: 'code', text: items.filter((t) => !t.raw || t.text === '\n').map((t) => t.text).join('') };
		}
		if (chain.some((s) => /^(quote|intense quote|block text|quotations?|block quote|zitat|cita|citation)$/i.test(s.name.trim()))) {
			return { kind: 'quote', md: this.renderItems(items, '\n') };
		}
		void styleName;
		return { kind: 'para', md: this.renderItems(items, '\n') };
	}

	private nextNumber(numId: string, ilvl: number, start: number): number {
		const c = this.listCounters.get(numId) ?? [];
		c[ilvl] = (c[ilvl] ?? start - 1) + 1;
		c.length = ilvl + 1; // a higher-level item restarts deeper levels
		this.listCounters.set(numId, c);
		return c[ilvl];
	}

	/** Renders inline items. `\n` raw tokens become `lineBreak`. Links, anchors and revisions wrap their spans. */
	private renderItems(items: Item[], lineBreak: string): string {
		const inline = { underline: this.opts.underline };
		let out = '';
		let i = 0;
		while (i < items.length) {
			const first = items[i];
			let j = i;
			while (j < items.length && items[j].link === first.link && items[j].anchor === first.anchor && items[j].rev === first.rev) j++;
			const span = items.slice(i, j).map((t) => (t.raw && t.text === '\n' ? { ...t, text: '\uFDD1' } : t));
			let md = emitInline(span, inline).replace(/\uFDD1/g, lineBreak === '\n' ? '\n' : lineBreak);
			if (first.link) {
				// Google Docs often puts the spaces around a link inside the hyperlink element.
				const { lead, core, trail } = peelSpace(md);
				const label = core || escapeUrlLabel(first.link);
				md = `${lead}[${label}](${formatUrl(first.link)})${core ? trail : ''}`;
				this.stats.links++;
			} else if (first.anchor !== undefined) {
				const { lead, core, trail } = peelSpace(md);
				md = `${lead}\uFDD0A${first.anchor}|${core}\uFDD0${trail}`;
			}
			if (first.rev === 'ins' && md.trim()) md = `{++${md}++}`;
			if (first.rev === 'del' && md.trim()) md = `{--${md}--}`;
			out += md;
			i = j;
		}
		return out;
	}

	// ---------- inline ----------

	private inlineItems(p: Element, ctx: PartCtx): Item[] | 'skip' {
		const items: Item[] = [];
		const before = this.fields.some((f) => f.kind === 'toc' && f.phase === 'result');
		this.collect(p, ctx, items, { rev: undefined });
		const after = this.fields.some((f) => f.kind === 'toc' && f.phase === 'result');
		// a paragraph that is entirely inside a TOC field is dropped
		if (before && after && !items.some((t) => t.text.trim() && !t.raw)) return 'skip';
		if (before && after) return 'skip';
		return items;
	}

	private inToc(): boolean {
		return this.fields.some((f) => f.kind === 'toc' && f.phase === 'result');
	}

	private fieldLink(): { link?: string; anchor?: string } {
		for (let k = this.fields.length - 1; k >= 0; k--) {
			const f = this.fields[k];
			if (f.phase === 'result' && f.kind === 'link') return f.href ? { link: f.href } : { anchor: f.anchor ?? '' };
		}
		return {};
	}

	private inFieldInstr(): boolean {
		const top = this.fields[this.fields.length - 1];
		return !!top && top.phase === 'instr';
	}

	private collect(el: Element, ctx: PartCtx, items: Item[], st: { rev: Rev; link?: string; anchor?: string }): void {
		for (const k of kids(el)) {
			switch (local(k)) {
				case 'r': this.run(k, ctx, items, st); break;
				case 'hyperlink': {
					const rid = attr(k, 'id', 'r');
					const anchorName = attr(k, 'anchor');
					const rel = rid ? ctx.rels.get(rid) : undefined;
					if (rel && rel.external) this.collect(k, ctx, items, { ...st, link: rel.target + (anchorName ? `#${anchorName}` : '') });
					else if (anchorName) this.collect(k, ctx, items, { ...st, anchor: anchorName });
					else this.collect(k, ctx, items, st);
					break;
				}
				case 'ins': case 'moveTo':
					this.stats.revisions++;
					this.collect(k, ctx, items, { ...st, rev: this.opts.keepRevisions ? 'ins' : st.rev });
					break;
				case 'del': case 'moveFrom':
					this.stats.revisions++;
					if (this.opts.keepRevisions) this.collect(k, ctx, items, { ...st, rev: 'del' });
					break;
				case 'smartTag': case 'customXml': case 'dir': case 'bdo':
					this.collect(k, ctx, items, st); break;
				case 'sdt': { const c = child(k, 'sdtContent'); if (c) this.collect(c, ctx, items, st); break; }
				case 'fldSimple': {
					const instr = attr(k, 'instr') ?? '';
					const m = /^\s*HYPERLINK\s+"([^"]*)"(.*)$/i.exec(instr);
					if (/^\s*TOC\b/i.test(instr)) { this.stats.tocSkipped++; break; }
					if (m && m[1]) this.collect(k, ctx, items, { ...st, link: m[1] });
					else this.collect(k, ctx, items, st);
					break;
				}
				case 'oMath': this.inlineMath(k, items); break;
				case 'oMathPara': {
					const b = this.mathBlock(k);
					if (b) this.pendingBlocks.push(b);
					break;
				}
				case 'AlternateContent': { const pick = child(k, 'Choice') ?? child(k, 'Fallback'); if (pick) this.collect(pick, ctx, items, st); break; }
				default: break; // pPr, bookmarks, proofErr, commentRangeStart/End, permStart ...
			}
		}
	}

	private runFmt(rPr: Element | null): Fmt {
		const f: Fmt = {};
		const rStyle = attr(child(rPr, 'rStyle'), 'val');
		const cs = rStyle ? this.pkg.styles.get(rStyle) : undefined;
		if (cs) {
			if (cs.bold || /^(strong|bold)$/i.test(cs.name)) f.b = true;
			if (cs.italic || /^(emphasis|italic)$/i.test(cs.name)) f.i = true;
			if (cs.monospace || /(code|verbatim|html (code|keyboard|typewriter|variable))/i.test(cs.name)) f.code = true;
		}
		if (!rPr) return f;
		const on = (n: string) => { const e = child(rPr, n); return e ? flag(e) : undefined; };
		// Word bolds or italicizes East Asian text with w:bCs / w:iCs and may omit w:b / w:i.
		const b = on('b');
		const bCs = on('bCs');
		if (b !== undefined) f.b = b;
		else if (bCs) f.b = true;
		const i = on('i');
		const iCs = on('iCs');
		if (i !== undefined) f.i = i;
		else if (iCs) f.i = true;
		if (on('strike') || on('dstrike')) f.s = true;
		const u = child(rPr, 'u');
		if (u && (attr(u, 'val') ?? 'single') !== 'none') f.u = true;
		const hl = child(rPr, 'highlight');
		if (hl && (attr(hl, 'val') ?? 'none') !== 'none') f.hl = true;
		else {
			// Google Docs exports the highlight tool as run shading, not w:highlight.
			const shd = child(rPr, 'shd');
			const fill = (attr(shd, 'fill') ?? '').toUpperCase();
			if (shd && (attr(shd, 'val') ?? '') !== 'nil' && fill && fill !== 'AUTO' && fill !== 'FFFFFF') f.hl = true;
		}
		const va = attr(child(rPr, 'vertAlign'), 'val');
		if (va === 'superscript') f.sup = true;
		if (va === 'subscript') f.sub = true;
		const fonts = child(rPr, 'rFonts');
		if (isMonospaceFont(attr(fonts, 'ascii') ?? attr(fonts, 'hAnsi'))) f.code = true;
		return f;
	}

	private run(r: Element, ctx: PartCtx, items: Item[], st: { rev: Rev; link?: string; anchor?: string }): void {
		const rPr = child(r, 'rPr');
		if (rPr && (flag(child(rPr, 'vanish')) && child(rPr, 'vanish')) ) return; // hidden text
		const fmt = this.runFmt(rPr);
		const push = (text: string, raw = false) => {
			if (this.inToc() || this.inFieldInstr()) return;
			const fl = this.fieldLink();
			items.push({ text, fmt, raw, rev: st.rev, link: st.link ?? fl.link, anchor: st.link ? undefined : st.anchor ?? fl.anchor });
		};
		for (const k of kids(r)) {
			switch (local(k)) {
				case 't': push(textOf(k)); break;
				case 'delText': if (st.rev === 'del') push(textOf(k)); break;
				case 'tab': case 'ptab': push(' '); break;
				case 'br': case 'cr': {
					const type = attr(k, 'type');
					// A page break is not kept as layout, but it must not glue the words on either side.
					if (type === 'page' || type === 'column') { push('\n\n', true); break; }
					push('\n', true);
					break;
				}
				case 'noBreakHyphen': push('-'); break;
				case 'softHyphen': break;
				case 'sym': {
					const font = attr(k, 'font') ?? '';
					const code = parseInt(attr(k, 'char') ?? '', 16);
					if (!/symbol|wingdings|webdings/i.test(font) && code > 31) push(String.fromCodePoint(code > 0xf000 ? code - 0xf000 : code));
					break;
				}
				case 'fldChar': {
					const type = attr(k, 'fldCharType');
					if (type === 'begin') this.fields.push({ instr: '', phase: 'instr', kind: 'other' });
					else if (type === 'separate') {
						const f = this.fields[this.fields.length - 1];
						if (f) {
							f.phase = 'result';
							const m = /^\s*HYPERLINK\s+(?:\\l\s+)?"([^"]*)"/i.exec(f.instr);
							if (/^\s*TOC\b/i.test(f.instr)) { f.kind = 'toc'; this.stats.tocSkipped++; }
							else if (m) {
								f.kind = 'link';
								if (/\\l/.test(f.instr.split('"')[0] ?? '') || /^\s*HYPERLINK\s+\\l/i.test(f.instr)) f.anchor = m[1];
								else f.href = m[1];
							}
						}
					} else if (type === 'end') this.fields.pop();
					break;
				}
				case 'instrText': { const f = this.fields[this.fields.length - 1]; if (f && f.phase === 'instr') f.instr += textOf(k); break; }
				case 'footnoteReference': case 'endnoteReference': {
					const kind = local(k) === 'footnoteReference' ? 'footnote' : 'endnote';
					const id = attr(k, 'id');
					if (id === null) break;
					const key = `${kind}:${id}`;
					let n = this.noteNumbers.get(key);
					if (n === undefined) { n = this.noteNumbers.size + 1; this.noteNumbers.set(key, n); this.noteOrder.push({ kind, id, n }); }
					this.stats.footnotes++;
					push(`[^${n}]`, true);
					break;
				}
				case 'commentReference': {
					const id = attr(k, 'id');
					if (id === null || !this.opts.keepComments || this.seenComments.has(id)) break;
					this.seenComments.add(id);
					const c = this.pkg.comments.get(id);
					if (!c) break;
					const text = kids(c.body).filter((e) => local(e) === 'p').map((e) => textOf(e).trim()).filter(Boolean).join(' ').replace(/<</g, '‹‹').replace(/>>/g, '››');
					push(`{>>${c.author ? `${c.author}: ` : ''}${text}<<}`, true);
					break;
				}
				case 'drawing': this.drawing(k, ctx, push); break;
				case 'pict': this.pict(k, ctx, push); break;
				case 'object': {
					const img = descendants(k, 'imagedata')[0];
					if (img) this.image(attr(img, 'id', 'r'), ctx, attr(img, 'title') ?? '', push);
					break;
				}
				case 'AlternateContent': {
					const choice = child(k, 'Choice');
					const useChoice = choice && descendants(choice, 'blip').length > 0;
					const pick = useChoice ? choice : child(k, 'Fallback') ?? choice;
					if (pick) this.run(pick, ctx, items, st);
					break;
				}
				case 'oMath': this.inlineMath(k, items); break;
				default: break;
			}
		}
	}

	private inlineMath(m: Element, items: Item[]): void {
		if (this.inToc()) return;
		this.stats.equations++;
		if (this.opts.equationsAsLatex) {
			const latex = ommlToLatex(m);
			if (latex) items.push({ text: `$${latex}$`, fmt: {}, raw: true });
		} else {
			const t = ommlPlainText(m);
			if (t) items.push({ text: t, fmt: { i: true } });
		}
	}

	private mathBlock(el: Element): Block | null {
		const maths = descendants(el, 'oMath');
		if (!maths.length) return null;
		this.stats.equations += maths.length;
		if (this.opts.equationsAsLatex) {
			const latex = maths.map((m) => ommlToLatex(m)).filter(Boolean).join(' \\\\ ');
			return latex ? { kind: 'math', latex } : null;
		}
		const text = maths.map((m) => ommlPlainText(m)).join('  ');
		return text ? { kind: 'para', md: `*${escapeMd(text)}*` } : null;
	}

	// ---------- images ----------

	private drawing(d: Element, ctx: PartCtx, push: (t: string, raw?: boolean) => void): void {
		const docPr = descendants(d, 'docPr')[0];
		const alt = (attr(docPr, 'descr') ?? attr(docPr, 'title') ?? '').trim();
		const blip = descendants(d, 'blip')[0];
		if (blip) {
			const link = attr(blip, 'link', 'r');
			const embed = attr(blip, 'embed', 'r');
			if (embed) this.image(embed, ctx, alt, push);
			else if (link) { const rel = ctx.rels.get(link); if (rel?.external && /^https?:/i.test(rel.target)) push(`![${escapeMd(alt)}](${formatUrl(rel.target)})`, true); else this.stats.missingImages++; }
			return;
		}
		if (descendants(d, 'chart').length || descendants(d, 'relIds').length) { this.stats.charts++; return; }
		const box = descendants(d, 'txbxContent')[0];
		if (box) this.textBox(box, ctx);
	}

	private pict(p: Element, ctx: PartCtx, push: (t: string, raw?: boolean) => void): void {
		const img = descendants(p, 'imagedata')[0];
		if (img) { this.image(attr(img, 'id', 'r'), ctx, attr(img, 'title') ?? '', push); return; }
		const box = descendants(p, 'txbxContent')[0];
		if (box) this.textBox(box, ctx);
	}

	private textBox(box: Element, ctx: PartCtx): void {
		this.stats.textBoxes++;
		const saved = this.pendingBlocks;
		this.pendingBlocks = [];
		const inner = this.blocks(box, ctx);
		this.pendingBlocks = saved;
		const md = joinBlocks(inner, this.opts.indent);
		if (md.trim()) this.pendingBlocks.push({ kind: 'quote', md });
	}

	private image(rid: string | null, ctx: PartCtx, alt: string, push: (t: string, raw?: boolean) => void): void {
		const rel = rid ? ctx.rels.get(rid) : undefined;
		if (!rel || rel.external) { this.stats.missingImages++; return; }
		let m = this.mediaByPath.get(rel.target);
		if (!m) {
			const data = this.pkg.files[rel.target];
			if (!data) { this.stats.missingImages++; return; }
			const ext = (rel.target.split('.').pop() ?? 'bin').toLowerCase();
			if (LEGACY.has(ext)) this.stats.legacyImages++;
			else if (!EXT_OK.has(ext)) this.stats.legacyImages++;
			const id = this.media.length + 1;
			m = { id, zipPath: rel.target, ext, data, alt, name: `${this.opts.mediaBaseName}-${id}.${ext}` };
			this.media.push(m);
			this.mediaByPath.set(rel.target, m);
		}
		this.stats.images++;
		push(`\uFDD0IMG${m.id}\uFDD0`, true);
	}

	// ---------- tables ----------

	private table(tbl: Element, ctx: PartCtx): Block[] {
		const rows: string[][] = [];
		const rowEls = kids(tbl).filter((k) => local(k) === 'tr' || local(k) === 'sdt' || local(k) === 'ins' || local(k) === 'customXml')
			.flatMap((k) => (local(k) === 'tr' ? [k] : descendants(k, 'tr')));
		const cellBlocks: Block[][][] = [];
		for (const tr of rowEls) {
			const trPr = child(tr, 'trPr');
			const gridCount = (name: string) => {
				const n = Number(attr(child(trPr, name), 'val') ?? 0);
				return Number.isFinite(n) && n > 0 ? Math.floor(n) : 0;
			};
			// Word omits a vertically merged cell and records the gap as gridBefore. Without it, later columns shift left.
			const before = gridCount('gridBefore');
			const after = gridCount('gridAfter');
			const row: string[] = Array.from({ length: before }, () => '');
			const rowBlocks: Block[][] = Array.from({ length: before }, () => []);
			const cells = kids(tr).flatMap((k) => (local(k) === 'tc' ? [k] : local(k) === 'sdt' || local(k) === 'customXml' ? descendants(k, 'tc') : []));
			for (const tc of cells) {
				const tcPr = child(tc, 'tcPr');
				const span = Math.max(1, Number(attr(child(tcPr, 'gridSpan'), 'val') ?? 1) || 1);
				const vm = child(tcPr, 'vMerge');
				const continued = vm && (attr(vm, 'val') ?? 'continue') === 'continue';
				let content = '';
				let blocks: Block[] = [];
				if (!continued) {
					if (kids(tc).some((k) => local(k) === 'tbl')) this.stats.nestedTables++;
					blocks = this.cellBlocks(tc, ctx);
					content = blocks.map(cellText).filter(Boolean).join('<br>');
				}
				row.push(content);
				rowBlocks.push(blocks);
				for (let s = 1; s < span; s++) { row.push(''); rowBlocks.push([]); }
			}
			for (let s = 0; s < after; s++) { row.push(''); rowBlocks.push([]); }
			rows.push(row);
			cellBlocks.push(rowBlocks);
		}
		if (!rows.length) return [];
		const width = Math.max(...rows.map((r) => r.length));
		// a single-cell table is usually a box around text: keep it as a quote
		if (width === 1 && rows.length === 1) {
			const inner = joinBlocks(cellBlocks[0]?.[0] ?? [], this.opts.indent);
			return inner.trim() ? [{ kind: 'quote', md: inner }] : [];
		}
		this.stats.tables++;
		const pad = (r: string[]) => { const c = r.slice(); while (c.length < width) c.push(''); return c; };
		const line = (r: string[]) => `| ${pad(r).map((c) => c.replace(/\\?\|/g, (m) => (m === '|' ? '\\|' : m)).replace(/\n/g, '<br>')).join(' | ')} |`;
		const out = [line(rows[0]), `| ${Array(width).fill('---').join(' | ')} |`, ...rows.slice(1).map(line)];
		return [{ kind: 'table', md: out.join('\n') }];
	}

	private cellBlocks(tc: Element, ctx: PartCtx): Block[] {
		const out: Block[] = [];
		for (const k of kids(tc)) {
			if (local(k) === 'p') { const b = this.paragraph(k, ctx); if (b) out.push(b); if (this.pendingBlocks.length) { out.push(...this.pendingBlocks); this.pendingBlocks = []; } }
			else if (local(k) === 'tbl') {
				// nested table: flatten its cells into text
				for (const p of descendants(k, 'p')) { const b = this.paragraph(p, ctx); if (b) out.push(b); }
			} else if (local(k) === 'sdt') { const c = child(k, 'sdtContent'); if (c) out.push(...this.blocks(c, ctx)); }
		}
		return out;
	}

	// ---------- notes and anchors ----------

	private renderNotes(): string {
		const lines: string[] = [];
		for (let i = 0; i < this.noteOrder.length; i++) {
			const { kind, id, n } = this.noteOrder[i];
			const el = (kind === 'footnote' ? this.pkg.footnotes : this.pkg.endnotes).get(id);
			if (!el) continue;
			const ctx: PartCtx = { rels: kind === 'footnote' ? this.pkg.footnoteRels : this.pkg.endnoteRels };
			const blocks = this.blocks(el, ctx); // may register further notes (rare), handled by the loop
			const md = joinBlocks(blocks, this.opts.indent).trim().split('\n').map((l, idx) => (idx === 0 ? l : l ? `    ${l}` : l)).join('\n');
			lines.push(`[^${n}]: ${md}`);
		}
		return lines.join('\n');
	}

	private resolveAnchors(md: string): string {
		return md.replace(ANCHOR_RE, (_m, name: string, label: string) => {
			const heading = this.anchors.get(name);
		if (!heading || !this.headings.includes(heading)) return label;
		this.stats.links++;
		const target = heading.replace(/[#|^[\]]/g, ' ').replace(/\s+/g, ' ').trim();
			const plainLabel = label.replace(/\\(.)/g, '$1').trim();
			return plainLabel === target ? `[[#${target}]]` : `[[#${target}\\|${plainLabel}]]`.replace('\\|', '|');
		});
	}
}

/** Checklist glyphs Google Docs stores in numbering.xml rather than in the paragraph. */
function checkboxMarker(lvlText: string): string | null {
	const t = lvlText.trim();
	if (t === '☐' || t === '□') return '- [ ]';
	if (t === '☒' || t === '☑' || t === '✓' || t === '✔') return '- [x]';
	return null;
}

function peelSpace(md: string): { lead: string; core: string; trail: string } {
	const core = md.trim();
	if (!core) return { lead: '', core: '', trail: '' };
	const start = md.indexOf(core);
	return { lead: md.slice(0, start), core, trail: md.slice(start + core.length) };
}

function escapeMd(t: string): string {
	return t.replace(/([\\*_`[\]<>$|#])/g, '\\$1');
}

function escapeUrlLabel(u: string): string {
	return escapeMd(u.replace(/^mailto:/i, ''));
}

/** URLs with spaces or parentheses go in angle brackets so Markdown keeps them whole. */
export function formatUrl(u: string): string {
	const url = u.trim();
	return /[\s()<>]/.test(url) ? `<${url.replace(/</g, '%3C').replace(/>/g, '%3E')}>` : url;
}

function cellText(b: Block): string {
	switch (b.kind) {
		case 'heading': return `**${b.md}**`;
		case 'list': return `${b.marker === '-' ? '•' : b.marker} ${b.md}`;
		case 'code': return b.text ? '`' + b.text.replace(/`/g, '\u02cb').replace(/\n/g, ' ') + '`' : '';
		case 'math': return `$${b.latex}$`;
		case 'table': return '';
		default: return b.md;
	}
}

const isOrdered = (line: string) => /^\s*\d+\./.test(line);

/** Joins blocks with the right spacing; consecutive code paragraphs become one fenced block. */
export function joinBlocks(blocks: Block[], indent = '\t'): string {
	const out: Array<{ kind: Block['kind']; text: string; lines?: string[]; level?: number }> = [];
	for (const b of blocks) {
		if (b.kind === 'code') {
			const last = out[out.length - 1];
			if (last && last.kind === 'code' && last.lines) last.lines.push(...b.text.split('\n'));
			else out.push({ kind: 'code', text: '', lines: b.text.split('\n') });
			continue;
		}
		let text: string;
		switch (b.kind) {
			case 'heading': text = `${'#'.repeat(b.level)} ${b.md.replace(/\n/g, ' ').trim()}`; break;
			case 'list': {
				const pre = indent.repeat(b.level);
				const cont = indent.repeat(b.level + 1);
				const lines = b.md.split('\n');
				text = `${pre}${b.marker} ${escapeLineStart(lines[0] ?? '').trimStart()}` + lines.slice(1).map((l) => `\n${cont}${escapeLineStart(l)}`).join('');
				break;
			}
			case 'quote': text = b.md.split('\n').map((l) => (l ? `> ${l}` : '>')).join('\n'); break;
			case 'math': text = `$$\n${b.latex}\n$$`; break;
			case 'table': text = b.md; break;
			default: {
				// Word checkbox symbols at the start of a paragraph become Obsidian tasks.
				const task = /^([☐☒☑✓✔])[\t ]*/.exec(b.md);
				if (task) {
					const lines = b.md.slice(task[0].length).split('\n');
					text = `- [${task[1] === '☐' ? ' ' : 'x'}] ${escapeLineStart(lines[0] ?? '')}` + lines.slice(1).map((l) => `\n${indent}${escapeLineStart(l)}`).join('');
					out.push({ kind: 'list', text, level: 0 });
					continue;
				}
				text = b.md.split('\n').map((l) => escapeLineStart(l)).join('\n');
			}
		}
		out.push({ kind: b.kind, text, level: b.kind === 'list' ? b.level : undefined });
	}
	let md = '';
	let topOrdered: boolean | null = null;
	for (let i = 0; i < out.length; i++) {
		const cur = out[i];
		if (cur.kind === 'code') {
			const body = (cur.lines ?? []).join('\n');
			let fence = '```';
			while (body.includes(fence)) fence += '`';
			cur.text = `${fence}\n${body}\n${fence}`;
		}
		if (i > 0) {
			const prev = out[i - 1];
			// A top-level item whose kind (bullet or numbered) differs from the list's top level starts a new list.
			const sameList = prev.kind === 'list' && cur.kind === 'list' && !(cur.level === 0 && topOrdered !== null && topOrdered !== isOrdered(cur.text));
			md += sameList ? '\n' : prev.kind === 'quote' && cur.kind === 'quote' ? '\n>\n' : '\n\n';
		}
		md += cur.text;
		if (cur.kind !== 'list') topOrdered = null;
		else if (cur.level === 0) topOrdered = isOrdered(cur.text);
	}
	return md;
}

export function convertDocx(pkg: DocxPackage, opts: Partial<ConvertOptions> = {}): ConvertResult {
	return new DocxConverter(pkg, { ...DEFAULT_CONVERT_OPTIONS, ...opts }).convert();
}
