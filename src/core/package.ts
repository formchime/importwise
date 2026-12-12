import { Unzipped } from 'fflate';
import { attr, child, descendants, flag, kids, local, textOf, XmlParser } from './xml';
import { DocxOpenError, decodeUtf8, openZip } from './zip';

export interface Rel { target: string; external: boolean; type: string }
export type Rels = Map<string, Rel>;

export interface StyleInfo {
	id: string;
	name: string;
	basedOn: string | null;
	outlineLevel: number | null;
	numId: string | null;
	/** List level set by the style, or NaN when the style doesn't say. */
	numLevel: number;
	monospace: boolean;
	bold: boolean;
	italic: boolean;
}

export interface NumLevel { format: string; start: number; text: string }
export interface Numbering { levels: Map<string, Map<number, NumLevel>> }

export interface CoreProps { title: string; author: string; created: string; modified: string; subject: string; keywords: string }

export interface DocxPackage {
	files: Unzipped;
	xml: XmlParser;
	mainPath: string;
	document: Document;
	rels: Rels;
	styles: Map<string, StyleInfo>;
	defaultParagraphStyle: string | null;
	numbering: Numbering;
	footnotes: Map<string, Element>;
	endnotes: Map<string, Element>;
	footnoteRels: Rels;
	endnoteRels: Rels;
	comments: Map<string, { author: string; body: Element }>;
	core: CoreProps;
}

const MONO = /(consolas|courier|menlo|monaco|source code|fira code|fira mono|jetbrains|cascadia|lucida console|sf mono|roboto mono|inconsolata|dejavu sans mono|liberation mono|ubuntu mono|noto mono|ibm plex mono|andale mono|monospace)/i;
export const isMonospaceFont = (name: string | null | undefined): boolean => !!name && MONO.test(name);

function dirOf(path: string): string {
	const i = path.lastIndexOf('/');
	return i < 0 ? '' : path.slice(0, i + 1);
}

/** Resolves a relationship target against the folder of the part that owns it. */
export function resolveTarget(base: string, target: string): string {
	if (target.startsWith('/')) return target.slice(1);
	const parts = (dirOf(base) + target).split('/');
	const out: string[] = [];
	for (const p of parts) {
		if (p === '..') out.pop();
		else if (p && p !== '.') out.push(p);
	}
	return out.join('/');
}

function relsPath(part: string): string {
	return `${dirOf(part)}_rels/${part.slice(dirOf(part).length)}.rels`;
}

export function parseRels(files: Unzipped, xml: XmlParser, part: string): Rels {
	const map: Rels = new Map();
	const raw = files[relsPath(part)];
	if (!raw) return map;
	const doc = xml.parse(decodeUtf8(raw));
	for (const r of descendants(doc.documentElement, 'Relationship')) {
		const id = attr(r, 'Id');
		const target = attr(r, 'Target');
		if (!id || target === null) continue;
		const external = (attr(r, 'TargetMode') ?? '').toLowerCase() === 'external';
		map.set(id, { target: external ? target : resolveTarget(part, target), external, type: attr(r, 'Type') ?? '' });
	}
	return map;
}

function parseStyles(doc: Document | null): { styles: Map<string, StyleInfo>; def: string | null } {
	const styles = new Map<string, StyleInfo>();
	let def: string | null = null;
	if (!doc) return { styles, def };
	for (const s of kids(doc.documentElement)) {
		if (local(s) !== 'style') continue;
		const id = attr(s, 'styleId');
		if (!id) continue;
		const type = attr(s, 'type');
		if (type === 'paragraph' && /^(1|true|on)$/i.test(attr(s, 'default') ?? '')) def = id;
		const pPr = child(s, 'pPr');
		const rPr = child(s, 'rPr');
		const outline = attr(child(pPr, 'outlineLvl'), 'val');
		const numPr = child(pPr, 'numPr');
		const fonts = child(rPr, 'rFonts');
		styles.set(id, {
			id,
			name: attr(child(s, 'name'), 'val') ?? id,
			basedOn: attr(child(s, 'basedOn'), 'val'),
			outlineLevel: outline !== null && /^\d$/.test(outline) ? Number(outline) : null,
			numId: attr(child(numPr, 'numId'), 'val'),
			numLevel: Number(attr(child(numPr, 'ilvl'), 'val') ?? NaN),
			monospace: isMonospaceFont(attr(fonts, 'ascii') ?? attr(fonts, 'hAnsi')),
			bold: !!child(rPr, 'b') && flag(child(rPr, 'b')),
			italic: !!child(rPr, 'i') && flag(child(rPr, 'i')),
		});
	}
	return { styles, def };
}

function parseNumbering(doc: Document | null): Numbering {
	const levels = new Map<string, Map<number, NumLevel>>();
	if (!doc) return { levels };
	const abstract = new Map<string, Map<number, NumLevel>>();
	const readLevels = (el: Element, into: Map<number, NumLevel>) => {
		for (const lvl of kids(el)) {
			if (local(lvl) !== 'lvl') continue;
			const ilvl = Number(attr(lvl, 'ilvl') ?? 0);
			const format = attr(child(lvl, 'numFmt'), 'val') ?? 'decimal';
			const start = Number(attr(child(lvl, 'start'), 'val') ?? 1);
			into.set(ilvl, { format, start: Number.isFinite(start) ? start : 1, text: attr(child(lvl, 'lvlText'), 'val') ?? '' });
		}
	};
	for (const a of kids(doc.documentElement)) {
		if (local(a) !== 'abstractNum') continue;
		const id = attr(a, 'abstractNumId');
		if (id === null) continue;
		const m = new Map<number, NumLevel>();
		readLevels(a, m);
		abstract.set(id, m);
	}
	for (const n of kids(doc.documentElement)) {
		if (local(n) !== 'num') continue;
		const id = attr(n, 'numId');
		const abs = attr(child(n, 'abstractNumId'), 'val');
		if (id === null) continue;
		const base = new Map(abs !== null ? abstract.get(abs) ?? [] : []);
		for (const o of kids(n)) {
			if (local(o) !== 'lvlOverride') continue;
			const ilvl = Number(attr(o, 'ilvl') ?? 0);
			const lvl = child(o, 'lvl');
			if (lvl) { const tmp = new Map<number, NumLevel>(); readLevels(o, tmp); const v = tmp.get(ilvl); if (v) base.set(ilvl, v); }
			const so = attr(child(o, 'startOverride'), 'val');
			if (so !== null) { const cur = base.get(ilvl) ?? { format: 'decimal', start: 1, text: '' }; base.set(ilvl, { ...cur, start: Number(so) || 1 }); }
		}
		levels.set(id, base);
	}
	return { levels };
}

function parseNotes(doc: Document | null, name: 'footnote' | 'endnote'): Map<string, Element> {
	const map = new Map<string, Element>();
	if (!doc) return map;
	for (const n of kids(doc.documentElement)) {
		if (local(n) !== name) continue;
		const type = attr(n, 'type');
		if (type && type !== 'normal') continue; // separators
		const id = attr(n, 'id');
		if (id !== null) map.set(id, n);
	}
	return map;
}

function parseCore(doc: Document | null): CoreProps {
	const core: CoreProps = { title: '', author: '', created: '', modified: '', subject: '', keywords: '' };
	if (!doc) return core;
	for (const el of kids(doc.documentElement)) {
		const v = textOf(el).trim();
		switch (local(el)) {
			case 'title': core.title = v; break;
			case 'creator': core.author = v; break;
			case 'created': core.created = v; break;
			case 'modified': core.modified = v; break;
			case 'subject': core.subject = v; break;
			case 'keywords': core.keywords = v; break;
		}
	}
	return core;
}

const OFFICE_DOC = /\/officeDocument$/;

export function openDocx(bytes: Uint8Array, xml: XmlParser): DocxPackage {
	// Only XML parts, relationships and media are unpacked; embedded fonts, OLE objects, thumbnails etc. are skipped.
	const files = openZip(bytes, (n) => /\.(xml|rels)$/i.test(n) || /(^|\/)media\//i.test(n));
	const parse = (path: string): Document | null => {
		const raw = files[path];
		if (!raw) return null;
		const doc = xml.parse(decodeUtf8(raw));
		if (!doc || !doc.documentElement || local(doc.documentElement) === 'parsererror') throw new DocxOpenError(`Part ${path} of this document is damaged.`);
		return doc;
	};
	const pkgRels = parseRels(files, xml, '');
	let mainPath = 'word/document.xml';
	for (const r of pkgRels.values()) if (OFFICE_DOC.test(r.type)) { mainPath = r.target; break; }
	const document = parse(mainPath);
	if (!document) throw new DocxOpenError('This file has no Word document inside. It may be another kind of Office file (for example .xlsx or .pptx renamed to .docx).');
	if (local(document.documentElement) !== 'document') throw new DocxOpenError('This file is not a Word document.');
	const rels = parseRels(files, xml, mainPath);
	const byType = (suffix: string): string | null => {
		for (const r of rels.values()) if (!r.external && r.type.endsWith(suffix)) return r.target;
		return null;
	};
	const stylesPath = byType('/styles');
	const numberingPath = byType('/numbering');
	const footnotesPath = byType('/footnotes');
	const endnotesPath = byType('/endnotes');
	const commentsPath = byType('/comments');
	const { styles, def } = parseStyles(stylesPath ? parse(stylesPath) : null);
	const comments = new Map<string, { author: string; body: Element }>();
	const cdoc = commentsPath ? parse(commentsPath) : null;
	if (cdoc) for (const c of kids(cdoc.documentElement)) {
		if (local(c) !== 'comment') continue;
		const id = attr(c, 'id');
		if (id !== null) comments.set(id, { author: attr(c, 'author') ?? '', body: c });
	}
	let corePath = 'docProps/core.xml';
	for (const r of pkgRels.values()) if (r.type.endsWith('/core-properties')) { corePath = r.target; break; }
	return {
		files, xml, mainPath, document, rels, styles, defaultParagraphStyle: def,
		numbering: parseNumbering(numberingPath ? parse(numberingPath) : null),
		footnotes: parseNotes(footnotesPath ? parse(footnotesPath) : null, 'footnote'),
		endnotes: parseNotes(endnotesPath ? parse(endnotesPath) : null, 'endnote'),
		footnoteRels: footnotesPath ? parseRels(files, xml, footnotesPath) : new Map<string, Rel>(),
		endnoteRels: endnotesPath ? parseRels(files, xml, endnotesPath) : new Map<string, Rel>(),
		comments,
		core: parseCore(parse(corePath)),
	};
}
