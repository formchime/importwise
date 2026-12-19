import { ConvertResult, IMG_RE } from './convert';
import { CoreProps } from './package';

/** Characters Obsidian does not allow in file names (all platforms), plus control characters. */
const BAD = /[\\/:*?"<>|#^[\]]/g;
const stripControl = (s: string) => Array.from(s).filter((c) => c.charCodeAt(0) >= 32 && c.charCodeAt(0) !== 127).join('');

export function safeName(name: string, fallback = 'Imported document'): string {
	const s = stripControl(name).replace(BAD, ' ').replace(/\s+/g, ' ').trim().replace(/^\.+/, '').replace(/[. ]+$/, '').slice(0, 120).trim();
	return s || fallback;
}

/** "Report.docx" -> "Report". */
export function baseName(fileName: string): string {
	return fileName.replace(/\.docx$/i, '');
}

/** First free path: "Folder/Name.md", "Folder/Name 1.md", ... Existing notes are never overwritten. */
export function uniquePath(folder: string, name: string, exists: (p: string) => boolean, ext = 'md'): string {
	const dir = folder.replace(/^\/+|\/+$/g, '');
	const join = (n: string) => (dir ? `${dir}/${n}.${ext}` : `${n}.${ext}`);
	if (!exists(join(name))) return join(name);
	for (let i = 1; i < 10000; i++) if (!exists(join(`${name} ${i}`))) return join(`${name} ${i}`);
	return join(`${name} ${Date.now()}`);
}

const yaml = (v: string) => JSON.stringify(v);
const day = (iso: string) => (/^\d{4}-\d{2}-\d{2}/.exec(iso)?.[0] ?? '');

export interface NoteOptions { addProperties: boolean; sourceName: string; imported?: string }

/** Frontmatter from Word's document properties. Only fields that have a value are written. */
export function frontmatter(core: CoreProps, sourceName: string, imported?: string): string {
	const rows: string[] = [];
	if (core.title) rows.push(`title: ${yaml(core.title)}`);
	if (core.author) rows.push(`author: ${yaml(core.author)}`);
	if (day(core.created)) rows.push(`created: ${day(core.created)}`);
	if (day(core.modified)) rows.push(`modified: ${day(core.modified)}`);
	if (core.subject) rows.push(`subject: ${yaml(core.subject)}`);
	if (core.keywords) rows.push(`keywords: ${yaml(core.keywords)}`);
	if (imported) rows.push(`imported: ${imported}`);
	rows.push(`source: ${yaml(sourceName)}`);
	return `---\n${rows.join('\n')}\n---\n\n`;
}

/** Replaces image placeholders with the links the host produced for the saved files. */
export function resolveMedia(body: string, link: (id: number) => string): string {
	return body.replace(IMG_RE, (_m, id: string) => link(Number(id)));
}

export function buildNote(result: ConvertResult, core: CoreProps, opts: NoteOptions, link: (id: number) => string): string {
	const body = resolveMedia(result.body, link);
	return (opts.addProperties ? frontmatter(core, opts.sourceName, opts.imported) : '') + body;
}

export interface Summary {
	lines: string[];
	warnings: string[];
	/** Count phrases for comments, tracked changes or equations the free import drops. Empty when Pro already keeps them. */
	proHints: string[];
}

const n = (count: number, one: string, many = `${one}s`) => `${count} ${count === 1 ? one : many}`;

/** What the import dialog shows before anything is written. */
export function summarize(r: ConvertResult, pro: { comments: boolean; revisions: boolean; equations: boolean }): Summary {
	const s = r.stats;
	const lines: string[] = [];
	lines.push(n(s.words, 'word'));
	if (s.headings) lines.push(n(s.headings, 'heading'));
	if (s.listItems) lines.push(n(s.listItems, 'list item'));
	if (s.tables) lines.push(n(s.tables, 'table'));
	if (s.images) lines.push(n(r.media.length, 'image'));
	if (s.footnotes) lines.push(n(s.footnotes, 'footnote'));
	if (s.links) lines.push(n(s.links, 'link'));
	if (s.equations) lines.push(n(s.equations, 'equation'));
	const w: string[] = [];
	if (s.comments) w.push(pro.comments ? `${n(s.comments, 'comment')} kept as CriticMarkup comments.` : `${n(s.comments, 'comment')} left out. Importwise Pro keeps them as CriticMarkup comments.`);
	if (s.revisions) w.push(pro.revisions ? `${n(s.revisions, 'tracked change')} kept as CriticMarkup suggestions.` : `${n(s.revisions, 'tracked change')} imported as accepted (the current text). Importwise Pro keeps them as CriticMarkup suggestions.`);
	if (s.equations && !pro.equations) w.push(`${n(s.equations, 'equation')} imported as plain text. Importwise Pro converts them to LaTeX.`);
	if (s.charts) w.push(`${n(s.charts, 'chart or diagram', 'charts or diagrams')} can't be imported and ${s.charts === 1 ? 'was' : 'were'} left out.`);
	if (s.legacyImages) w.push(`${n(s.legacyImages, 'image')} in a format Obsidian can't display (such as EMF or WMF) ${s.legacyImages === 1 ? 'was' : 'were'} saved anyway.`);
	if (s.missingImages) w.push(`${n(s.missingImages, 'image')} could not be found in the file and ${s.missingImages === 1 ? 'was' : 'were'} left out.`);
	if (s.tocSkipped) w.push('The table of contents was left out. Obsidian\'s Outline view lists the headings.');
	if (s.textBoxes) w.push(`Text from ${n(s.textBoxes, 'text box', 'text boxes')} was placed as a quote after its paragraph.`);
	if (s.nestedTables) w.push(`${n(s.nestedTables, 'table inside a table', 'tables inside tables')} became plain text in the cell.`);
	const proHints: string[] = [];
	if (s.comments && !pro.comments) proHints.push(n(s.comments, 'comment'));
	if (s.revisions && !pro.revisions) proHints.push(n(s.revisions, 'tracked change'));
	if (s.equations && !pro.equations) proHints.push(n(s.equations, 'equation'));
	return { lines, warnings: w, proHints };
}

/** "2 comments and 1 equation". Only phrases already chosen for `proHints`. */
export function proKeepsList(hints: readonly string[]): string {
	if (hints.length <= 1) return hints[0] ?? '';
	if (hints.length === 2) return `${hints[0]} and ${hints[1]}`;
	return `${hints.slice(0, -1).join(', ')} and ${hints[hints.length - 1]}`;
}
