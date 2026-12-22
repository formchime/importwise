import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, extname } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { importDocx, proOptions } from '../src/core/importDocx';
import { DocxOpenError, sniff } from '../src/core/zip';
import { escapeText } from '../src/core/inline';
import { ommlToLatex, ommlPlainText } from '../src/core/math';
import { formatUrl, IMG_RE } from '../src/core/convert';
import { baseName, buildNote, frontmatter, proKeepsList, resolveMedia, safeName, summarize, uniquePath } from '../src/core/note';
import {
	batchSummaryText, collectDocxPaths, destinationFor, destinationText, importedDay, importedNoticeText,
	nameFromTemplate, nameVars, shouldInterceptDrop,
} from '../src/core/workflow';
import { OPEN_FIRST_NOTE_LABEL, OPEN_NOTE_LABEL, renderOpenFirstNote, renderOpenNote } from '../src/importedNotice';
import { XmlParser } from '../src/core/xml';
import { CHECKOUT_READY, CHECKOUT_URL, checkRegion } from '../src/license/checkout';
import { proConsentIsShown, scrollProSectionIntoView, upgradeCommandShown } from '../src/proScroll';
import { DEFAULT_LICENSE_CONFIG, LicenseManager } from '../src/license/licenseManager';
import { EMPTY_LICENSE, HttpPost } from '../src/license/types';

const root = process.cwd();
const fixtures = join(root, 'test/fixtures');
const bytes = (name: string) => new Uint8Array(readFileSync(join(fixtures, name)));
const xml: XmlParser = { parse: (s) => new DOMParser().parseFromString(s, 'application/xml') as unknown as Document };
const FREE = { keepComments: false, keepRevisions: false, equationsAsLatex: false };
const PRO = { keepComments: true, keepRevisions: true, equationsAsLatex: true };
const load = (name: string, pro = false) => importDocx(bytes(name), xml, pro ? PRO : FREE);

let passed = 0;
const failures: string[] = [];
const jobs: Promise<void>[] = [];
function test(name: string, fn: () => void | Promise<void>) {
	jobs.push(Promise.resolve().then(fn).then(() => { passed++; if (process.env.VERBOSE) console.log(`ok - ${name}`); },
		(err) => { failures.push(`${name}: ${err instanceof Error ? err.message : String(err)}`); }));
}
function assert(cond: unknown, message = 'assertion failed'): asserts cond { if (!cond) throw new Error(message); }
function eq<T>(actual: T, expected: T, message?: string) {
	if (actual !== expected) throw new Error(`${message ? `${message}: ` : ''}expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
}
function has(body: string, part: string) { assert(body.includes(part), `missing ${JSON.stringify(part)} in:\n${body}`); }
function eqMd(actual: string, expectedFile: string) {
	const expected = readFileSync(join(root, 'test/expected', expectedFile), 'utf8');
	const norm = (s: string) => s.replace(/\uFDD0IMG(\d+)\uFDD0/g, (_m, id: string) => `{{IMG:${id}}}`);
	const a = norm(actual);
	const e = norm(expected);
	if (a === e) return;
	const al = a.split('\n');
	const el = e.split('\n');
	const lines: string[] = [];
	for (let i = 0; i < Math.max(al.length, el.length) && lines.length < 8; i++) {
		if (al[i] !== el[i]) lines.push(`L${i + 1}\n  expected ${JSON.stringify(el[i])}\n  actual   ${JSON.stringify(al[i])}`);
	}
	throw new Error(`${expectedFile} (${al.length} lines, expected ${el.length})\n${lines.join('\n')}`);
}
function lacks(body: string, part: string) { assert(!body.includes(part), `unexpected ${JSON.stringify(part)} in:\n${body}`); }
interface FakeEl {
	cls: string;
	hidden: boolean;
	scrolled: number;
	parentElement: FakeEl | null;
	style: { display?: string };
	children: FakeEl[];
	querySelector(sel: string): FakeEl | null;
	scrollIntoView(): void;
}
function fakeEl(cls: string): FakeEl {
	const node: FakeEl = {
		cls, hidden: false, scrolled: 0, parentElement: null, style: {}, children: [],
		querySelector(sel) {
			const want = sel.startsWith('.') ? sel.slice(1) : sel;
			const walk = (n: FakeEl): FakeEl | null => {
				if (n.cls.split(/\s+/).includes(want)) return n;
				for (const c of n.children) { const found = walk(c); if (found) return found; }
				return null;
			};
			for (const c of node.children) { const found = walk(c); if (found) return found; }
			return null;
		},
		scrollIntoView() { node.scrolled++; },
	};
	return node;
}
function fakeRoot(...children: FakeEl[]): FakeEl {
	const root = fakeEl('root');
	for (const c of children) { c.parentElement = root; root.children.push(c); }
	return root;
}
function throwsOpen(fn: () => unknown, re: RegExp) {
	try { fn(); } catch (e) { assert(e instanceof DocxOpenError, `not a DocxOpenError: ${String(e)}`); assert(re.test(e.message), e.message); return; }
	throw new Error('did not throw');
}

// ---------- python-docx fixture ----------

test('python-docx: headings, inline formatting and Markdown escaping', () => {
	const { result } = load('python-docx-basic.docx');
	const b = result.body;
	assert(b.startsWith('# Quarterly Report\n\n# Summary\n\n'), b.slice(0, 80));
	has(b, 'Plain text with **bold**, *italic* and ***both***.');
	has(b, 'Special chars: \\*star\\* \\_under\\_ \\#tag \\[x\\] \\$5 a\\|b.');
	has(b, '\n## Details\n');
	eq(result.stats.headings, 4);
	eq(result.title, 'Quarterly Report');
});

test('python-docx: bullet, nested and numbered lists from built-in list styles', () => {
	const b = load('python-docx-basic.docx').result.body;
	has(b, '- First bullet\n- Second bullet\n\t- Nested bullet\n\n1. Step one\n2. Step two');
});

test('python-docx: quote, table, link, image placeholder and code block', () => {
	const { result } = load('python-docx-basic.docx');
	const b = result.body;
	has(b, '> Intro quote line');
	has(b, '| Name | Value |\n| --- | --- |\n| Alpha | 1 |\n| Beta | 2 |');
	has(b, 'See [the docs](https://example.com/docs) for more.');
	eq(result.media.length, 1);
	eq(result.media[0]!.ext, 'png');
	has(b, `\uFDD0IMG${result.media[0]!.id}\uFDD0`);
	has(b, '```\ndef hello():\n    return 1\n```');
});

test('python-docx free: tracked changes accepted, comments left out, equation as plain text', () => {
	const { result } = load('python-docx-basic.docx');
	const b = result.body;
	has(b, 'Price was 12 dollars per seat.');
	lacks(b, '10 dollars');
	has(b, 'Needs review: this sentence\n');
	lacks(b, 'Check the number');
	has(b, 'A=πr^2');
	eq(result.stats.revisions, 2);
	eq(result.stats.comments, 1);
	eq(result.stats.equations, 1);
});

test('python-docx Pro: CriticMarkup for changes and comments, LaTeX for the equation', () => {
	const b = load('python-docx-basic.docx', true).result.body;
	has(b, 'Price was {--10 dollars--}{++12 dollars++} per seat.');
	has(b, 'this sentence{>>Reviewer: Check the number<<}');
	has(b, 'Area: $A=\\pi r^2$');
});

test('python-docx: document properties become frontmatter', () => {
	const doc = load('python-docx-basic.docx');
	const note = buildNote(doc.result, doc.core, { addProperties: true, sourceName: 'Report.docx' }, () => '![[image-1.png]]');
	assert(note.startsWith('---\ntitle: "Quarterly Report"\nauthor: "Test Author"\n'), note.slice(0, 120));
	has(note, 'source: "Report.docx"\n---\n\n# Quarterly Report');
	has(note, 'created: 2013-12-23');
	has(note, '![[image-1.png]]');
	lacks(note, '\uFDD0');
	const bare = buildNote(doc.result, doc.core, { addProperties: false, sourceName: 'x.docx' }, () => '');
	assert(bare.startsWith('# Quarterly Report'), 'no frontmatter when turned off');
});

// ---------- LibreOffice fixture ----------

test('LibreOffice: headings, nested numbered list, separate bullet list, table and link', () => {
	const { result } = load('libreoffice-notes.docx');
	const b = result.body;
	has(b, '# Meeting notes\n\nAgenda for **Monday** and *Tuesday*.\n\n## Decisions');
	has(b, '1. Ship v1\n2. Hire\n\t1. Designer\n\n- Coffee\n- Tea');
	has(b, '| Owner | Task |\n| --- | --- |\n| Ann | Budget |');
	has(b, 'Visit [FormChime](https://formchime.com/).');
	eq(result.media.length, 0);
});

// ---------- Microsoft Word and Google Docs exports ----------

test('Word export: full Markdown, including merged cells, page breaks, CJK and links', () => {
	const { result, core } = load('word-export.docx');
	eqMd(result.body, 'word-export.md');
	eq(result.stats.headings, 5);
	eq(result.stats.tables, 1);
	eq(result.stats.images, 1);
	eq(result.stats.footnotes, 2);
	eq(result.stats.links, 3);
	eq(result.stats.comments, 1);
	eq(result.stats.revisions, 2);
	eq(result.media.length, 1);
	eq(result.media[0]!.ext, 'png');
	eq(result.media[0]!.alt, 'Red square');
	eq(result.media[0]!.data[0], 0x89);
	eq(core.title, 'Quarterly update');
	eq(core.author, 'FormChime');
	lacks(result.body, 'SECRET');
	lacks(result.body, 'CONFIDENTIAL');
	lacks(result.body, '\uF0B7');
	lacks(result.body, '10 dollars');
	lacks(result.body, 'Check the total against the ledger');
	has(result.body, 'The \u201cquoted\u201d total isn\u2019t final \u2014 see the notes\u2026');
	has(result.body, '**\u7c97\u9ad4**');
	const note = buildNote(result, core, { addProperties: true, sourceName: 'Quarterly update.docx', imported: '2026-12-19' }, (id) => `{{IMG:${id}}}`);
	assert(note.startsWith('---\ntitle: "Quarterly update"\nauthor: "FormChime"\ncreated: 2026-06-01\nmodified: 2026-06-02\nsubject: "Fixture"\nimported: 2026-12-19\nsource: "Quarterly update.docx"\n---\n\n'), note.slice(0, 260));
});

test('Word export Pro: comments and tracked changes become CriticMarkup', () => {
	const b = load('word-export.docx', true).result.body;
	eqMd(b, 'word-export.pro.md');
	has(b, 'total{>>Reviewer: Check the total against the ledger.<<}');
	has(b, 'The price was {--10 dollars--}{++12 dollars++} per seat.');
	has(b, 'The draft is **approved** for release.');
});

test('Google Docs export: full Markdown, including numbering.xml lists, shading and checklists', () => {
	const { result, core } = load('google-docs-export.docx');
	eqMd(result.body, 'google-docs-export.md');
	eq(result.stats.headings, 5);
	eq(result.stats.tables, 1);
	eq(result.stats.images, 1);
	eq(result.stats.footnotes, 1);
	eq(result.stats.links, 3);
	eq(result.stats.comments, 1);
	eq(result.stats.revisions, 2);
	eq(result.media.length, 1);
	eq(result.media[0]!.ext, 'png');
	eq(result.media[0]!.alt, 'Blue square');
	eq(result.media[0]!.data[0], 0x89);
	eq(core.title, 'Meeting notes');
	eq(core.author, 'FormChime');
	has(result.body, '10\u00A0kg');
	has(result.body, 'item\u00A01');
	has(result.body, '- [ ] Book the room\n- [x] Send the agenda\n\t- [ ] Attach the notes');
	lacks(result.body, 'CONFIDENTIAL');
	lacks(result.body, 'Monday works');
	lacks(result.body, '\u25CF');
	const note = buildNote(result, core, { addProperties: true, sourceName: 'Meeting notes.docx', imported: '2026-12-19' }, () => '');
	assert(note.startsWith('---\ntitle: "Meeting notes"\nauthor: "FormChime"\ncreated: 2026-06-01\nmodified: 2026-06-02\nsubject: "Fixture"\nimported: 2026-12-19\nsource: "Meeting notes.docx"\n---\n\n'), note.slice(0, 260));
});

test('Google Docs export Pro: suggestion and comment markup', () => {
	const b = load('google-docs-export.docx', true).result.body;
	eqMd(b, 'google-docs-export.pro.md');
	has(b, 'date{>>Editor: Monday works.<<}');
	has(b, 'The room holds {--8--}{++12++} people.');
});

// ---------- Docxwise output ----------

test('Docxwise round trip: research notes keep footnotes, nested lists, tasks and images', () => {
	const { result } = load('docxwise-research-notes.docx', true);
	const b = result.body;
	assert(b.startsWith('# Decision Making Under Uncertainty'), b.slice(0, 60));
	has(b, '**bold**, *italic*, ***both***, ~~struck~~, ==highlighted== and `inline code`');
	has(b, '[link to the docs](https://help.obsidian.md)');
	has(b, 'Kahneman[^1]');
	eq(result.stats.footnotes, 5);
	has(b, '\n[^5]: Tversky and Kahneman');
	has(b, '1. Collect notes\n2. Clean them\n\t1. Remove duplicates\n\t2. Fix dates\n\t\t- keep ISO format\n\t\t- drop empty rows\n3. Analyse');
	has(b, '- [ ] Write discussion\n- [x] Draft method');
	has(b, '| $\\alpha$ | 0.88 | — | from Tversky and Kahneman[^5] |');
	eq(result.media.map((m) => m.ext).join(','), 'png,jpg');
	has(b, '$$\n\\pi(p)=\\frac{p^{\\gamma}}');
	has(b, '$E[X]=\\sum_{i=1}^n p_ix_i$');
	has(b, '```\ndef expected_value(ps, xs):');
});

test('Docxwise round trip: edge cases (CJK, dollar signs, list start, nested table)', () => {
	const { result } = load('docxwise-edge-cases.docx', true);
	const b = result.body;
	has(b, '中文段落：這是一段繁體中文，含有**粗體**與 $x^2$ 公式');
	has(b, 'a price like \\$5 and \\$10 stays text.');
	has(b, '4. starts at four\n5. five');
	has(b, 'Footnote inline[^1] works.');
	has(b, '[^1]: An inline footnote with *italic*.');
	eq(result.stats.nestedTables, 1);
	has(b, '\\begin{aligned}');
});

// ---------- files that are not .docx ----------

test('Clear errors for files that are not .docx documents', () => {
	throwsOpen(() => load('not-a-docx.docx'), /not a \.docx/);
	throwsOpen(() => load('old-word.doc'), /old \.doc file or a password-protected/);
	throwsOpen(() => importDocx(new Uint8Array(0), xml, FREE), /empty/);
	const good = bytes('python-docx-basic.docx');
	throwsOpen(() => importDocx(good.slice(0, 2000), xml, FREE), /damaged|no Word document/);
	eq(sniff(good), 'zip');
});

// ---------- pure helpers ----------

test('Markdown escaping keeps Obsidian syntax inert', () => {
	eq(escapeText('a*b_c'), 'a\\*b\\_c');
	eq(escapeText('#tag and # space'), '\\#tag and # space');
	eq(escapeText('==mark== ~~del~~ %%c%%'), '\\=\\=mark\\=\\= \\~\\~del\\~\\~ \\%\\%c\\%\\%');
	eq(escapeText('[[link]] $x$'), '\\[\\[link\\]\\] \\$x\\$');
	eq(escapeText('x\uFDD0y'), 'xy');
});

test('Equations: OMML to LaTeX and plain text', () => {
	const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
	const el = (s: string) => xml.parse(`<m:oMath ${M}>${s}</m:oMath>`).documentElement;
	const frac = el('<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b+1</m:t></m:r></m:den></m:f>');
	eq(ommlToLatex(frac), '\\frac{a}{b+1}');
	eq(ommlPlainText(frac), 'a/(b+1)');
	const root = el('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>');
	eq(ommlToLatex(root), '\\sqrt{x}');
	eq(ommlToLatex(el('<m:r><m:t>α≤β</m:t></m:r>')), '\\alpha\\le\\beta');
});

test('File names: unsafe characters removed, existing notes never overwritten', () => {
	eq(safeName('Q3: Plan / Draft*?'), 'Q3 Plan Draft');
	eq(safeName('...'), 'Imported document');
	eq(safeName('a\u0007b'), 'ab');
	eq(baseName('Report.DOCX'), 'Report');
	const taken = new Set(['Docs/Report.md', 'Docs/Report 1.md']);
	eq(uniquePath('Docs', 'Report', (p) => taken.has(p)), 'Docs/Report 2.md');
	eq(uniquePath('', 'New', () => false), 'New.md');
	eq(formatUrl('https://example.com/a b'), '<https://example.com/a b>');
	eq(formatUrl('https://example.com/x'), 'https://example.com/x');
});

test('Frontmatter writes only the fields Word has, quoted', () => {
	const fm = frontmatter({ title: 'A "quoted" title', author: '', created: '2026-12-01T10:00:00Z', modified: '', subject: '', keywords: '' }, 'f.docx');
	eq(fm, '---\ntitle: "A \\"quoted\\" title"\ncreated: 2026-12-01\nsource: "f.docx"\n---\n\n');
	eq(resolveMedia('x \uFDD0IMG3\uFDD0 y', (id) => `[${id}]`), 'x [3] y');
	IMG_RE.lastIndex = 0;
});

test('Frontmatter adds keywords and the imported day when they are present', () => {
	const fm = frontmatter({ title: '', author: '', created: '', modified: '', subject: '', keywords: 'alpha, beta' }, 'f.docx', '2026-12-19');
	eq(fm, '---\nkeywords: "alpha, beta"\nimported: 2026-12-19\nsource: "f.docx"\n---\n\n');
	const bare = buildNote({ body: 'Hi\n', media: [], stats: {} as never, title: '', headings: [] }, { title: '', author: '', created: '', modified: '', subject: '', keywords: 'x' }, { addProperties: false, sourceName: 'f.docx', imported: '2026-12-19' }, () => '');
	eq(bare, 'Hi\n');
});

test('Destination preview uses the same numbered name writeNote would create', () => {
	eq(importedDay(new Date(2026, 11, 19)), '2026-12-19');
	const taken = new Set(['Docs/Report.md']);
	const dest = destinationFor('Docs', 'Report', (p) => taken.has(p));
	eq(dest.path, 'Docs/Report 1.md');
	eq(dest.taken, 'Docs/Report.md');
	eq(destinationText(dest), 'Docs/Report.md already exists. The new note will be saved as Docs/Report 1.md. Nothing is overwritten.');
	eq(importedNoticeText('Report.docx', dest, 'Report 1'), 'Imported “Report.docx” as Report 1. Docs/Report.md already existed, so nothing was overwritten.');
	const free = destinationFor('', 'New', () => false);
	eq(free.path, 'New.md');
	eq(free.taken, null);
	eq(destinationText(free), 'Will save as New.md.');
	eq(importedNoticeText('New.docx', free, 'New'), 'Imported “New.docx” as New.');
});

test('Drop intercepts only when every file is a .docx', () => {
	eq(shouldInterceptDrop(['Report.docx']), true);
	eq(shouldInterceptDrop(['A.docx', 'B.DOCX']), true);
	eq(shouldInterceptDrop(['Report.docx', 'notes.md']), false);
	eq(shouldInterceptDrop(['photo.png']), false);
	eq(shouldInterceptDrop([]), false);
});

test('Filename template fills Pro placeholders and stays on the file name when Pro is off', () => {
	const vars = nameVars('Q3 Plan.docx', 'Quarterly Plan', 'Ada', '2026-12-19');
	eq(nameFromTemplate('{{name}}', vars, true), 'Q3 Plan');
	eq(nameFromTemplate('{{date}} {{title}}', vars, true), '2026-12-19 Quarterly Plan');
	eq(nameFromTemplate('{{author}} - {{name}}', vars, true), 'Ada - Q3 Plan');
	eq(nameFromTemplate('{{date}} {{title}}', vars, false), 'Q3 Plan');
	eq(nameFromTemplate('{{unknown}}', vars, true), 'Q3 Plan');
	eq(nameFromTemplate('{{title}}', nameVars('Draft.docx', '', '', '2026-12-19'), true), 'Draft');
	eq(nameFromTemplate('{{title}}', nameVars('A:B.docx', 'Q3: Plan', '', '2026-12-19'), true), 'Q3 Plan');
});

test('Folder walk collects Word documents, optionally in subfolders', () => {
	const tree = {
		files: [{ path: 'Inbox/a.docx', extension: 'docx' }, { path: 'Inbox/readme.md', extension: 'md' }],
		folders: [{
			files: [{ path: 'Inbox/Sub/b.DOCX', extension: 'DOCX' }],
			folders: [],
		}],
	};
	eq(collectDocxPaths(tree, false).join('|'), 'Inbox/a.docx');
	eq(collectDocxPaths(tree, true).join('|'), 'Inbox/a.docx|Inbox/Sub/b.DOCX');
	eq(batchSummaryText(2, 3, 'Inbox', ['c.docx (damaged)']), 'Imported 2 of 3 documents in Inbox.\nNot imported: c.docx (damaged)');
	eq(batchSummaryText(1, 1, '', []), 'Imported 1 of 1 documents.');
});

test('Open-note notice buttons call through and keep type=button', () => {
	class El {
		children: El[] = []; text = ''; attrs: Record<string, string> = {}; tag = 'div'; cls = '';
		private l: Array<() => void> = [];
		createEl(tag: string, o?: { cls?: string; text?: string; attr?: Record<string, string> }): El {
			const n = new El(); n.tag = tag; n.cls = o?.cls ?? ''; n.text = o?.text ?? ''; n.attrs = { ...(o?.attr ?? {}) }; this.children.push(n); return n;
		}
		addEventListener(_t: 'click', fn: () => void): void { this.l.push(fn); }
		click(): void { for (const f of this.l) f(); }
	}
	const root = new El();
	let opened = 0;
	renderOpenNote(root, () => { opened++; });
	eq(root.children[0]?.text, OPEN_NOTE_LABEL);
	eq(root.children[0]?.attrs.type, 'button');
	root.children[0]?.click();
	eq(opened, 1);
	const batch = new El();
	let first = 0;
	renderOpenFirstNote(batch, () => { first++; });
	eq(batch.children[0]?.text, OPEN_FIRST_NOTE_LABEL);
	batch.children[0]?.click();
	eq(first, 1);
});

test('Import summary: free mode says what Pro would keep; Pro mode says what was kept', () => {
	const { result } = load('python-docx-basic.docx');
	const free = summarize(result, proOptions(false, { comments: true, revisions: true, equations: true }));
	assert(free.warnings.some((w) => /1 comment left out\. Importwise Pro/.test(w)), free.warnings.join('\n'));
	assert(free.warnings.some((w) => /2 tracked changes imported as accepted/.test(w)), free.warnings.join('\n'));
	assert(free.warnings.some((w) => /1 equation imported as plain text/.test(w)), free.warnings.join('\n'));
	eq(free.proHints.join('|'), '1 comment|2 tracked changes|1 equation');
	eq(proKeepsList(free.proHints), '1 comment, 2 tracked changes and 1 equation');
	const shaped = summarize(
		{ ...result, stats: { ...result.stats, comments: 2, revisions: 0, equations: 1 } },
		proOptions(false, { comments: true, revisions: true, equations: true }),
	);
	eq(proKeepsList(shaped.proHints), '2 comments and 1 equation');
	assert(shaped.warnings.some((w) => /2 comments left out/.test(w)) && !shaped.warnings.some((w) => /tracked change/.test(w)), shaped.warnings.join('\n'));
	const chartsOnly = summarize(
		{ ...result, stats: { ...result.stats, comments: 0, revisions: 0, equations: 0, charts: 1 } },
		proOptions(false, { comments: true, revisions: true, equations: true }),
	);
	eq(chartsOnly.proHints.length, 0);
	const plain = summarize(load('libreoffice-notes.docx').result, proOptions(false, { comments: true, revisions: true, equations: true }));
	eq(plain.proHints.length, 0);
	const pro = summarize(load('python-docx-basic.docx', true).result, proOptions(true, { comments: true, revisions: true, equations: true }));
	assert(pro.warnings.some((w) => /kept as CriticMarkup comments/.test(w)), pro.warnings.join('\n'));
	assert(!pro.warnings.some((w) => /Importwise Pro/.test(w)), 'no upsell when Pro is active');
	eq(pro.proHints.length, 0);
	const equationsOff = summarize(load('python-docx-basic.docx', true).result, proOptions(true, { comments: true, revisions: true, equations: false }));
	eq(equationsOff.proHints.join('|'), '1 equation');
	assert(free.lines.includes('1 image') && free.lines.includes('1 table'), free.lines.join(', '));
	const off = proOptions(true, { comments: false, revisions: true, equations: false });
	eq(JSON.stringify(off), JSON.stringify({ comments: false, revisions: true, equations: false }));
});

// ---------- release policy checks ----------

const srcFiles: string[] = [];
const walk = (p: string) => { for (const n of readdirSync(p)) { const f = join(p, n); if (statSync(f).isDirectory()) walk(f); else if (extname(f) === '.ts') srcFiles.push(f); } };
walk(join(root, 'src'));

test('Mobile-safe: no Node or Electron APIs in src/', () => {
	const banned = [/\brequire\s*\(/, /\bfrom\s+['"]node:/, /\bfrom\s+['"](?:fs|path|os|electron|child_process)['"]/, /\bprocess\./, /\bBuffer\./, /\b__dirname\b/];
	for (const f of srcFiles) { const s = readFileSync(f, 'utf8'); for (const re of banned) assert(!re.test(s), `${f} matches ${re}`); }
});

test('Network: only Polar (license) and the formchime.com region check; no telemetry', () => {
	for (const f of srcFiles) {
		const s = readFileSync(f, 'utf8');
		assert(!/\bfetch\(|XMLHttpRequest|navigator\.sendBeacon|WebSocket/.test(s), `${f} uses a raw network API`);
		if (/requestUrl\(/.test(s)) assert(/src\/(main|license\/obsidianHttp)\.ts$/.test(f), `${f} calls requestUrl`);
		for (const m of s.matchAll(/https:\/\/([a-z0-9.-]+)/g)) {
			assert(['api.polar.sh', 'sandbox-api.polar.sh', 'polar.sh', 'formchime.com', 'example.com', 'help.obsidian.md'].includes(m[1]!), `${f} mentions ${m[1]}`);
		}
	}
	const main = readFileSync(join(root, 'src/main.ts'), 'utf8');
	eq((main.match(/requestUrl\(/g) ?? []).length, 1, 'one requestUrl call (license POST)');
	const hint = readFileSync(join(root, 'src/siblingHint.ts'), 'utf8');
	has(hint, 'obsidian://show-plugin?id=');
	has(hint, 'binderwise');
	has(hint, 'sheetwise');
	assert(!/fetch\(|requestUrl\(|XMLHttpRequest/.test(hint), 'sibling hint makes no network call');
});

test('Manifest, versions and package agree; listing rules', () => {
	const manifest = JSON.parse(readFileSync(join(root, 'manifest.json'), 'utf8')) as Record<string, unknown>;
	const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')) as { version: string };
	const versions = JSON.parse(readFileSync(join(root, 'versions.json'), 'utf8')) as Record<string, string>;
	eq(manifest.id, 'importwise');
	assert(!/obsidian/i.test(String(manifest.id)), 'id has no "obsidian"');
	const desc = String(manifest.description);
	assert(desc.length <= 250 && desc.endsWith('.'), `description ${desc.length} chars`);
	eq(manifest.version, pkg.version);
	eq(versions[pkg.version], manifest.minAppVersion);
	eq(manifest.isDesktopOnly, false);
	eq(manifest.author, 'FormChime');
	eq(manifest.authorUrl, 'https://github.com/formchime');
	const main = readFileSync(join(root, 'src/main.ts'), 'utf8');
	for (const m of main.matchAll(/id: '([a-z0-9-]+)'/g)) {
		assert(!m[1]!.includes('importwise'), `command id ${m[1]} includes the plugin id`);
		assert(!m[1]!.includes('obsidian'), `command id ${m[1]} includes obsidian`);
	}
	has(main, "id: 'upgrade-or-enter-license'");
	has(main, "name: 'Upgrade to Pro or enter license key'");
});

test('README says "not on sale yet" exactly while checkout is closed', () => {
	const r = readFileSync(join(root, 'README.md'), 'utf8');
	eq(/not on sale yet/i.test(r), !CHECKOUT_READY, 'README sale status vs CHECKOUT_READY');
	if (CHECKOUT_READY) { has(r, 'https://formchime.com/importwise/'); has(r, 'https://formchime.com/importwise/#pro'); }
});

test('README discloses payments, accounts, network use and static cross-links', () => {
	const r = readFileSync(join(root, 'README.md'), 'utf8');
	for (const s of ['Optional payments', 'api.polar.sh', 'at most once a day', '/api/region', 'no telemetry', 'More from FormChime', 'support@formchime.com', 'MIT', 'See Importwise Pro', 'The Pro settings row mentions the four-plugin bundle as plain text with a link to formchime.com. Nothing is loaded from the internet.'])
		assert(r.toLowerCase().includes(s.toLowerCase()), `README is missing "${s}"`);
	has(r, '![Import preview: the dialog lists the comment, tracked changes and equation that the free version leaves out and Pro keeps](docs/preview-modal.png)');
	has(r, '![The imported note with Word document properties](docs/imported-note.png)');
	assert(!/gmail\.com/i.test(r), 'no private email');
	assert(!r.includes('More from Smallbench Labs'), 'README settings heading uses FormChime');
	const lic = readFileSync(join(root, 'LICENSE'), 'utf8');
	has(lic, 'Copyright (c) 2026 Smallbench Labs');
});

test('License: Pro is configured exactly when checkout is open; IDs are real and not another product\'s', async () => {
	eq(CHECKOUT_URL, 'https://formchime.com/api/checkout?product=importwise-pro');
	const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
	eq(DEFAULT_LICENSE_CONFIG.organizationId, '189678f8-c892-4af0-8586-0bf2a6873e02');
	eq(DEFAULT_LICENSE_CONFIG.apiBase, 'https://api.polar.sh');
	eq(DEFAULT_LICENSE_CONFIG.useActivations, true);
	let calls = 0;
	const http: HttpPost = async () => { calls++; return { status: 200, json: {} }; };
	const lm = new LicenseManager({ ...EMPTY_LICENSE }, DEFAULT_LICENSE_CONFIG, http, () => Date.now(), async () => {});
	eq(lm.isConfigured(), CHECKOUT_READY, 'isConfigured() must equal CHECKOUT_READY');
	if (!CHECKOUT_READY) {
		const state = await lm.activate('KEY', 'x');
		eq(calls, 0, 'no network call');
		assert(!lm.isPro());
		has(state.message ?? '', 'Importwise Pro is not on sale yet');
		return;
	}
	assert(UUID.test(DEFAULT_LICENSE_CONFIG.productId), 'productId is a UUID');
	assert(UUID.test(DEFAULT_LICENSE_CONFIG.benefitId), 'benefitId is a UUID');
	for (const other of ['b91d76b3-34c4-443c-ad8a-c9e8264bee8a', '5ec5a70e-bb98-4923-b040-5c5679f9daa8', '3ee8f2d9-246f-4e6f-8c5e-e4336400503a'])
		assert(DEFAULT_LICENSE_CONFIG.benefitId !== other, 'benefit must not be another FormChime plugin\'s');
});

test('License: with real IDs, only the Importwise benefit unlocks Pro', async () => {
	const cfg = { ...DEFAULT_LICENSE_CONFIG, productId: '11111111-1111-1111-1111-111111111111', benefitId: '22222222-2222-2222-2222-222222222222' };
	const polar = (benefit: string): HttpPost => async (url) => url.endsWith('/activate')
		? { status: 200, json: { id: 'act-1' } }
		: { status: 200, json: { status: 'granted', organization_id: cfg.organizationId, benefit_id: benefit, expires_at: null } };
	const wrong = new LicenseManager({ ...EMPTY_LICENSE }, cfg, polar('33333333-3333-3333-3333-333333333333'), () => Date.now(), async () => {}, () => 0);
	await wrong.activate('KEY', 'x');
	assert(!wrong.isPro(), 'other product key must not unlock');
	const right = new LicenseManager({ ...EMPTY_LICENSE }, cfg, polar(cfg.benefitId), () => Date.now(), async () => {}, () => 0);
	await right.activate('KEY', 'x');
	assert(right.isPro(), 'matching benefit unlocks');
	eq(await checkRegion(async () => ({ status: 200, json: { blocked: true } }), 10, () => new Promise(() => {})), 'blocked');
	eq(await checkRegion(async () => ({ status: 500, json: null }), 10, () => new Promise(() => {})), 'error');
});

test('Upgrade command is visible only when Pro is off and checkout is open; settings scroll targets Pro', () => {
	eq(upgradeCommandShown(false, true), true);
	eq(upgradeCommandShown(true, true), false);
	eq(upgradeCommandShown(false, false), false);
	eq(upgradeCommandShown(true, false), false);
	const section = fakeEl('iw-pro-section');
	const root = fakeRoot(section);
	assert(scrollProSectionIntoView(root) && section.scrolled === 1, 'scrolls to the Pro section');
	eq(proConsentIsShown(root), false);
	const consent = fakeEl('iw-consent-block');
	const withConsent = fakeRoot(fakeEl('iw-pro-section'), consent);
	assert(scrollProSectionIntoView(withConsent) && consent.scrolled === 1, 'prefers the consent block');
	eq(proConsentIsShown(withConsent), true);
	consent.hidden = true;
	const hiddenConsent = fakeRoot(section, consent);
	assert(scrollProSectionIntoView(hiddenConsent) && section.scrolled === 2 && consent.scrolled === 1, 'hidden consent falls back to Pro');
	eq(scrollProSectionIntoView({ querySelector: () => null }), false);
	eq(proConsentIsShown(null), false);
});

void Promise.all(jobs).then(() => {
	for (const f of failures) console.error(`not ok - ${f}`);
	console.log(`${passed} passed, ${failures.length} failed`);
	process.exit(failures.length ? 1 : 0);
});
