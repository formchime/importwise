import { readFileSync } from 'node:fs';
import { DOMParser } from '@xmldom/xmldom';
import { App, TFile, notices } from './obsidian-mock';
import ImportwisePlugin from '../src/main';
import { importDocx } from '../src/core/importDocx';

(globalThis as unknown as { DOMParser: unknown }).DOMParser = DOMParser;
(globalThis as unknown as { window: unknown }).window = { setTimeout, open: () => {} };
const fail = (m: string) => { console.error(`not ok - ${m}`); process.exit(1); };
const assert = (c: unknown, m: string) => { if (!c) fail(m); };

void (async () => {
	const app = new App();
	const plugin = new ImportwisePlugin(app as never, {} as never);
	(plugin as unknown as { app: App }).app = app;
	await plugin.onload();
	const ids = (plugin as unknown as { commands: Array<{ id: string }> }).commands.map((c) => c.id);
	assert(ids.join(',') === 'import-docx,import-docx-batch,import-current-docx', `commands: ${ids.join(',')}`);
	const data = readFileSync('test/fixtures/docxwise-research-notes.docx');
	const buf = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
	const source = { name: 'Research.docx', size: data.byteLength, read: async () => buf };
	const xml = { parse: (s: string) => new DOMParser().parseFromString(s, 'application/xml') as unknown as Document };
	const doc = importDocx(new Uint8Array(buf), xml, { keepComments: true, keepRevisions: true, equationsAsLatex: true, mediaBaseName: 'Research' });
	const a = await plugin.writeNote(source, doc, { name: 'Research', folder: 'Imported/Word', addProperties: true });
	const b = await plugin.writeNote(source, doc, { name: 'Research', folder: 'Imported/Word', addProperties: true });
	assert(a.path === 'Imported/Word/Research.md' && b.path === 'Imported/Word/Research 1.md', `paths ${a.path} ${b.path}`);
	const note = (app.vault.getAbstractFileByPath(a.path) as TFile).data as string;
	assert(note.includes('source: "Research.docx"') && note.includes('$E[X]'), `frontmatter/latex:\n${note.slice(0, 800)}`);
	assert(/!\[\[Research-1\.png(\|[^\]]*)?\]\]/.test(note) && /!\[\[Research-2\.jpg/.test(note), `image links:\n${[...note.matchAll(/!\[\[[^\]]+\]\]/g)].join(', ')}`);
	assert(!note.includes('\uFDD0'), 'no placeholders left');
	assert(app.vault.getAbstractFileByPath('attachments/Research-1.png') && app.vault.getAbstractFileByPath('attachments/Research-1 1.png'), 'images unique across imports');
	// The preview dialog is created without touching Obsidian's read-only Modal members.
	const noticesBefore = notices.length;
	await plugin.importOne(source);
	assert(!notices.slice(noticesBefore).some((n) => /Could not import/.test(n)), `importOne failed: ${notices.slice(noticesBefore).join(' | ')}`);
	// Batch import is Pro-only: free users get a notice, nothing is written.
	const before = app.vault.files.size;
	(plugin as unknown as { commands: Array<{ id: string; callback?: () => void }> }).commands.find((c) => c.id === 'import-docx-batch')!.callback!();
	assert(app.vault.files.size === before && notices.some((n) => /part of Importwise Pro/.test(n)), 'batch gated');
	await plugin.importMany([source], 'Batch');
	assert(app.vault.getAbstractFileByPath('Batch/Research.md'), 'importMany writes notes');
	console.log('plugin smoke test passed');
})().catch((e) => fail(String(e instanceof Error ? e.stack : e)));
