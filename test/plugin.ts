import { readFileSync } from 'node:fs';
import { DOMParser } from '@xmldom/xmldom';
import { App, Menu, TFile, TFolder, createFragment, noticeButtons, notices } from './obsidian-mock';
import { upgradeCommandShown } from '../src/proScroll';
import ImportwisePlugin from '../src/main';
import { importDocx } from '../src/core/importDocx';

(globalThis as unknown as { DOMParser: unknown }).DOMParser = DOMParser;
(globalThis as unknown as { window: unknown }).window = { setTimeout, clearTimeout, open: () => {} };
(globalThis as unknown as { createFragment: typeof createFragment }).createFragment = createFragment;
const fail = (m: string) => { console.error(`not ok - ${m}`); process.exit(1); };
const assert = (c: unknown, m: string) => { if (!c) fail(m); };

void (async () => {
	const app = new App();
	const plugin = new ImportwisePlugin(app as never, { id: 'importwise' } as never);
	(plugin as unknown as { app: App }).app = app;
	await plugin.onload();
	const commands = (plugin as unknown as { commands: Array<{ id: string; name: string; callback?: () => void; checkCallback?: (checking: boolean) => boolean }> }).commands;
	const ids = commands.map((c) => c.id);
	assert(ids.join(',') === 'import-docx,import-docx-batch,import-current-docx,upgrade-or-enter-license', `commands: ${ids.join(',')}`);
	const upgrade = commands.find((c) => c.id === 'upgrade-or-enter-license')!;
	assert(upgrade.name === 'Upgrade to Pro or enter license key', upgrade.name);
	assert(!upgrade.id.includes('importwise') && !upgrade.id.includes('obsidian'), upgrade.id);
	assert(upgradeCommandShown(false, true) && !upgradeCommandShown(true, true) && !upgradeCommandShown(false, false) && !upgradeCommandShown(true, false), 'command visibility');
	const opened: string[] = [];
	app.setting = { open() { opened.push('open'); }, openTabById(id) { opened.push(id); } };
	assert(upgrade.checkCallback!(true) === true && opened.length === 0, 'checking does not open settings');
	assert(upgrade.checkCallback!(false) === true && opened.join(',') === 'open,importwise', `opened ${opened.join(',')}`);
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
	// Batch import is Pro-only: free users get a notice, nothing is written. Same feature, once per session.
	const before = app.vault.files.size;
	const batchAt = notices.length;
	const buttonsAt = noticeButtons.length;
	const batch = commands.find((c) => c.id === 'import-docx-batch')!;
	batch.callback!();
	batch.callback!();
	const batchNotices = notices.slice(batchAt).filter((n) => /Importing several documents at once is part of Importwise Pro/.test(n));
	assert(batchNotices.length === 1, `batch notices ${batchNotices.length}`);
	assert(batchNotices[0] === 'Importing several documents at once is part of Importwise Pro. Importing one document at a time is free. To buy Pro (US$12 once) or enter your license key, open Settings → Importwise.', batchNotices[0] ?? '');
	assert(app.vault.files.size === before, 'batch gated');
	const batchButtons = noticeButtons.slice(buttonsAt).filter((b) => b.text === 'Open Pro settings');
	assert(batchButtons.length === 1, `batch buttons ${batchButtons.length}`);
	opened.length = 0;
	batchButtons[0]!.click();
	assert(opened.join(',') === 'open,importwise', `notice link opened ${opened.join(',')}`);
	// A different Pro action is its own notice, still once.
	const folder = new TFolder();
	const child = new TFile();
	child.extension = 'docx';
	folder.children = [child];
	const menu = new Menu();
	assert(app.fileMenu, 'file menu registered');
	app.fileMenu!(menu, folder);
	const folderItem = menu.items.find((i) => i.title === 'Import all Word documents here');
	assert(folderItem, 'folder item');
	const folderAt = notices.length;
	const folderButtonsAt = noticeButtons.length;
	folderItem!.click();
	folderItem!.click();
	const folderNotices = notices.slice(folderAt).filter((n) => /Importing a folder of documents is part of Importwise Pro/.test(n));
	assert(folderNotices.length === 1, `folder notices ${folderNotices.length}`);
	assert(noticeButtons.slice(folderButtonsAt).filter((b) => b.text === 'Open Pro settings').length === 1, 'folder link once');
	assert(app.vault.files.size === before, 'folder gated');
	await plugin.importMany([source], 'Batch');
	assert(app.vault.getAbstractFileByPath('Batch/Research.md'), 'importMany writes notes');
	// Pro already on: the upgrade command is not listed, and running it does not open settings.
	const proApp = new App();
	const proOpened: string[] = [];
	proApp.setting = { open() { proOpened.push('open'); }, openTabById(id) { proOpened.push(id); } };
	const proPlugin = new ImportwisePlugin(proApp as never, { id: 'importwise' } as never);
	(proPlugin as unknown as { app: App }).app = proApp;
	const now = Date.now();
	(proPlugin as unknown as { data: unknown }).data = {
		license: { key: 'KEY', activationId: 'act-1', status: 'valid', lastValidatedAt: now, lastCheckedAt: now, lastSeenAt: now, expiresAt: null, message: '' },
	};
	await proPlugin.onload();
	const proUpgrade = (proPlugin as unknown as { commands: Array<{ id: string; checkCallback?: (checking: boolean) => boolean }> }).commands.find((c) => c.id === 'upgrade-or-enter-license')!;
	assert(proPlugin.isPro(), 'fixture is Pro');
	assert(proUpgrade.checkCallback!(true) === false && proUpgrade.checkCallback!(false) === false, 'upgrade command hidden while Pro');
	assert(proOpened.length === 0, 'hidden command does not open settings');
	console.log('plugin smoke test passed');
})().catch((e) => fail(String(e instanceof Error ? e.stack : e)));
