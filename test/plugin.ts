import { readFileSync } from 'node:fs';
import { DOMParser } from '@xmldom/xmldom';
import { App, Menu, MockEl, TFile, TFolder, createFragment, focusedEl, noticeButtons, noticeTimeouts, notices, openedModals } from './obsidian-mock';
import { upgradeCommandShown } from '../src/proScroll';
import ImportwisePlugin, { BatchModal, PreviewModal, previewProOfferVisible } from '../src/main';
import { importDocx } from '../src/core/importDocx';
import { BuyGate } from '../src/license/buyGate';
import { CHECKOUT_URL } from '../src/license/checkout';

(globalThis as unknown as { DOMParser: unknown }).DOMParser = DOMParser;
(globalThis as unknown as { window: unknown }).window = { setTimeout, clearTimeout, open: () => {} };
(globalThis as unknown as { createFragment: typeof createFragment }).createFragment = createFragment;
const fail = (m: string) => { console.error(`not ok - ${m}`); process.exit(1); };
const assert = (c: unknown, m: string) => { if (!c) fail(m); };
const allText = (el: MockEl): string => el.textContent + el.children.map(allText).join('');
const buttons = (el: MockEl): MockEl[] => {
	const out: MockEl[] = [];
	const walk = (n: MockEl) => { if (n.tag === 'button') out.push(n); for (const c of n.children) walk(c); };
	walk(el);
	return out;
};
const BUNDLE_URL = 'https://formchime.com/obsidian-bundle/';
const PAID_LINE = 'Paid? Polar emails your license key. Paste it into License key below and press Activate. No email? Check spam or sign in at polar.sh/formchime/portal.';
const SIBLING_HINT = 'Moving other files?';
const siblingLinks = (el: MockEl) => el.querySelectorAll('a').filter((a) => (a.attrs.href ?? '').startsWith('obsidian://show-plugin?id='));
const assertSiblingHint = (el: MockEl, where: string) => {
	const hints = el.querySelectorAll('.importwise-sibling-hint');
	assert(hints.length === 1, `${where}: one sibling hint, got ${hints.length}`);
	const links = siblingLinks(hints[0]!);
	assert(links.length === 3, `${where}: three plugin links`);
	assert(links[0]!.attrs.href === 'obsidian://show-plugin?id=binderwise' && links[0]!.textContent === 'Binderwise', `${where}: Binderwise link`);
	assert(links[1]!.attrs.href === 'obsidian://show-plugin?id=sheetwise' && links[1]!.textContent === 'Sheetwise', `${where}: Sheetwise link`);
	assert(links[2]!.attrs.href === 'obsidian://show-plugin?id=passagewise' && links[2]!.textContent === 'Passagewise', `${where}: Passagewise link`);
	assert(allText(hints[0]!).includes('imports Scrivener projects') && allText(hints[0]!).includes('imports Excel/CSV'), `${where}: ${allText(hints[0]!)}`);
};
const assertNoSiblingHint = (el: MockEl, where: string) => {
	assert(el.querySelectorAll('.importwise-sibling-hint').length === 0 && !allText(el).includes(SIBLING_HINT), `${where}: no sibling hint`);
};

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
	assert(/imported: \d{4}-\d{2}-\d{2}/.test(note), `imported day missing:\n${note.slice(0, 400)}`);
	assert(/!\[\[Research-1\.png(\|[^\]]*)?\]\]/.test(note) && /!\[\[Research-2\.jpg/.test(note), `image links:\n${[...note.matchAll(/!\[\[[^\]]+\]\]/g)].join(', ')}`);
	assert(!note.includes('\uFDD0'), 'no placeholders left');
	assert(app.vault.getAbstractFileByPath('attachments/Research-1.png') && app.vault.getAbstractFileByPath('attachments/Research-1 1.png'), 'images unique across imports');
	// The preview dialog is created without touching Obsidian's read-only Modal members.
	const noticesBefore = notices.length;
	await plugin.importOne(source);
	assert(!notices.slice(noticesBefore).some((n) => /Could not import/.test(n)), `importOne failed: ${notices.slice(noticesBefore).join(' | ')}`);
	const researchPreview = openedModals.at(-1);
	assert(researchPreview instanceof PreviewModal, 'import opens a preview');
	assert(/Will save as .+\.md\./.test(allText(researchPreview.contentEl)), allText(researchPreview.contentEl));
	const researchOffer = buttons(researchPreview.contentEl).filter((b) => b.textContent === 'See Importwise Pro');
	assert(researchOffer.length === 1 && !researchOffer[0]!.hasClass('mod-cta'), 'equation fixture shows a normal See Importwise Pro button');
	assert(/This document has \d+ equations that Pro keeps\./.test(allText(researchPreview.contentEl)), allText(researchPreview.contentEl));
	assertSiblingHint(researchPreview.contentEl, 'preview');
	// Free import of a document with equations: the Imported notice offers Pro, once.
	const importBtn = buttons(researchPreview.contentEl).find((b) => b.textContent === 'Import');
	assert(importBtn, 'import button');
	const offerAt = notices.length;
	const offerButtonsAt = noticeButtons.length;
	await importBtn.click();
	const offerNotice = notices[offerAt] ?? '';
	assert(/Imported “Research\.docx” as Research/.test(offerNotice), offerNotice);
	assert(/This document had \d+ equations that Importwise Pro \(US\$12 once\) keeps\./.test(offerNotice), offerNotice);
	assert(offerNotice.includes(SIBLING_HINT) && offerNotice.includes('Binderwise') && offerNotice.includes('Sheetwise') && offerNotice.includes('Passagewise'), offerNotice);
	assert(noticeTimeouts[offerAt] === 15000, `offer timeout ${noticeTimeouts[offerAt]}`);
	const seeImported = noticeButtons.slice(offerButtonsAt).filter((b) => b.text === 'See Importwise Pro');
	const dismissImported = noticeButtons.slice(offerButtonsAt).filter((b) => b.text === "Don't show again");
	const openImported = noticeButtons.slice(offerButtonsAt).filter((b) => b.text === 'Open note');
	assert(seeImported.length === 1 && dismissImported.length === 1, `offer buttons see=${seeImported.length} dismiss=${dismissImported.length}`);
	assert(openImported.length === 1, `open note buttons ${openImported.length}`);
	const openedBeforeJump = app.openedFiles.length;
	openImported[0]!.click();
	assert(app.openedFiles.length === openedBeforeJump + 1, 'Open note opens the imported file');
	assert(plugin.importOfferShown === true, 'shown once this session');
	opened.length = 0;
	seeImported[0]!.click();
	assert(opened.join(',') === 'open,importwise', `import offer opened ${opened.join(',')}`);
	// Same session: a second successful import does not offer again.
	const sessionAt = noticeButtons.length;
	const sessionNotices = notices.length;
	await plugin.importOne(source);
	const sessionPreview = openedModals.at(-1);
	assert(sessionPreview instanceof PreviewModal, 'second import opens a preview');
	const sessionImport = buttons(sessionPreview.contentEl).find((b) => b.textContent === 'Import');
	assert(sessionImport, 'second import button');
	await sessionImport.click();
	assert(notices[sessionNotices]?.startsWith('Imported '), notices[sessionNotices] ?? '');
	assert(!/Importwise Pro \(US\$12 once\)/.test(notices[sessionNotices] ?? ''), 'once per session');
	assert(!(notices[sessionNotices] ?? '').includes(SIBLING_HINT), 'sibling hint follows the once-per-session offer');
	assert(!noticeButtons.slice(sessionAt).some((b) => b.text === 'See Importwise Pro'), 'no second See Importwise Pro');
	// Don't show again is saved, and a later session does not offer.
	plugin.importOfferShown = false;
	dismissImported[0]!.click();
	assert(plugin.settings.importOfferDismissed === true, 'dismissed');
	const saved = JSON.stringify((plugin as unknown as { data: unknown }).data ?? {});
	assert(saved.includes('"importOfferDismissed":true'), saved);
	const dismissedAt = noticeButtons.length;
	const dismissedNotices = notices.length;
	await plugin.importOne(source);
	const dismissedPreview = openedModals.at(-1);
	assert(dismissedPreview instanceof PreviewModal, 'dismissed import opens a preview');
	const dismissedImport = buttons(dismissedPreview.contentEl).find((b) => b.textContent === 'Import');
	assert(dismissedImport, 'dismissed import button');
	await dismissedImport.click();
	assert(notices[dismissedNotices]?.startsWith('Imported '), notices[dismissedNotices] ?? '');
	assert(!noticeButtons.slice(dismissedAt).some((b) => b.text === 'See Importwise Pro' || b.text === "Don't show again"), 'dismissed import has no offer');
	assert(!(notices[dismissedNotices] ?? '').includes(SIBLING_HINT), 'dismissed import has no sibling hint');
	// Free multi-file workflow: a non-destructive list, nothing written until the first document is imported.
	const before = app.vault.files.size;
	const sourceB = { name: 'Notes.docx', size: data.byteLength, read: async () => buf };
	plugin.handlePickedSources([source, sourceB]);
	const batchPreview = openedModals.at(-1);
	assert(batchPreview instanceof BatchModal, 'several files open the batch preview');
	assert(allText(batchPreview.contentEl).includes('Importing several documents at once is part of Importwise Pro'), allText(batchPreview.contentEl));
	assertSiblingHint(batchPreview.contentEl, 'free batch');
	assert(allText(batchPreview.contentEl).includes('Research.docx') && allText(batchPreview.contentEl).includes('Notes.docx'), allText(batchPreview.contentEl));
	assert(!buttons(batchPreview.contentEl).some((b) => b.textContent === 'Import all'), 'free batch has no Import all');
	assert(buttons(batchPreview.contentEl).some((b) => b.textContent === 'Import the first document'), 'free batch can import the first document');
	assert(app.vault.files.size === before, 'batch preview writes nothing');
	const seeBatch = buttons(batchPreview.contentEl).find((b) => b.textContent === 'See Importwise Pro');
	assert(seeBatch, 'free batch offers Pro');
	seeBatch.click();
	assert(allText(batchPreview.contentEl).includes('Finish this import first'), allText(batchPreview.contentEl));
	assert(app.vault.files.size === before, 'seeing Pro from batch writes nothing');
	batchPreview.close();

	const folder = new TFolder();
	folder.path = 'Inbox';
	const child = new TFile();
	child.extension = 'docx';
	child.path = 'Inbox/a.docx';
	child.name = 'a.docx';
	const child2 = new TFile();
	child2.extension = 'docx';
	child2.path = 'Inbox/b.docx';
	child2.name = 'b.docx';
	folder.children = [child, child2];
	const nested = new TFolder();
	nested.path = 'Inbox/Sub';
	const nestedFile = new TFile();
	nestedFile.extension = 'docx';
	nestedFile.path = 'Inbox/Sub/c.docx';
	nestedFile.name = 'c.docx';
	nested.children = [nestedFile];
	folder.children.push(nested);
	const menu = new Menu();
	assert(app.fileMenu, 'file menu registered');
	app.fileMenu!(menu, folder);
	const folderItem = menu.items.find((i) => i.title === 'Import all Word documents here');
	const nestedItem = menu.items.find((i) => i.title === 'Import Word documents here and in subfolders');
	assert(folderItem && nestedItem, `folder items ${menu.items.map((i) => i.title).join(',')}`);
	folderItem!.click();
	const folderPreview = openedModals.at(-1);
	assert(folderPreview instanceof BatchModal, 'folder import opens the batch preview');
	assert(allText(folderPreview.contentEl).includes('Inbox/a.docx') && allText(folderPreview.contentEl).includes('Inbox/b.docx'), allText(folderPreview.contentEl));
	assert(!allText(folderPreview.contentEl).includes('Inbox/Sub/c.docx'), 'top-level folder import leaves subfolders out');
	assert(app.vault.files.size === before, 'folder preview writes nothing');
	folderPreview.close();
	nestedItem!.click();
	const nestedPreview = openedModals.at(-1);
	assert(nestedPreview instanceof BatchModal, 'recursive folder import opens the batch preview');
	assert(allText(nestedPreview.contentEl).includes('Inbox/Sub/c.docx') && allText(nestedPreview.contentEl).includes('including subfolders'), allText(nestedPreview.contentEl));
	nestedPreview.close();

	assert(app.editorDrop, 'editor drop registered');
	const dropBuf = buf;
	let prevented = false;
	app.editorDrop!({
		defaultPrevented: false,
		preventDefault() { prevented = true; this.defaultPrevented = true; },
		dataTransfer: { files: [{ name: 'Drop.docx', size: data.byteLength, arrayBuffer: async () => dropBuf }] },
	});
	assert(prevented, 'docx drop is handled');
	await new Promise((r) => setTimeout(r, 30));
	const dropPreview = openedModals.at(-1);
	assert(dropPreview instanceof PreviewModal, 'dropping one docx opens the single-file preview');
	dropPreview.close();
	prevented = false;
	const mixedBefore = openedModals.length;
	app.editorDrop!({
		defaultPrevented: false,
		preventDefault() { prevented = true; },
		dataTransfer: { files: [{ name: 'Drop.docx', size: 1, arrayBuffer: async () => dropBuf }, { name: 'photo.png', size: 1, arrayBuffer: async () => dropBuf }] },
	});
	assert(!prevented && openedModals.length === mixedBefore, 'mixed drop stays with Obsidian');
	plugin.settings.dropToImport = false;
	prevented = false;
	app.editorDrop!({
		defaultPrevented: false,
		preventDefault() { prevented = true; },
		dataTransfer: { files: [{ name: 'Drop.docx', size: data.byteLength, arrayBuffer: async () => dropBuf }] },
	});
	assert(!prevented, 'drop setting off leaves the file with Obsidian');
	plugin.settings.dropToImport = true;

	await plugin.importMany([source], 'Batch');
	assert(app.vault.getAbstractFileByPath('Batch/Research.md'), 'importMany writes notes');
	const batchNoticeAt = noticeButtons.length;
	assert(noticeButtons.slice(batchNoticeAt - 1).some((b) => b.text === 'Open first note') || noticeButtons.some((b) => b.text === 'Open first note'), 'batch notice can open the first note');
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
	proPlugin.settings.nameTemplate = '{{date}} {{title}}';
	const titled = proPlugin.noteNameFor(source, doc);
	assert(titled.includes('Decision Making Under Uncertainty') || titled.includes(proPlugin.today()), `pro template name ${titled}`);
	assert(plugin.noteNameFor(source, doc) === 'Research', `free name stays the file name, got ${plugin.noteNameFor(source, doc)}`);
	assert(titled.startsWith(proPlugin.today()) && titled.includes('Decision Making Under Uncertainty'), `pro template name ${titled}`);
	const proSourceB = { name: 'Second.docx', size: data.byteLength, read: async () => buf };
	proPlugin.openBatch([source, proSourceB], 'ProBatch', false);
	const proBatch = openedModals.at(-1);
	assert(proBatch instanceof BatchModal, 'pro batch opens the list');
	assert(buttons(proBatch.contentEl).some((b) => b.textContent === 'Import all'), 'pro batch can import all');
	assert(!allText(proBatch.contentEl).includes('Importing several documents at once is part of Importwise Pro'), 'pro batch has no free gate');
	assertNoSiblingHint(proBatch.contentEl, 'pro batch');
	const importAll = buttons(proBatch.contentEl).find((b) => b.textContent === 'Import all');
	await importAll!.click();
	assert(proApp.vault.getFiles().some((f) => f.path.startsWith('ProBatch/') && f.extension === 'md'), 'Import all writes notes');
	assert(proUpgrade.checkCallback!(true) === false && proUpgrade.checkCallback!(false) === false, 'upgrade command hidden while Pro');
	assert(proOpened.length === 0, 'hidden command does not open settings');

	// A document with no comments, revisions or equations has no Pro offer.
	const loBytes = readFileSync('test/fixtures/libreoffice-notes.docx');
	const loBuf = loBytes.buffer.slice(loBytes.byteOffset, loBytes.byteOffset + loBytes.byteLength);
	await plugin.importOne({ name: 'Notes.docx', size: loBytes.byteLength, read: async () => loBuf });
	const plainPreview = openedModals.at(-1);
	assert(plainPreview instanceof PreviewModal, 'plain import opens a preview');
	assert(!buttons(plainPreview.contentEl).some((b) => b.textContent === 'See Importwise Pro'), allText(plainPreview.contentEl));
	assert(!allText(plainPreview.contentEl).includes('that Pro keeps'), 'no offer line without pro content');
	assertNoSiblingHint(plainPreview.contentEl, 'plain preview');

	// 2 comments and 1 equation (no shipped fixture has that exact mix): the offer lists only those.
	// See Importwise Pro stays in the preview and Import still writes the note.
	const shaped = new PreviewModal(plugin, source, {
		...doc,
		result: { ...doc.result, stats: { ...doc.result.stats, comments: 2, revisions: 0, equations: 1 } },
	}, { comments: false, revisions: false, equations: false });
	const steps: string[] = [];
	const origClose = shaped.close.bind(shaped);
	shaped.close = () => { steps.push('close'); origClose(); };
	const origOpen = plugin.openProSettings.bind(plugin);
	plugin.openProSettings = () => { steps.push('settings'); origOpen(); };
	const filesBeforeOffer = app.vault.getFiles().filter((f) => f.extension === 'md').length;
	shaped.open();
	assert(allText(shaped.contentEl).includes('This document has 2 comments and 1 equation that Pro keeps.'), allText(shaped.contentEl));
	assertSiblingHint(shaped.contentEl, 'shaped preview');
	const seePro = buttons(shaped.contentEl).find((b) => b.textContent === 'See Importwise Pro');
	assert(seePro && !seePro.hasClass('mod-cta'), 'See Importwise Pro is not a call-to-action button');
	const openedAt = opened.length;
	seePro.click();
	assert(steps.length === 0, `preview stayed open (${steps.join(',')})`);
	assert(opened.slice(openedAt).length === 0, 'seeing Pro in the preview does not open settings');
	assert(!notices.some((n) => n === 'Your import was not written. Run Importwise again after you activate.'), 'no kept-preview notice');
	assert(allText(shaped.contentEl).includes('Finish this import first. After it is written, open Settings → Importwise to get Pro or enter your license key.'), allText(shaped.contentEl));
	assert(shaped.contentEl.querySelectorAll('.importwise-preview-next').length === 1, 'one finish-first line');
	seePro.click();
	assert(shaped.contentEl.querySelectorAll('.importwise-preview-next').length === 1, 'second click does not add another line');
	assert(focusedEl?.textContent === 'Import' && focusedEl.hasClass('mod-cta'), 'focus stays on Import');
	assert(app.vault.getFiles().filter((f) => f.extension === 'md').length === filesBeforeOffer, 'seeing Pro does not write the note');
	const importAfter = buttons(shaped.contentEl).find((b) => b.textContent === 'Import');
	assert(importAfter, 'import button remains');
	await importAfter.click();
	assert(steps.join(',') === 'close', `import closes the preview (${steps.join(',')})`);
	assert(app.vault.getFiles().filter((f) => f.extension === 'md').length === filesBeforeOffer + 1, 'Import still writes the note');
	assert(previewProOfferVisible(true, false, ['2 comments']) === true, 'offer when checkout is open');
	assert(previewProOfferVisible(false, false, ['2 comments']) === false, 'no offer when checkout is closed');
	assert(previewProOfferVisible(true, true, ['2 comments', '1 equation']) === false, 'no offer for Pro');
	assert(previewProOfferVisible(true, false, []) === false, 'no offer without hints');

	const proModals = openedModals.length;
	await proPlugin.importOne(source);
	const proPreview = openedModals.at(-1);
	assert(openedModals.length === proModals + 1 && proPreview instanceof PreviewModal, 'pro import opens a preview');
	assert(!buttons(proPreview.contentEl).some((b) => b.textContent === 'See Importwise Pro'), 'pro user sees no offer even when the file has equations');
	assertNoSiblingHint(proPreview.contentEl, 'pro preview');

	type RowItem = { name: string; desc?: string; visible?: () => boolean };
	interface Tab {
		display(): void;
		hide(): void;
		containerEl: MockEl;
		buyGate: BuyGate | null;
		getSettingDefinitions(): Array<{ items: RowItem[] }>;
	}
	const tab = (plugin as unknown as { settingTab: Tab }).settingTab;
	const settingRows = () => tab.getSettingDefinitions().flatMap((g) => g.items);
	for (const name of ['Docxwise', 'Passagewise', 'Streakwise', 'Binderwise', 'Sheetwise', 'Mapwise']) {
		assert(settingRows().some((r) => r.name === name), `missing plugin link ${name}`);
	}
	assert(settingRows().some((r) => r.name === 'Import Word files dropped onto a note'), 'drop setting');
	assert(tab.getSettingDefinitions().some((g) => (g as { heading?: string }).heading === 'More from FormChime'), 'settings heading More from FormChime');
	assert(settingRows().some((r) => r.name === 'Note name template'), 'template setting listed');
	assert(settingRows().find((r) => r.name === 'Note name template')?.visible?.() === false, 'template hidden without Pro');
	const buyRow = () => settingRows().find((r) => r.name === 'Get Importwise Pro');
	assert(buyRow()?.visible?.() === false, 'buy row hidden while the region is unknown');
	assert(settingRows().find((r) => r.name === 'Checking region…')?.visible?.() === true, 'region check row while unknown');
	const settle = async (kind: 'show' | 'hide' | 'error') => {
		const get = kind === 'error'
			? async () => ({ status: 500, json: null })
			: async () => ({ status: 200, json: { blocked: kind === 'hide' } });
		tab.buyGate = new BuyGate(get);
		await tab.buyGate.ensure(() => {});
	};
	await settle('show');
	assert(buyRow()?.visible?.() === true, 'buy row visible when the region is allowed');
	assert(buyRow()?.desc?.includes('US$39') && buyRow()?.desc?.includes('Or choose the Obsidian Pro Bundle') && buyRow()?.desc?.includes('includes Importwise Pro'), buyRow()?.desc ?? '');
	await settle('hide');
	assert(buyRow()?.visible?.() === false, 'buy row hidden when the region is blocked');
	await settle('error');
	assert(buyRow()?.visible?.() === false, 'buy row hidden when the region check fails');
	assert(settingRows().some((r) => r.desc?.includes("Couldn't check your region") && r.visible?.()), 'error note is shown');

	await settle('show');
	const openedUrls: string[] = [];
	(window as unknown as { open: (u: string) => void }).open = (u: string) => { openedUrls.push(u); };
	tab.display();
	const bundle = tab.containerEl.querySelector('.iw-bundle-link');
	assert(bundle?.attrs.href === BUNDLE_URL && bundle.textContent === 'Obsidian Pro Bundle (6 plugins, US$39 once)', `bundle link ${bundle?.attrs.href} ${bundle?.textContent}`);
	assert(allText(tab.containerEl).includes('US$39'), 'rendered description includes the bundle price');
	const consentBox = tab.containerEl.querySelector('input');
	assert(consentBox, 'consent checkbox');
	bundle.click();
	assert(openedUrls.join(',') === BUNDLE_URL && consentBox.checked === false, `bundle click opened ${openedUrls.join(',')}`);
	const buy = buttons(tab.containerEl).find((b) => b.textContent === 'Buy Pro – US$12');
	assert(buy, 'buy button');
	buy.click();
	assert(openedUrls.length === 1 && !tab.containerEl.querySelector('.iw-paid-hint'), 'unchecked Buy does not open checkout or show the paid line');
	consentBox.checked = true;
	consentBox.emit('change');
	buy.click();
	assert(openedUrls[1] === CHECKOUT_URL, `checkout ${openedUrls.join(',')}`);
	assert(tab.containerEl.querySelector('.iw-paid-hint')?.textContent === PAID_LINE, tab.containerEl.querySelector('.iw-paid-hint')?.textContent ?? '');
	const pluginState = plugin as unknown as { data: unknown; settings: unknown };
	assert(!JSON.stringify(pluginState.data ?? {}).includes('Paid?'), 'paid line is not stored');
	assert(!JSON.stringify(pluginState.settings).includes('Paid?') && !JSON.stringify(pluginState.settings).includes('obsidian-bundle'), 'settings stay free of promo copy');
	tab.hide();
	await settle('show');
	tab.display();
	assert(!tab.containerEl.querySelector('.iw-paid-hint'), 'paid line disappears when settings are opened again');
	assert(tab.containerEl.querySelector('.iw-bundle-link'), 'bundle link is back with the buy row');
	await settle('hide');
	tab.display();
	assert(!allText(tab.containerEl).includes('US$39') && !tab.containerEl.querySelector('.iw-bundle-link'), 'blocked region hides the bundle with the buy row');
	await settle('error');
	tab.display();
	assert(!allText(tab.containerEl).includes('US$39'), 'failed region check hides the bundle');
	assert(allText(tab.containerEl).includes("Couldn't check your region"), 'failed region check keeps its note');
	tab.buyGate = new BuyGate(() => new Promise(() => {}));
	tab.display();
	assert(allText(tab.containerEl).includes('Checking region') && !allText(tab.containerEl).includes('US$39'), 'unknown region hides the bundle');

	const proTab = (proPlugin as unknown as { settingTab: Tab }).settingTab;
	proTab.display();
	assert(!allText(proTab.containerEl).includes('US$39') && !proTab.containerEl.querySelector('.iw-bundle-link'), 'pro users do not see the bundle row');
	console.log('plugin smoke test passed');
})().catch((e) => fail(String(e instanceof Error ? e.stack : e)));
