import {
	App, ButtonComponent, FuzzyMatch, FuzzySuggestModal, Menu, Modal, Notice, Platform, Plugin, PluginSettingTab, Setting,
	SettingDefinitionGroup, SettingDefinitionItem, TAbstractFile, TFile, TFolder, normalizePath, requestUrl, requireApiVersion,
} from 'obsidian';
import { importDocx, ImportedDoc, isDocxName, ProFeatures, proOptions } from './core/importDocx';
import { baseName, buildNote, proKeepsList, resolveMedia, safeName, summarize, uniquePath } from './core/note';
import {
	BATCH_FREE_LINE, IMPORT_ALL_LABEL, IMPORT_FIRST_LABEL,
	batchSummaryText, collectDocxPaths, destinationFor, destinationText, importedDay, importedNoticeText,
	nameFromTemplate, nameVars, shouldInterceptDrop, FolderWalk,
} from './core/workflow';
import { renderOpenFirstNote, renderOpenNote } from './importedNotice';
import { MediaFile } from './core/convert';
import { XmlParser } from './core/xml';
import { DocxOpenError } from './core/zip';
import { LicenseManager, DEFAULT_LICENSE_CONFIG } from './license/licenseManager';
import { EMPTY_LICENSE, HttpPost, LicenseCache } from './license/types';
import { KeyStore, selectKeyStore } from './license/keyStore';
import { BuyGate } from './license/buyGate';
import { CHECKOUT_READY, CHECKOUT_URL } from './license/checkout';
import { ConsentState, openCheckoutIfConsented } from './license/consent';
import { buildConsentBlock } from './license/consentUi';
import { obsidianHttpGetJson } from './license/obsidianHttp';
import { appLocalStore, buildDeviceLabel, getDeviceCode } from './license/deviceLabel';
import { proConsentIsShown, scrollProSectionIntoView, upgradeCommandShown } from './proScroll';
import { SEE_PRO_LABEL, importOfferText, renderImportOffer } from './importOffer';
import { renderSiblingHint } from './siblingHint';
import {
	OBSIDIAN_BUNDLE_URL, appendBundleButton, renderComparisonTable, renderLicenseFeedback,
	renderMilestoneNotice, shouldShowMilestoneOffer,
} from './upgradeUi';

interface Settings {
	folder: string;
	titleAsHeading: boolean;
	underline: boolean;
	addProperties: boolean;
	openAfter: boolean;
	/** Pro features the user wants when Pro is active. */
	keepComments: boolean;
	keepRevisions: boolean;
	equationsAsLatex: boolean;
	/** Drop a .docx onto an open note to import it. Off: Obsidian copies the file into the vault. */
	dropToImport: boolean;
	/** Pro: {{name}}, {{title}}, {{author}}, {{date}}. Free imports always use the file name. */
	nameTemplate: string;
	/** The Pro line in the import notice was turned off with "Don't show again". */
	importOfferDismissed: boolean;
	freeUseCount: number;
	milestoneOfferDismissed: boolean;
	license: LicenseCache;
}

const DEFAULTS: Settings = {
	folder: '',
	titleAsHeading: true,
	underline: true,
	addProperties: true,
	openAfter: true,
	keepComments: true,
	keepRevisions: true,
	equationsAsLatex: true,
	dropToImport: true,
	nameTemplate: '{{name}}',
	importOfferDismissed: false,
	freeUseCount: 0,
	milestoneOfferDismissed: false,
	license: { ...EMPTY_LICENSE },
};

/** Static sentence on the Get Pro row. The price phrase links to the bundle page; nothing is fetched. */
const BUNDLE_URL = 'https://formchime.com/obsidian-bundle/';
const BUNDLE_PRICE = 'Obsidian Pro Bundle (6 plugins, US$39 once)';
const GET_PRO_DESC = 'Batch import, comments, tracked changes, LaTeX equations and a note-name template. US$12 once (plus tax), all future updates, 5 devices, 14-day refund; not sold in Japan. Or choose the Obsidian Pro Bundle (6 plugins, US$39 once), which includes Importwise Pro. Bought separately, the six Pro licenses are US$76.';
const PAID_HINT = 'Paid? Polar emails your license key. Paste it into License key below and press Activate. No email? Check spam or sign in at polar.sh/formchime/portal.';
/** Shown in the preview when See Importwise Pro is clicked. The preview stays open so Import still writes the note. */
const PREVIEW_FINISH_FIRST = 'Finish this import first. After it is written, open Settings → Importwise to get Pro or enter your license key.';

/**
 * The preview offers Pro only when this build can sell it, the user is not on Pro,
 * and the document actually has comments, tracked changes or equations.
 */
export function previewProOfferVisible(checkoutReady: boolean, isPro: boolean, proHints: readonly string[]): boolean {
	return checkoutReady && !isPro && proHints.length > 0;
}

/** Turns the bundle price in the Get Pro description into a link. Same open path as the Terms link. */
function linkBundlePrice(descEl: HTMLElement, openUrl: (url: string) => void): void {
	const full = descEl.textContent ?? '';
	const at = full.indexOf(BUNDLE_PRICE);
	if (at < 0) return;
	descEl.empty();
	descEl.appendText(full.slice(0, at));
	const link = descEl.createEl('a', {
		cls: 'iw-bundle-link',
		text: BUNDLE_PRICE,
		attr: { href: BUNDLE_URL, target: '_blank', rel: 'noopener' },
	});
	link.createSpan({ cls: 'iw-sr-only', text: ' (opens in new window)' });
	link.addEventListener('click', (e) => {
		e.preventDefault();
		e.stopPropagation();
		openUrl(BUNDLE_URL);
	});
	descEl.appendText(full.slice(at + BUNDLE_PRICE.length));
}

/** Other FormChime plugins, shown as plain links in settings (static, no network). */
const MORE_PLUGINS = [
	{ id: 'docxwise', name: 'Docxwise', desc: 'Export notes to clean .docx files without Pandoc.' },
	{ id: 'passagewise', name: 'Passagewise', desc: 'Import ebook highlights into one note per book, without duplicates.' },
	{ id: 'streakwise', name: 'Streakwise', desc: 'A habit heatmap and streak tracker for your daily notes.' },
	{ id: 'binderwise', name: 'Binderwise', desc: 'Import Scrivener projects as folders and notes in binder order.' },
	{ id: 'sheetwise', name: 'Sheetwise', desc: 'Import Excel and CSV files as Markdown tables or notes with properties.' },
	{ id: 'mapwise', name: 'Mapwise', desc: 'See a note as a mind map built from its headings and lists.' },
];

const httpPost: HttpPost = async (url, body) => {
	const res = await requestUrl({ url, method: 'POST', contentType: 'application/json', headers: { 'Polar-Version': '2026-10' }, body: JSON.stringify(body), throw: false });
	let json: unknown = null;
	try { json = res.json; } catch { json = null; }
	return { status: res.status, json };
};

/** The built-in DOMParser (desktop and mobile). Office XML never contains <parsererror>, so one means the part is damaged. */
const browserXml: XmlParser = {
	parse: (s) => {
		const doc = new DOMParser().parseFromString(s, 'application/xml');
		if (doc.getElementsByTagName('parsererror').length) throw new DocxOpenError('Part of this document is damaged.');
		return doc;
	},
};

function sizeLabel(bytes: number): string {
	return bytes >= 1024 * 1024 ? `${(bytes / 1024 / 1024).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

const toBytes = (b: ArrayBuffer) => new Uint8Array(b);
const toBuffer = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;

interface Source { name: string; size: number; read: () => Promise<ArrayBuffer>; vaultPath?: string }

type PickItem = { kind: 'device' } | { kind: 'vault'; file: TFile };

class DocxPickerModal extends FuzzySuggestModal<PickItem> {
	constructor(app: App, private files: TFile[], private onChoose: (item: PickItem) => void) {
		super(app);
		this.setPlaceholder('Choose a Word document to import');
		this.setInstructions([
			{ command: '↑↓', purpose: 'to navigate' },
			{ command: '↵', purpose: 'to choose' },
			{ command: 'esc', purpose: 'to dismiss' },
		]);
	}
	getItems(): PickItem[] { return [{ kind: 'device' }, ...this.files.map((file): PickItem => ({ kind: 'vault', file }))]; }
	getItemText(item: PickItem): string { return item.kind === 'device' ? 'Choose a .docx file on this device…' : item.file.path; }
	renderSuggestion(match: FuzzyMatch<PickItem>, el: HTMLElement): void {
		super.renderSuggestion(match, el);
		const item = match.item;
		el.createDiv({ cls: 'importwise-suggestion-note', text: item.kind === 'device' ? 'The file is read once. It is not copied into your vault.' : sizeLabel(item.file.stat.size) });
	}
	onChooseItem(item: PickItem): void { this.onChoose(item); }
}

/** Shows what will be imported and where, before anything is written. */
export class PreviewModal extends Modal {
	private noteName: string;
	private folder: string;
	private addProperties: boolean;
	private importing = false;

	constructor(private plugin: ImportwisePlugin, private source: Source, private imported: ImportedDoc, private pro: ProFeatures) {
		super(plugin.app);
		this.noteName = plugin.noteNameFor(source, imported);
		this.folder = plugin.settings.folder;
		this.addProperties = plugin.settings.addProperties;
	}

	private destination() {
		return destinationFor(this.folder, this.noteName, (p) => this.plugin.pathExists(p));
	}

	onOpen(): void {
		const { contentEl } = this;
		this.setTitle(`Import “${this.source.name}”`);
		contentEl.addClass('importwise-preview');
		const sum = summarize(this.imported.result, this.pro);
		contentEl.createEl('p', { cls: 'importwise-stats', text: sum.lines.join(' · ') });
		if (sum.warnings.length) {
			const ul = contentEl.createEl('ul', { cls: 'importwise-warnings' });
			for (const w of sum.warnings) ul.createEl('li', { text: w });
		}
		if (previewProOfferVisible(CHECKOUT_READY, this.plugin.isPro(), sum.proHints)) {
			const offer = contentEl.createDiv({ cls: 'importwise-pro-offer' });
			offer.createEl('p', { text: `This document has ${proKeepsList(sum.proHints)} that Pro keeps.` });
			const seePro = offer.createEl('button', { text: SEE_PRO_LABEL, attr: { type: 'button' } });
			seePro.addEventListener('click', () => {
				// Settings is a modal too, and Obsidian shows one modal at a time. Stay in this
				// preview so Import still writes the note, and say where to open Pro afterwards.
				if (!offer.querySelector('.importwise-preview-next')) {
					offer.createEl('p', { cls: 'importwise-preview-next', text: PREVIEW_FINISH_FIRST });
				}
				contentEl.querySelector<HTMLElement>('.mod-cta')?.focus();
			});
			renderSiblingHint(contentEl);
		}
		const destEl = contentEl.createEl('p', { cls: 'importwise-destination', text: destinationText(this.destination()) });
		const refreshDest = () => { destEl.setText(destinationText(this.destination())); };
		new Setting(contentEl).setName('Note name').addText((t) => t.setValue(this.noteName).onChange((v) => { this.noteName = v; refreshDest(); }));
		new Setting(contentEl).setName('Folder').setDesc('Leave empty for the vault root. Images go where your attachment setting says.')
			.addText((t) => t.setPlaceholder('Vault root').setValue(this.folder).onChange((v) => { this.folder = v.trim(); refreshDest(); }));
		new Setting(contentEl).setName('Add document properties').setDesc('Title, author, dates, keywords and the day you imported, as note properties.')
			.addToggle((t) => t.setValue(this.addProperties).onChange((v) => { this.addProperties = v; }));
		const preview = contentEl.createEl('details', { cls: 'importwise-preview-text' });
		preview.createEl('summary', { text: 'Preview the Markdown' });
		const text = resolveMedia(this.imported.result.body, (id) => `![image ${id}]`);
		preview.createEl('pre', { text: text.length > 4000 ? `${text.slice(0, 4000)}\n…` : text });
		new Setting(contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()))
			.addButton((b: ButtonComponent) => b.setButtonText('Import').setCta().onClick(async () => {
				if (this.importing) return;
				this.importing = true;
				b.setDisabled(true);
				try {
					const dest = this.destination();
					const file = await this.plugin.writeNote(this.source, this.imported, { name: this.noteName, folder: this.folder, addProperties: this.addProperties });
					this.close();
					const message = importedNoticeText(this.source.name, dest, file.basename);
					const offer = importOfferText({
						isPro: this.plugin.isPro(),
						checkoutReady: CHECKOUT_READY,
						dismissed: this.plugin.settings.importOfferDismissed,
						shownThisSession: this.plugin.importOfferShown,
						proHints: summarize(this.imported.result, this.pro).proHints,
					});
					const fragment = createFragment();
					fragment.appendText(message);
					let notice: Notice | undefined;
					renderOpenNote(fragment, () => { notice?.hide(); void this.app.workspace.getLeaf(false).openFile(file); });
					if (offer) {
						renderImportOffer(fragment, offer, {
							open: () => { notice?.hide(); this.plugin.openProSettings(); },
							dismiss: () => {
								notice?.hide();
								this.plugin.settings.importOfferDismissed = true;
								void this.plugin.saveSettings();
							},
						});
						this.plugin.importOfferShown = true;
						renderSiblingHint(fragment);
					}
					notice = new Notice(fragment, offer ? 15000 : 10000);
					if (!this.plugin.isPro()) {
						this.plugin.settings.freeUseCount = (this.plugin.settings.freeUseCount ?? 0) + 1;
						if (!offer && shouldShowMilestoneOffer({
							isPro: false,
							dismissed: this.plugin.settings.milestoneOfferDismissed,
							freeUseCount: this.plugin.settings.freeUseCount,
							threshold: 3,
						})) {
							this.plugin.settings.milestoneOfferDismissed = true;
							const mFrag = createFragment();
							let mNotice: Notice | undefined;
							renderMilestoneNotice(mFrag, {
								text: "You've imported 3 Word documents with Importwise. Pro adds batch folder import, Word comments, tracked changes & LaTeX equations — US$12 once, or all 6 FormChime plugins for US$39.",
								proLabel: 'Get Importwise Pro',
							}, {
								openPro: () => { mNotice?.hide(); this.plugin.openProSettings(); },
								openBundle: () => { mNotice?.hide(); window.open(OBSIDIAN_BUNDLE_URL); },
								dismiss: () => { mNotice?.hide(); },
							});
							mNotice = new Notice(mFrag, 14000);
						}
						void this.plugin.saveSettings();
					}
					if (this.plugin.settings.openAfter) await this.app.workspace.getLeaf(false).openFile(file);
				} catch (e) {
					console.error('Importwise: import failed', e);
					new Notice(`Could not import “${this.source.name}”: ${(e as Error).message || String(e)}`, 10000);
					this.importing = false;
					b.setDisabled(false);
				}
			}));
	}

	onClose(): void { this.contentEl.empty(); }
}

interface BatchItem { source: Source; label: string }

/**
 * Lists the documents a batch would import. Pro writes them after Import all.
 * Free users see the same list, can import the first document, and nothing else is written.
 */
export class BatchModal extends Modal {
	private importing = false;

	constructor(private plugin: ImportwisePlugin, private items: BatchItem[], private folder: string, private recursive: boolean) {
		super(plugin.app);
	}

	onOpen(): void {
		const { contentEl } = this;
		const pro = this.plugin.isPro();
		this.setTitle(pro ? `Import ${this.items.length} Word documents` : 'Several Word documents');
		contentEl.addClass('importwise-preview');
		contentEl.addClass('importwise-batch');
		const where = this.folder ? this.folder : 'the vault root';
		contentEl.createEl('p', {
			cls: 'importwise-stats',
			text: `${this.items.length} document${this.items.length === 1 ? '' : 's'} → ${where}${this.recursive ? ', including subfolders' : ''}. Nothing is overwritten.`,
		});
		const list = contentEl.createEl('ul', { cls: 'importwise-batch-list' });
		for (const item of this.items) list.createEl('li', { text: item.label });
		if (!pro) {
			contentEl.createEl('p', { cls: 'importwise-batch-free', text: BATCH_FREE_LINE });
			if (CHECKOUT_READY) {
				const seePro = contentEl.createEl('button', { text: SEE_PRO_LABEL, attr: { type: 'button' } });
				seePro.addEventListener('click', () => {
					if (!contentEl.querySelector('.importwise-preview-next')) {
						contentEl.createEl('p', { cls: 'importwise-preview-next', text: PREVIEW_FINISH_FIRST });
					}
				});
			}
			renderSiblingHint(contentEl);
		}
		const buttons = new Setting(contentEl)
			.addButton((b) => b.setButtonText('Cancel').onClick(() => this.close()));
		if (!pro && this.items[0]) {
			buttons.addButton((b) => b.setButtonText(IMPORT_FIRST_LABEL).setCta().onClick(() => {
				const first = this.items[0].source;
				this.close();
				void this.plugin.importOne(first);
			}));
		}
		if (pro) {
			buttons.addButton((b: ButtonComponent) => b.setButtonText(IMPORT_ALL_LABEL).setCta().onClick(async () => {
				if (this.importing) return;
				this.importing = true;
				b.setDisabled(true);
				try {
					this.close();
					await this.plugin.importMany(this.items.map((i) => i.source), this.folder);
				} catch (e) {
					console.error('Importwise: batch import failed', e);
					new Notice(`Could not import these documents: ${(e as Error).message || String(e)}`, 10000);
					this.importing = false;
					b.setDisabled(false);
				}
			}));
		}
	}

	onClose(): void { this.contentEl.empty(); }
}

export default class ImportwisePlugin extends Plugin {
	settings!: Settings;
	license!: LicenseManager;
	keyStore!: KeyStore;
	deviceCode = '';
	deviceLabel = '';
	private busy = false;
	private settingTab!: ImportwiseSettingTab;
	/** Post-import Pro line already shown this session. Not saved. */
	importOfferShown = false;

	async onload() {
		await this.loadSettings();
		this.deviceCode = getDeviceCode(appLocalStore(this.app));
		this.deviceLabel = buildDeviceLabel(Platform, this.deviceCode);
		this.license = new LicenseManager(this.settings.license, DEFAULT_LICENSE_CONFIG, httpPost, () => Date.now(), async (cache) => {
			this.keyStore.save(cache.key);
			this.settings.license = cache;
			await this.saveSettings();
		}, () => performance.now(), (ms) => new Promise((r) => window.setTimeout(r, ms)));
		this.license.setDeviceLabel(this.deviceLabel);

		this.addRibbonIcon('file-input', 'Import a Word document', () => this.openPicker());
		this.addCommand({ id: 'import-docx', name: 'Import a Word document', callback: () => this.openPicker() });
		this.addCommand({
			id: 'import-docx-batch',
			name: 'Import several Word documents (Pro)',
			callback: () => { this.pickDeviceFiles(true); },
		});
		this.addCommand({
			id: 'import-current-docx',
			name: 'Import the open Word document',
			checkCallback: (checking) => {
				const file = this.app.workspace.getActiveFile();
				if (!file || file.extension.toLowerCase() !== 'docx') return false;
				if (!checking) void this.importOne(this.vaultSource(file));
				return true;
			},
		});
		this.addCommand({
			id: 'upgrade-or-enter-license',
			name: 'Upgrade to Pro or enter license key',
			checkCallback: (checking) => {
				if (!upgradeCommandShown(this.isPro(), CHECKOUT_READY)) return false;
				if (!checking) this.openProSettings();
				return true;
			},
		});
		this.registerEvent(this.app.workspace.on('file-menu', (menu: Menu, file: TAbstractFile) => {
			if (file instanceof TFile && file.extension.toLowerCase() === 'docx') {
				menu.addItem((item) => item.setTitle('Import as note').setIcon('file-input').onClick(() => void this.importOne(this.vaultSource(file))));
			} else if (file instanceof TFolder) {
				const here = this.docxInFolder(file, false);
				const nested = this.docxInFolder(file, true);
				if (here.length) {
					menu.addItem((item) => item.setTitle('Import all Word documents here').setIcon('file-input').onClick(() => {
						this.openBatch(here.map((f) => this.vaultSource(f)), file.path, false);
					}));
				}
				if (nested.length > here.length) {
					menu.addItem((item) => item.setTitle('Import Word documents here and in subfolders').setIcon('file-input').onClick(() => {
						this.openBatch(nested.map((f) => this.vaultSource(f)), file.path, true);
					}));
				}
			}
		}));
		this.registerEvent(this.app.workspace.on('editor-drop', (evt: DragEvent) => {
			if (evt.defaultPrevented || !this.settings.dropToImport) return;
			const files = Array.from(evt.dataTransfer?.files ?? []);
			if (!shouldInterceptDrop(files.map((f) => f.name))) return;
			evt.preventDefault();
			this.handlePickedSources(files.map((f): Source => ({ name: f.name, size: f.size, read: () => f.arrayBuffer() })));
		}));
		this.settingTab = new ImportwiseSettingTab(this.app, this);
		this.addSettingTab(this.settingTab);
		if (this.settings.license.key) this.app.workspace.onLayoutReady(() => { void this.license.onLoad(); });
	}

	isPro(): boolean { return this.license.isPro(); }

	/**
	 * Open this plugin's settings on the Pro section.
	 * Does not call the network or open a browser; buying stays on the settings page.
	 * `App.setting` is not in the public typings. eslint-plugin-obsidianmd only
	 * flags members that are declared there, so a direct `this.app.setting` is a
	 * type error rather than a lint finding. This cast is the smallest reach
	 * into that settings opener.
	 */
	openProSettings(): void {
		const setting = (this.app as unknown as { setting?: { open(): void; openTabById(id: string): void } }).setting;
		if (!setting) return;
		setting.open();
		setting.openTabById(this.manifest.id);
		this.settingTab.scheduleScrollToPro();
	}

	private proFeatures(): ProFeatures {
		const s = this.settings;
		return proOptions(this.isPro(), { comments: s.keepComments, revisions: s.keepRevisions, equations: s.equationsAsLatex });
	}

	private vaultSource(file: TFile): Source {
		return { name: file.name, size: file.stat.size, read: () => this.app.vault.readBinary(file), vaultPath: file.path };
	}

	pathExists(path: string): boolean {
		return !!this.app.vault.getAbstractFileByPath(normalizePath(path));
	}

	today(): string { return importedDay(new Date()); }

	noteNameFor(source: Source, doc: ImportedDoc): string {
		return nameFromTemplate(
			this.settings.nameTemplate,
			nameVars(source.name, doc.result.title || doc.core.title, doc.core.author, this.today()),
			this.isPro(),
		);
	}

	handlePickedSources(sources: Source[]): void {
		if (!sources.length) return;
		if (sources.length === 1) void this.importOne(sources[0]);
		else this.openBatch(sources, this.settings.folder, false);
	}

	openBatch(sources: Source[], folder: string, recursive: boolean): void {
		const items = sources.filter((s) => isDocxName(s.name)).map((source) => ({
			source,
			label: source.vaultPath ?? source.name,
		}));
		if (!items.length) { new Notice('No Word documents to import.'); return; }
		if (items.length === 1) { void this.importOne(items[0].source); return; }
		new BatchModal(this, items, folder, recursive).open();
	}

	private folderWalk(folder: TFolder): FolderWalk {
		const files: FolderWalk['files'] = [];
		const folders: FolderWalk[] = [];
		for (const child of folder.children) {
			if (child instanceof TFile) files.push({ path: child.path, extension: child.extension });
			else if (child instanceof TFolder) folders.push(this.folderWalk(child));
		}
		return { files, folders };
	}

	private docxInFolder(folder: TFolder, recursive: boolean): TFile[] {
		const paths = new Set(collectDocxPaths(this.folderWalk(folder), recursive));
		const out: TFile[] = [];
		const walk = (f: TFolder) => {
			for (const child of f.children) {
				if (child instanceof TFile && paths.has(child.path)) out.push(child);
				else if (recursive && child instanceof TFolder) walk(child);
			}
		};
		walk(folder);
		return out;
	}

	openPicker() {
		const files = this.app.vault.getFiles().filter((f) => f.extension.toLowerCase() === 'docx').sort((a, b) => b.stat.mtime - a.stat.mtime);
		new DocxPickerModal(this.app, files, (item) => {
			if (item.kind === 'vault') void this.importOne(this.vaultSource(item.file));
			else this.pickDeviceFiles(false);
		}).open();
	}

	/** System file picker (desktop dialog, Files app on iOS and Android). Files are read once and not copied into the vault. */
	pickDeviceFiles(multiple: boolean) {
		activeDocument.querySelectorAll('input.importwise-file-input').forEach((el) => el.remove());
		const attr: Record<string, string> = { accept: '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
		if (multiple) attr.multiple = '';
		const input = activeDocument.body.createEl('input', { type: 'file', attr, cls: 'importwise-file-input' });
		const cleanup = () => input.remove();
		input.addEventListener('change', () => {
			const picked = Array.from(input.files ?? []);
			cleanup();
			const sources = picked.map((f): Source => ({ name: f.name, size: f.size, read: () => f.arrayBuffer() }));
			if (!sources.length) return;
			this.handlePickedSources(sources);
		}, { once: true });
		input.addEventListener('cancel', cleanup, { once: true });
		input.click();
	}

	private convert(bytes: Uint8Array, name: string): ImportedDoc {
		const pro = this.proFeatures();
		return importDocx(bytes, browserXml, {
			keepComments: pro.comments, keepRevisions: pro.revisions, equationsAsLatex: pro.equations,
			titleAsHeading: this.settings.titleAsHeading, underline: this.settings.underline,
			mediaBaseName: safeName(baseName(name), 'image'),
		});
	}

	async importOne(source: Source) {
		if (this.busy) { new Notice('An import is already running.'); return; }
		if (!isDocxName(source.name)) { new Notice(`“${source.name}” is not a .docx file. Importwise imports Word documents saved as .docx.`, 8000); return; }
		this.busy = true;
		const progress = source.size > 2 * 1024 * 1024 ? new Notice(`Reading “${source.name}” (${sizeLabel(source.size)})…`, 0) : null;
		try {
			const doc = this.convert(toBytes(await source.read()), source.name);
			new PreviewModal(this, source, doc, this.proFeatures()).open();
		} catch (e) {
			this.reportError(source.name, e);
		} finally {
			progress?.hide();
			this.busy = false;
		}
	}

	/** Pro: imports every document straight into one folder, then reports what happened. */
	async importMany(sources: Source[], folder: string) {
		if (this.busy) { new Notice('An import is already running.'); return; }
		this.busy = true;
		const progress = new Notice(`Importing ${sources.length} documents…`, 0);
		const failed: string[] = [];
		let done = 0;
		let first: TFile | undefined;
		try {
			for (const source of sources) {
				if (!isDocxName(source.name)) { failed.push(`${source.name} (not a .docx file)`); continue; }
				try {
					const doc = this.convert(toBytes(await source.read()), source.name);
					const written = await this.writeNote(source, doc, { name: this.noteNameFor(source, doc), folder, addProperties: this.settings.addProperties });
					if (!first) first = written;
					done++;
					progress.setMessage(`Importing documents… ${done} of ${sources.length}`);
				} catch (e) {
					console.error(`Importwise: could not import ${source.name}`, e);
					failed.push(`${source.name} (${e instanceof DocxOpenError ? e.message : 'unexpected error'})`);
				}
			}
		} finally {
			progress.hide();
			this.busy = false;
		}
		const message = batchSummaryText(done, sources.length, folder, failed);
		if (!first) { new Notice(message, 15000); return; }
		const fragment = createFragment();
		fragment.appendText(message);
		let notice: Notice | undefined;
		const firstNote = first;
		renderOpenFirstNote(fragment, () => { notice?.hide(); void this.app.workspace.getLeaf(false).openFile(firstNote); });
		notice = new Notice(fragment, 15000);
	}

	private reportError(name: string, e: unknown) {
		if (e instanceof DocxOpenError) { new Notice(`Could not import “${name}”. ${e.message}`, 10000); return; }
		console.error('Importwise: import failed', e);
		new Notice(`Could not import “${name}”: ${(e as Error).message || String(e)}`, 10000);
	}

	/** Creates the note and its images. Never overwrites: names that are taken get a number. */
	async writeNote(source: Source, doc: ImportedDoc, opts: { name: string; folder: string; addProperties: boolean }): Promise<TFile> {
		const folder = normalizePath(opts.folder || '/').replace(/^\/$/, '');
		if (folder) await this.ensureFolder(folder);
		const exists = (p: string) => !!this.app.vault.getAbstractFileByPath(normalizePath(p));
		const notePath = normalizePath(uniquePath(folder, safeName(opts.name), exists));
		const links = new Map<number, string>();
		for (const m of doc.result.media) links.set(m.id, await this.saveImage(m, notePath));
		const content = buildNote(doc.result, doc.core, { addProperties: opts.addProperties, sourceName: source.name, imported: opts.addProperties ? this.today() : undefined }, (id) => links.get(id) ?? '');
		return this.app.vault.create(notePath, content);
	}

	private async saveImage(m: MediaFile, notePath: string): Promise<string> {
		const path = await this.app.fileManager.getAvailablePathForAttachment(m.name, notePath);
		const dir = path.includes('/') ? path.slice(0, path.lastIndexOf('/')) : '';
		if (dir) await this.ensureFolder(dir);
		const file = await this.app.vault.createBinary(path, toBuffer(m.data));
		return `!${this.app.fileManager.generateMarkdownLink(file, notePath, undefined, m.alt || undefined)}`;
	}

	private async ensureFolder(path: string) {
		let current = '';
		for (const part of normalizePath(path).split('/')) {
			current = current ? `${current}/${part}` : part;
			const existing = this.app.vault.getAbstractFileByPath(current);
			if (!existing) await this.app.vault.createFolder(current);
			else if (!(existing instanceof TFolder)) throw new Error(`“${current}” is a file, so it can't be used as a folder.`);
		}
	}

	async loadSettings() {
		const raw = ((await this.loadData()) ?? {}) as Partial<Settings>;
		this.settings = { ...DEFAULTS, ...raw, license: { ...EMPTY_LICENSE, ...(raw.license ?? {}) } };
		this.keyStore = selectKeyStore(this.app);
		this.settings.license.key = this.keyStore.load(this.settings.license.key);
	}

	async saveSettings() {
		await this.saveData({ ...this.settings, license: { ...this.settings.license, key: this.keyStore.keyForDataJson(this.settings.license.key) } });
	}
}

/** One settings row. The same rows feed getSettingDefinitions() (Obsidian 1.13+) and display() (older). */
interface Row { name: string; desc?: string; visible?: () => boolean; build?: (st: Setting) => unknown }
interface Section { heading?: string; rows: Row[] }

class ImportwiseSettingTab extends PluginSettingTab {
	private buyGate: BuyGate | null = null;
	private consent: ConsentState | null = null;
	/** Shown after Buy opens checkout. Forgotten when the settings tab closes. Not saved. */
	private showPaidGuidance = false;
	private keyDraft = '';
	/** Set when settings are opened onto Pro; cleared once the section is in view or the tab hides. */
	private pendingScrollToPro = false;
	private scrollTimer = 0;
	constructor(app: App, private plugin: ImportwisePlugin) { super(app, plugin); }

	/** Command or notice link: scroll to Pro after the tab is drawn, and again when the region check finishes. */
	scheduleScrollToPro(): void {
		this.pendingScrollToPro = true;
		window.clearTimeout(this.scrollTimer);
		const tick = (n: number) => {
			if (!this.pendingScrollToPro) return;
			const root = this.containerEl as { querySelector?: unknown } | undefined;
			if (!root || typeof root.querySelector !== 'function') {
				this.pendingScrollToPro = false;
				return;
			}
			this.scrollToProSection();
			if (this.pendingScrollToPro && n < 25) this.scrollTimer = window.setTimeout(() => tick(n + 1), 50);
		};
		if (typeof window.requestAnimationFrame === 'function') window.requestAnimationFrame(() => tick(0));
		else tick(0);
	}

	scrollToProSection(): boolean {
		const ok = scrollProSectionIntoView(this.containerEl);
		if (proConsentIsShown(this.containerEl)) this.pendingScrollToPro = false;
		else if (!CHECKOUT_READY || this.plugin.isPro()) this.pendingScrollToPro = false;
		else if (this.buyGate && this.buyGate.current !== 'unknown') this.pendingScrollToPro = false;
		return ok;
	}

	hide(): void {
		this.pendingScrollToPro = false;
		window.clearTimeout(this.scrollTimer);
		this.buyGate = null;
		this.consent = null;
		this.showPaidGuidance = false;
	}

	private renderPaidGuidance(infoEl: HTMLElement): void {
		infoEl.querySelectorAll('.iw-paid-hint').forEach((el) => el.remove());
		if (!this.showPaidGuidance) return;
		infoEl.createDiv({ cls: 'iw-paid-hint', text: PAID_HINT });
	}

	private refresh(): void {
		if (requireApiVersion('1.13.0')) this.update();
		else this.renderLegacy();
	}

	private proRows(): Row[] {
		const lic = this.plugin.license;
		const pro = lic.isPro();
		const s = this.plugin.settings;
		const save = () => this.plugin.saveSettings();
		const rows: Row[] = [];
		const status = pro ? `Pro is active. Works offline for ${lic.graceDaysLeft()} more day${lic.graceDaysLeft() === 1 ? '' : 's'}.`
			: lic.state.status === 'invalid' ? 'Pro is locked: this key isn\'t active.' : 'You\'re on the free version. Importing one document at a time is free.';
		rows.push({ name: 'Status', desc: lic.state.message ? `${status} ${lic.state.message}` : status,
			// No region request at all while checkout is not ready.
			build: (st) => {
				st.setClass('iw-pro-section');
				if (!CHECKOUT_READY || pro) return;
				const gate = this.buyGate ?? (this.buyGate = new BuyGate(obsidianHttpGetJson));
				void gate.ensure(() => {
					this.refresh();
					if (!this.pendingScrollToPro) return;
					if (typeof window.requestAnimationFrame === 'function') window.requestAnimationFrame(() => { if (this.pendingScrollToPro) this.scrollToProSection(); });
					else this.scrollToProSection();
				});
			} });
		rows.push(
			{ name: 'Keep comments', desc: 'Word comments become CriticMarkup comments next to the text they belong to.', visible: () => pro,
				build: (st) => st.addToggle((t) => t.setValue(s.keepComments).onChange(async (v) => { s.keepComments = v; await save(); })) },
			{ name: 'Keep tracked changes', desc: 'Insertions and deletions become CriticMarkup suggestions. Off: the current text is imported.', visible: () => pro,
				build: (st) => st.addToggle((t) => t.setValue(s.keepRevisions).onChange(async (v) => { s.keepRevisions = v; await save(); })) },
			{ name: 'Equations as LaTeX', desc: 'Word equations become $…$ and $$…$$ math. Off: plain text.', visible: () => pro,
				build: (st) => st.addToggle((t) => t.setValue(s.equationsAsLatex).onChange(async (v) => { s.equationsAsLatex = v; await save(); })) },
			{ name: 'Note name template', desc: 'Used for Pro imports. {{name}} is the file name, {{title}} the Word title, {{author}} the author, {{date}} the day you import. Example: {{date}} {{title}}.', visible: () => pro,
				build: (st) => st.addText((t) => t.setPlaceholder('{{name}}').setValue(s.nameTemplate).onChange(async (v) => { s.nameTemplate = v.trim() || '{{name}}'; await save(); })) },
		);

		const gateState = () => this.buyGate?.current ?? 'unknown';
		if (!pro) {
			rows.push({
				name: 'Free vs Pro',
				build: (st) => {
					renderComparisonTable(st.infoEl, {
						proTitle: 'Importwise Pro (US$12 once)',
						freeItems: [
							'Single .docx import (headings, lists, tables, images, footnotes, links)',
							'Drag & drop .docx onto a note',
							'Word document properties as YAML',
							'Desktop & mobile, offline',
						],
						proItems: [
							'Batch import multiple files or a whole folder',
							'Keep Word comments as CriticMarkup',
							'Keep tracked changes (insertions & deletions)',
							'Word equations as LaTeX ($…$ / $…$) & note-name templates',
						],
					});
				},
			});
		}
		const buyRows: Row[] = [
			{ name: 'Importwise Pro', desc: 'Adds batch import, comments, tracked changes, equations as LaTeX and a note-name template. US$12 once. Not on sale yet.', visible: () => !pro && !CHECKOUT_READY },
			{ name: 'Checking region…', visible: () => CHECKOUT_READY && !pro && gateState() === 'unknown' },
			{ name: 'Importwise Pro', desc: 'Couldn\'t check your region. Reopen settings later to try again.', visible: () => CHECKOUT_READY && !pro && gateState() === 'error' },
			{ name: 'Get Importwise Pro', desc: GET_PRO_DESC,
				visible: () => CHECKOUT_READY && !pro && gateState() === 'show',
				build: (st) => {
					const openUrl = (u: string) => { window.open(u); };
					linkBundlePrice(st.descEl, openUrl);
					st.infoEl.querySelectorAll('.iw-consent-block').forEach((e) => e.remove());
					const consent = this.consent = new ConsentState();
					const { block } = buildConsentBlock(st.infoEl, consent, () => {
						const opened = openCheckoutIfConsented(consent, CHECKOUT_URL, (u) => {
							if (!CHECKOUT_READY) { new Notice('Importwise Pro is not on sale yet.'); return; }
							window.open(u);
						});
						if (opened) {
							this.showPaidGuidance = true;
							this.renderPaidGuidance(st.infoEl);
						}
						return opened;
					}, openUrl);
					const bundleRow = appendBundleButton(st.infoEl, openUrl);
					this.renderPaidGuidance(st.infoEl);
					return () => { block.remove(); bundleRow.remove(); };
				} },
		];
		const keyFirst = !!lic.state.key;
		if (!keyFirst) rows.push(...buyRows);
		rows.push({ name: 'This device', visible: () => !!lic.state.key, desc: `Device code ${this.plugin.deviceCode}. In the Polar customer portal this device is listed as "${this.plugin.deviceLabel}".` });
		this.keyDraft = lic.state.key;
		rows.push({ name: 'License key',
			desc: (this.plugin.keyStore.kind === 'keychain' ? 'Kept in Obsidian Keychain, not in your vault. '
				: 'Your Obsidian version has no Keychain, so the key is kept in plain text in this plugin\'s data.json. Update Obsidian to 1.11.4 or later to keep it in Keychain. ')
				+ 'Sent only to Polar (api.polar.sh) when you press Activate, then at most once a day.',
			build: (st) => st
				.addText((t) => { t.inputEl.type = 'password'; t.setPlaceholder('License key').setValue(this.keyDraft).onChange((v) => { this.keyDraft = v.trim(); }); })
				.addButton((b) => b.setButtonText('Activate').setCta().onClick(async () => {
					if (!this.keyDraft) { new Notice('Paste your license key first.'); return; }
					b.setDisabled(true);
					try {
						await lic.activate(this.keyDraft, this.plugin.deviceLabel);
						if (lic.isPro()) new Notice('Importwise Pro activated! All Pro features are now unlocked.');
						else new Notice(`Couldn't activate license key: ${lic.state.message || 'Please check the key and try again.'}`, 8000);
					} finally {
						b.setDisabled(false);
						this.refresh();
					}
				}))
				.addButton((b) => b.setButtonText('Remove').onClick(async () => { await lic.clear(); new Notice('License key removed.'); this.refresh(); })) });
		if (pro || lic.state.status === 'invalid' || (lic.state.key && lic.state.message)) {
			rows.push({
				name: 'License status',
				build: (st) => {
					renderLicenseFeedback(st.infoEl, {
						isPro: pro,
						status: lic.state.status,
						message: lic.state.message ?? '',
						graceDaysLeft: lic.graceDaysLeft(),
						hasKey: !!lic.state.key,
					});
				},
			});
		}
		if (keyFirst) rows.push(...buyRows);
		return rows;
	}

	private sections(): Section[] {
		const s = this.plugin.settings;
		const save = () => this.plugin.saveSettings();
		const general: Row[] = [
			{ name: 'Import a Word document', desc: 'Choose a .docx file on this device or one already in your vault.',
				build: (st) => st.addButton((b) => b.setButtonText('Import…').onClick(() => this.plugin.openPicker())) },
			{ name: 'Folder for new notes', desc: 'Leave empty to use the vault root. Images are saved where your attachment setting says.',
				build: (st) => st.addText((t) => t.setPlaceholder('Vault root').setValue(s.folder).onChange(async (v) => { s.folder = v.trim(); await save(); })) },
			{ name: 'Add document properties', desc: 'Title, author, dates and keywords from Word, the source file name, and the day you imported, as note properties.',
				build: (st) => st.addToggle((t) => t.setValue(s.addProperties).onChange(async (v) => { s.addProperties = v; await save(); })) },
			{ name: 'Import Word files dropped onto a note', desc: 'Drop a .docx onto an open note to import it. Off: Obsidian copies the file into the vault. Dropping several documents uses batch import.',
				build: (st) => st.addToggle((t) => t.setValue(s.dropToImport).onChange(async (v) => { s.dropToImport = v; await save(); })) },
			{ name: 'Title style becomes a heading', desc: 'Text in Word\'s Title style becomes a level 1 heading. Off: bold text.',
				build: (st) => st.addToggle((t) => t.setValue(s.titleAsHeading).onChange(async (v) => { s.titleAsHeading = v; await save(); })) },
			{ name: 'Keep underline', desc: 'Underlined text is wrapped in <u>…</u>, which Obsidian shows as underline.',
				build: (st) => st.addToggle((t) => t.setValue(s.underline).onChange(async (v) => { s.underline = v; await save(); })) },
			{ name: 'Open the note after import',
				build: (st) => st.addToggle((t) => t.setValue(s.openAfter).onChange(async (v) => { s.openAfter = v; await save(); })) },
		];
		const more: Row[] = MORE_PLUGINS.map((p) => ({
			name: p.name, desc: p.desc,
			build: (st: Setting) => st.addButton((b) => b.setButtonText('View').onClick(() => { window.open(`obsidian://show-plugin?id=${p.id}`); })),
		}));

		return [{ rows: general }, { heading: 'Pro', rows: this.proRows() }, { heading: 'More from FormChime', rows: more }];
	}

	private static fill(st: Setting, r: Row): void | (() => void) {
		st.setName(r.name);
		if (r.desc) st.setDesc(r.desc);
		const cleanup = r.build?.(st);
		return typeof cleanup === 'function' ? cleanup as () => void : undefined;
	}

	/** Obsidian 1.13+: declarative settings, also indexed by the settings search. */
	getSettingDefinitions(): SettingDefinitionItem[] {
		return this.sections().map((sec): SettingDefinitionGroup => ({
			type: 'group',
			heading: sec.heading,
			items: sec.rows.map((r) => ({ name: r.name, desc: r.desc, visible: r.visible, render: (st: Setting) => ImportwiseSettingTab.fill(st, r) })),
		}));
	}

	/** Obsidian 1.5.7–1.12 only. 1.13+ renders getSettingDefinitions() and never calls this. */
	display(): void { this.renderLegacy(); }

	private renderLegacy(): void {
		const { containerEl: el } = this;
		el.empty();
		el.addClass('importwise-settings');
		for (const sec of this.sections()) {
			if (sec.heading) {
				const heading = new Setting(el).setName(sec.heading).setHeading();
				if (sec.heading === 'Pro') heading.setClass('iw-pro-section');
			}
			for (const r of sec.rows) if (!r.visible || r.visible()) ImportwiseSettingTab.fill(new Setting(el), r);
		}
	}
}
