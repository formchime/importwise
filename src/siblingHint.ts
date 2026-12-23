/**
 * One static line under a free Pro prompt: other FormChime importers.
 * Links open Obsidian's plugin pages. Nothing is fetched or tracked.
 */
export const SIBLING_HINT_CLASS = 'importwise-sibling-hint';
export const BINDERWISE_ID = 'binderwise';
export const SHEETWISE_ID = 'sheetwise';
export const BINDERWISE_URL = `obsidian://show-plugin?id=${BINDERWISE_ID}`;
export const SHEETWISE_URL = `obsidian://show-plugin?id=${SHEETWISE_ID}`;
export const PASSAGEWISE_ID = 'passagewise';
export const PASSAGEWISE_URL = `obsidian://show-plugin?id=${PASSAGEWISE_ID}`;
export const SIBLING_HINT_TEXT = 'Moving other files? Binderwise imports Scrivener projects, Sheetwise imports Excel/CSV, Passagewise imports ebook highlights.';

interface HintParent {
	createEl(tag: 'p', o?: { cls?: string; text?: string }): HintLine;
}

interface HintLine {
	appendText(text: string): void;
	createEl(tag: 'a', o?: { text?: string; attr?: Record<string, string> }): unknown;
}

/** Appends the one-line Binderwise / Sheetwise / Passagewise hint. Call only for free users, under a Pro prompt. */
export function renderSiblingHint<T extends HintParent>(parent: T): T {
	const line = parent.createEl('p', { cls: SIBLING_HINT_CLASS });
	line.appendText('Moving other files? ');
	line.createEl('a', { text: 'Binderwise', attr: { href: BINDERWISE_URL } });
	line.appendText(' imports Scrivener projects, ');
	line.createEl('a', { text: 'Sheetwise', attr: { href: SHEETWISE_URL } });
	line.appendText(' imports Excel/CSV, ');
	line.createEl('a', { text: 'Passagewise', attr: { href: PASSAGEWISE_URL } });
	line.appendText(' imports ebook highlights.');
	return parent;
}
