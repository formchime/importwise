/**
 * 0.1.5: one Pro line in the import notice, when a free import left out
 * comments, tracked changes or equations.
 * At most once per Obsidian session, never when Pro is on or checkout is closed,
 * and never again after "Don't show again" (stored as importOfferDismissed in data.json).
 * Nothing is sent anywhere.
 */
import { proKeepsList } from './core/note';

export const IMPORT_OFFER_SESSION_KEY = 'import-offer';
export const SEE_PRO_LABEL = 'See Importwise Pro';
export const DONT_SHOW_AGAIN_LABEL = "Don't show again";

export interface ImportOfferInput {
	isPro: boolean;
	checkoutReady: boolean;
	dismissed: boolean;
	/** Already shown this session. */
	shownThisSession: boolean;
	/** Count phrases from summarize().proHints. Empty when there is nothing Pro would keep. */
	proHints: readonly string[];
}

/** The sentence to show, or null. */
export function importOfferText(i: ImportOfferInput): string | null {
	if (i.isPro || !i.checkoutReady || i.dismissed || i.shownThisSession || i.proHints.length === 0) return null;
	return `This document had ${proKeepsList(i.proHints)} that Importwise Pro (US$12 once) keeps.`;
}

interface OfferParent {
	createDiv(o?: { cls?: string; text?: string }): OfferParent;
	createEl(tag: 'button', o?: { cls?: string; text?: string; attr?: Record<string, string> }): OfferParent;
	addEventListener(type: 'click', l: () => void): void;
}

/** Appends the line and its two buttons to the import notice fragment. Styling lives in styles.css. */
export function renderImportOffer<T extends OfferParent>(parent: T, text: string, actions: { open: () => void; dismiss: () => void }): T {
	const box = parent.createDiv({ cls: 'importwise-notice-pro' }) as T;
	box.createDiv({ cls: 'importwise-notice-text', text });
	const row = box.createDiv({ cls: 'importwise-notice-actions' }) as T;
	row.createEl('button', { cls: 'mod-cta', text: SEE_PRO_LABEL, attr: { type: 'button' } }).addEventListener('click', actions.open);
	row.createEl('button', { text: DONT_SHOW_AGAIN_LABEL, attr: { type: 'button' } }).addEventListener('click', actions.dismiss);
	return box;
}
