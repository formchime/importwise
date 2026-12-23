// Import-notice Pro line (0.1.5): when it shows, its text, and its two buttons. No Obsidian, no network.
import { DONT_SHOW_AGAIN_LABEL, IMPORT_OFFER_SESSION_KEY, ImportOfferInput, SEE_PRO_LABEL, importOfferText, renderImportOffer } from '../src/importOffer';
import { BINDERWISE_URL, PASSAGEWISE_URL, SHEETWISE_URL, SIBLING_HINT_TEXT, renderSiblingHint } from '../src/siblingHint';

let fails = 0;
const ok = (c: boolean, name: string) => { console.log(`${c ? 'PASS' : 'FAIL'} ${name}`); if (!c) fails++; };

const hints = ['2 comments', '1 equation'];
const base: ImportOfferInput = { isPro: false, checkoutReady: true, dismissed: false, shownThisSession: false, proHints: hints };

ok(importOfferText(base) === 'This document had 2 comments and 1 equation that Importwise Pro (US$12 once) keeps.', 'pro hints: exact sentence');
ok(importOfferText({ ...base, proHints: ['1 equation'] }) === 'This document had 1 equation that Importwise Pro (US$12 once) keeps.', 'one hint');
ok(importOfferText({ ...base, proHints: ['1 comment', '2 tracked changes', '1 equation'] }) === 'This document had 1 comment, 2 tracked changes and 1 equation that Importwise Pro (US$12 once) keeps.', 'three hints use proKeepsList');
ok(importOfferText({ ...base, proHints: [] }) === null, 'no pro hints: no offer');
ok(importOfferText({ ...base, isPro: true }) === null, 'Pro: never');
ok(importOfferText({ ...base, checkoutReady: false }) === null, 'checkout closed: never');
ok(importOfferText({ ...base, dismissed: true }) === null, "Don't show again: never");
ok(importOfferText({ ...base, shownThisSession: true }) === null, 'once per session');
ok(IMPORT_OFFER_SESSION_KEY === 'import-offer', 'session key');
ok(SEE_PRO_LABEL === 'See Importwise Pro' && DONT_SHOW_AGAIN_LABEL === "Don't show again", 'button labels');

class El {
	children: El[] = []; cls = ''; text = ''; attrs: Record<string, string> = {}; tag = 'div';
	private l: Array<() => void> = [];
	createDiv(o?: { cls?: string; text?: string }): El { return this.createEl('div', o); }
	createEl(tag: string, o?: { cls?: string; text?: string; attr?: Record<string, string> }): El {
		const n = new El(); n.tag = tag; n.cls = o?.cls ?? ''; n.text = o?.text ?? ''; n.attrs = { ...(o?.attr ?? {}) }; this.children.push(n); return n;
	}
	appendText(t: string): void { this.text += t; }
	addEventListener(_t: 'click', fn: () => void): void { this.l.push(fn); }
	click(): void { for (const f of this.l) f(); }
}
const root = new El();
let opened = 0, dismissed = 0;
const box = renderImportOffer(root, 'X', { open: () => { opened++; }, dismiss: () => { dismissed++; } });
const all = (n: El): El[] => [n, ...n.children.flatMap(all)];
const buttons = all(box).filter((n) => n.tag === 'button');
ok(box.cls === 'importwise-notice-pro' && box.children[0]?.text === 'X' && box.children[0]?.cls === 'importwise-notice-text', 'line text rendered');
ok(buttons.length === 2 && buttons[0]?.text === SEE_PRO_LABEL && buttons[1]?.text === DONT_SHOW_AGAIN_LABEL, 'two buttons with labels');
ok(buttons[0]?.cls === 'mod-cta' && buttons[1]?.cls === '', 'See Pro is the call to action');
ok(buttons.every((b) => b.attrs.type === 'button' && !('style' in b.attrs)), 'type=button, no inline style');
buttons[0]?.click(); buttons[1]?.click();
ok(opened === 1 && dismissed === 1, 'buttons call open and dismiss');

const hintRoot = new El();
renderSiblingHint(hintRoot);
const hint = hintRoot.children[0];
const hintLinks = hint?.children.filter((n) => n.tag === 'a') ?? [];
ok(hintRoot.children.length === 1 && hint?.cls === 'importwise-sibling-hint' && hint.tag === 'p', 'one sibling hint line');
ok(hintLinks.length === 3 && hintLinks[0]?.text === 'Binderwise' && hintLinks[0]?.attrs.href === BINDERWISE_URL, 'Binderwise plugin link');
ok(hintLinks[1]?.text === 'Sheetwise' && hintLinks[1]?.attrs.href === SHEETWISE_URL, 'Sheetwise plugin link');
ok(hintLinks[2]?.text === 'Passagewise' && hintLinks[2]?.attrs.href === PASSAGEWISE_URL, 'Passagewise plugin link');
ok((hint?.text ?? '') === 'Moving other files?  imports Scrivener projects,  imports Excel/CSV,  imports ebook highlights.', 'plain-text sibling sentence around the three links');
ok(SIBLING_HINT_TEXT === 'Moving other files? Binderwise imports Scrivener projects, Sheetwise imports Excel/CSV, Passagewise imports ebook highlights.', 'specified sibling sentence');

if (fails) { console.log(`${fails} failed`); process.exit(1); }
console.log('importOffer: all passed');
