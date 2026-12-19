/**
 * Buttons on the post-import notice: jump to the note that was just written.
 * Kept apart from the Pro offer so a free import can show both.
 */
import { OPEN_FIRST_NOTE_LABEL, OPEN_NOTE_LABEL } from './core/workflow';

interface NoticeParent {
	createEl(tag: 'button', o?: { cls?: string; text?: string; attr?: Record<string, string> }): NoticeParent;
	addEventListener(type: 'click', l: () => void): void;
}

function addOpenButton(parent: NoticeParent, label: string, open: () => void): void {
	parent.createEl('button', { cls: 'importwise-open-note', text: label, attr: { type: 'button' } }).addEventListener('click', open);
}

/** Open note, after a single-file import. */
export function renderOpenNote<T extends NoticeParent>(parent: T, open: () => void): T {
	addOpenButton(parent, OPEN_NOTE_LABEL, open);
	return parent;
}

/** Open first note, after a batch import that wrote at least one file. */
export function renderOpenFirstNote<T extends NoticeParent>(parent: T, open: () => void): T {
	addOpenButton(parent, OPEN_FIRST_NOTE_LABEL, open);
	return parent;
}

export { OPEN_FIRST_NOTE_LABEL, OPEN_NOTE_LABEL };
