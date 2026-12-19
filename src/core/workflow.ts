/**
 * Import-workflow helpers: destination paths, drop filtering, folder walks,
 * filename templates and notice text. Pure, no Obsidian import.
 */
import { isDocxName } from './importDocx';
import { baseName, safeName, uniquePath } from './note';

/** Local calendar day as YYYY-MM-DD, used for the imported property and {{date}}. */
export function importedDay(now: Date): string {
	const y = now.getFullYear();
	const m = String(now.getMonth() + 1).padStart(2, '0');
	const d = String(now.getDate()).padStart(2, '0');
	return `${y}-${m}-${d}`;
}

export interface Destination {
	/** Path that writeNote will create. */
	path: string;
	/** Preferred path when that name is already taken; otherwise null. */
	taken: string | null;
}

/** Same unique-name rule writeNote uses, so the preview matches the file that is written. */
export function destinationFor(folder: string, name: string, exists: (p: string) => boolean): Destination {
	const safe = safeName(name);
	const preferred = uniquePath(folder, safe, () => false);
	const path = uniquePath(folder, safe, exists);
	return { path, taken: path === preferred ? null : preferred };
}

/** Sentence shown in the preview for where the note will land. */
export function destinationText(dest: Destination): string {
	if (!dest.taken) return `Will save as ${dest.path}.`;
	return `${dest.taken} already exists. The new note will be saved as ${dest.path}. Nothing is overwritten.`;
}

/** Notice after a successful write. Mentions the numbered name when the preferred one was taken. */
export function importedNoticeText(sourceName: string, dest: Destination, basename: string): string {
	if (!dest.taken) return `Imported “${sourceName}” as ${basename}.`;
	return `Imported “${sourceName}” as ${basename}. ${dest.taken} already existed, so nothing was overwritten.`;
}

export const OPEN_NOTE_LABEL = 'Open note';
export const OPEN_FIRST_NOTE_LABEL = 'Open first note';

/** True when every dropped file is a .docx and there is at least one. Mixed drops stay with Obsidian. */
export function shouldInterceptDrop(names: readonly string[]): boolean {
	return names.length > 0 && names.every((n) => isDocxName(n));
}

export interface NameVars { name: string; title: string; author: string; date: string }

/**
 * Fill {{name}}, {{title}}, {{author}} and {{date}}. Unknown placeholders are removed.
 * Empty results fall back to the document's file name. Free imports always use {{name}}.
 */
export function nameFromTemplate(template: string, vars: NameVars, isPro: boolean): string {
	const source = isPro ? template : '{{name}}';
	const filled = source.replace(/\{\{\s*(name|title|author|date)\s*\}\}/gi, (_m, key: string) => {
		const v = vars[key.toLowerCase() as keyof NameVars] ?? '';
		return v;
	}).replace(/\{\{[^}]+\}\}/g, ' ');
	return safeName(filled, safeName(vars.name));
}

export function nameVars(fileName: string, title: string, author: string, date: string): NameVars {
	const name = baseName(fileName);
	return { name, title: title.trim() || name, author: author.trim(), date };
}

/** Minimal tree used to collect .docx files from a vault folder. */
export interface FolderWalk {
	files: Array<{ path: string; extension: string }>;
	folders: FolderWalk[];
}

/** Paths of Word documents in this folder, optionally including subfolders. Sorted for a stable preview. */
export function collectDocxPaths(folder: FolderWalk, recursive: boolean): string[] {
	const out: string[] = [];
	const walk = (node: FolderWalk, rec: boolean) => {
		for (const f of node.files) if (f.extension.toLowerCase() === 'docx') out.push(f.path);
		if (rec) for (const child of node.folders) walk(child, true);
	};
	walk(folder, recursive);
	return out.sort((a, b) => a.localeCompare(b));
}

export function batchSummaryText(done: number, total: number, folder: string, failed: readonly string[]): string {
	const where = folder ? ` in ${folder}` : '';
	return `Imported ${done} of ${total} documents${where}.${failed.length ? `\nNot imported: ${failed.join('; ')}` : ''}`;
}

export const BATCH_FREE_LINE = 'Importing several documents at once is part of Importwise Pro. Importing one document at a time is free.';
export const IMPORT_FIRST_LABEL = 'Import the first document';
export const IMPORT_ALL_LABEL = 'Import all';
