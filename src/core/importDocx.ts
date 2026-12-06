import { openDocx, CoreProps } from './package';
import { convertDocx, ConvertOptions, ConvertResult } from './convert';
import { XmlParser } from './xml';
import { DocxOpenError } from './zip';

export interface ProFeatures { comments: boolean; revisions: boolean; equations: boolean }

export interface ImportedDoc { result: ConvertResult; core: CoreProps }

/** Bytes of a .docx -> Markdown. Throws DocxOpenError with a message meant for the user. */
export function importDocx(bytes: Uint8Array, xml: XmlParser, opts: Partial<ConvertOptions>): ImportedDoc {
	if (!bytes.length) throw new DocxOpenError('This file is empty.');
	const pkg = openDocx(bytes, xml);
	return { result: convertDocx(pkg, opts), core: pkg.core };
}

/** Pro options are only switched on when Pro is active and the user left the feature on. */
export function proOptions(isPro: boolean, wanted: ProFeatures): ProFeatures {
	return { comments: isPro && wanted.comments, revisions: isPro && wanted.revisions, equations: isPro && wanted.equations };
}

export const isDocxName = (name: string) => /\.docx$/i.test(name);
