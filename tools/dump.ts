import { readFileSync } from 'fs';
import { DOMParser } from '@xmldom/xmldom';
import { openDocx } from '../src/core/package';
import { convertDocx } from '../src/core/convert';
const xml = { parse: (s: string) => new DOMParser().parseFromString(s, 'application/xml') as unknown as Document };
const pro = process.argv[3] === 'pro';
const r = convertDocx(openDocx(new Uint8Array(readFileSync(process.argv[2])), xml), { keepComments: pro, keepRevisions: pro, equationsAsLatex: pro });
console.log(JSON.stringify(r.body)); console.log(r.body); console.log(r.stats, r.media.map((m) => m.name));
