import { attr, child, kids, local, textOf } from './xml';

/**
 * Office Math (OMML) -> LaTeX for the common structures: fractions, scripts, radicals, delimiters,
 * n-ary operators (sums, integrals), functions, accents, bars, boxes, matrices and equation arrays.
 * Anything unknown falls back to its text. Pure, no `obsidian` import.
 */
const SYMBOLS: Record<string, string> = {
	'α': '\\alpha', 'β': '\\beta', 'γ': '\\gamma', 'δ': '\\delta', 'ε': '\\varepsilon', 'ϵ': '\\epsilon', 'ζ': '\\zeta', 'η': '\\eta',
	'θ': '\\theta', 'ϑ': '\\vartheta', 'ι': '\\iota', 'κ': '\\kappa', 'λ': '\\lambda', 'μ': '\\mu', 'ν': '\\nu', 'ξ': '\\xi', 'π': '\\pi',
	'ρ': '\\rho', 'σ': '\\sigma', 'τ': '\\tau', 'υ': '\\upsilon', 'φ': '\\varphi', 'ϕ': '\\phi', 'χ': '\\chi', 'ψ': '\\psi', 'ω': '\\omega',
	'Γ': '\\Gamma', 'Δ': '\\Delta', 'Θ': '\\Theta', 'Λ': '\\Lambda', 'Ξ': '\\Xi', 'Π': '\\Pi', 'Σ': '\\Sigma', 'Υ': '\\Upsilon',
	'Φ': '\\Phi', 'Ψ': '\\Psi', 'Ω': '\\Omega', '∞': '\\infty', '±': '\\pm', '∓': '\\mp', '×': '\\times', '÷': '\\div', '·': '\\cdot',
	'⋅': '\\cdot', '≤': '\\le', '≥': '\\ge', '≠': '\\ne', '≈': '\\approx', '≡': '\\equiv', '∝': '\\propto', '∈': '\\in', '∉': '\\notin',
	'⊂': '\\subset', '⊆': '\\subseteq', '⊃': '\\supset', '⊇': '\\supseteq', '∪': '\\cup', '∩': '\\cap', '∅': '\\emptyset', '∀': '\\forall',
	'∃': '\\exists', '¬': '\\neg', '∧': '\\wedge', '∨': '\\vee', '→': '\\to', '←': '\\leftarrow', '⇒': '\\Rightarrow', '⇔': '\\Leftrightarrow',
	'↔': '\\leftrightarrow', '∂': '\\partial', '∇': '\\nabla', '…': '\\ldots', '⋯': '\\cdots', '°': '^{\\circ}', '′': "'", '″': "''",
	'ℝ': '\\mathbb{R}', 'ℕ': '\\mathbb{N}', 'ℤ': '\\mathbb{Z}', 'ℚ': '\\mathbb{Q}', 'ℂ': '\\mathbb{C}', '−': '-', '∗': '\\ast', '∘': '\\circ',
	'⟨': '\\langle', '⟩': '\\rangle', '‖': '\\|', '∠': '\\angle', '⊥': '\\perp', '∥': '\\parallel', '≅': '\\cong', '∼': '\\sim',
};
const NARY: Record<string, string> = { '∑': '\\sum', '∏': '\\prod', '∐': '\\coprod', '∫': '\\int', '∬': '\\iint', '∭': '\\iiint', '∮': '\\oint', '⋃': '\\bigcup', '⋂': '\\bigcap' };
const ACCENT: Record<string, string> = { '̂': '\\hat', '̃': '\\tilde', '̄': '\\bar', '̇': '\\dot', '̈': '\\ddot', '⃗': '\\vec', '̌': '\\check', '́': '\\acute', '̀': '\\grave', '̆': '\\breve' };
const FUNCS = new Set(['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'log', 'ln', 'lg', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det', 'deg', 'dim', 'gcd', 'ker', 'arg', 'Pr']);
const LATEX_SPECIAL = /[#%&{}_^~\\$]/g;

function esc(text: string): string {
	let out = '';
	for (const ch of text) {
		if (SYMBOLS[ch]) { const s = SYMBOLS[ch]; out += /^\\[a-zA-Z]+$/.test(s) ? `${s} ` : s; }
		else if (ch === '{' || ch === '}' || ch === '#' || ch === '%' || ch === '&' || ch === '_' || ch === '$') out += `\\${ch}`;
		else if (ch === '\\') out += '\\backslash ';
		else if (ch === '^') out += '\\hat{}';
		else if (ch === '~') out += '\\sim ';
		else out += ch;
	}
	return out;
}

const prop = (el: Element, pr: string, name: string): string | null => attr(child(child(el, pr), name), 'val');
const group = (s: string) => (s.length === 1 || /^\\[a-zA-Z]+$/.test(s) ? s : `{${s}}`);

function delim(ch: string | null, fallback: string, side: 'l' | 'r'): string {
	const c = ch === null ? fallback : ch;
	if (c === '') return '.';
	const map: Record<string, string> = { '{': '\\{', '}': '\\}', '⟨': '\\langle', '⟩': '\\rangle', '|': '|', '‖': '\\|', '⌈': '\\lceil', '⌉': '\\rceil', '⌊': '\\lfloor', '⌋': '\\rfloor', '[': '[', ']': ']', '(': '(', ')': ')' };
	void side;
	return map[c] ?? c;
}

function runText(r: Element): string {
	let t = '';
	for (const k of kids(r)) if (local(k) === 't') t += textOf(k);
	const nor = child(child(r, 'rPr'), 'nor');
	if (nor || (t.length > 1 && /^[A-Za-z]+$/.test(t) && !FUNCS.has(t))) {
		// multi-letter words inside math are usually text ("rate", "if")
		if (!FUNCS.has(t) && /[A-Za-z]{2,}/.test(t) && !/[=+\-*/]/.test(t)) return `\\text{${t.replace(LATEX_SPECIAL, (m) => `\\${m}`)}}`;
	}
	if (FUNCS.has(t)) return `\\${t}`;
	return esc(t);
}

export function ommlToLatex(el: Element): string {
	// Commands keep a trailing space so "\pi r" never becomes "\pir"; drop it where it isn't needed.
	return seq(el).replace(/\s{2,}/g, ' ').replace(/(\\[a-zA-Z]+) (?=[^a-zA-Z]|$)/g, '$1').trim();
}

function seq(el: Element | null): string {
	if (!el) return '';
	let out = '';
	for (const k of kids(el)) out += node(k);
	return out;
}

function node(el: Element): string {
	switch (local(el)) {
		case 'r': return runText(el);
		case 'f': {
			const t = prop(el, 'fPr', 'type');
			const num = seq(child(el, 'num')); const den = seq(child(el, 'den'));
			if (t === 'lin') return `${group(num)}/${group(den)}`;
			if (t === 'noBar') return `\\genfrac{}{}{0pt}{}{${num}}{${den}}`;
			return `\\frac{${num}}{${den}}`;
		}
		case 'sSup': return `${group(seq(child(el, 'e')))}^${group(seq(child(el, 'sup')))}`;
		case 'sSub': return `${group(seq(child(el, 'e')))}_${group(seq(child(el, 'sub')))}`;
		case 'sSubSup': return `${group(seq(child(el, 'e')))}_${group(seq(child(el, 'sub')))}^${group(seq(child(el, 'sup')))}`;
		case 'sPre': return `{}_${group(seq(child(el, 'sub')))}^${group(seq(child(el, 'sup')))}${group(seq(child(el, 'e')))}`;
		case 'rad': {
			const deg = seq(child(el, 'deg'));
			const hide = prop(el, 'radPr', 'degHide');
			return deg && !(hide && /^(1|on|true)$/.test(hide)) ? `\\sqrt[${deg}]{${seq(child(el, 'e'))}}` : `\\sqrt{${seq(child(el, 'e'))}}`;
		}
		case 'd': {
			const pr = child(el, 'dPr');
			const beg = delim(attr(child(pr, 'begChr'), 'val'), '(', 'l');
			const end = delim(attr(child(pr, 'endChr'), 'val'), ')', 'r');
			const sep = attr(child(pr, 'sepChr'), 'val') ?? '|';
			const parts = kids(el).filter((k) => local(k) === 'e').map((e) => seq(e));
			return `\\left${beg}${parts.join(sep === '|' ? ' \\mid ' : esc(sep))}\\right${end}`;
		}
		case 'nary': {
			const pr = child(el, 'naryPr');
			const chr = attr(child(pr, 'chr'), 'val') ?? '∫';
			const op = NARY[chr] ?? esc(chr);
			const sub = seq(child(el, 'sub')); const sup = seq(child(el, 'sup'));
			return `${op}${sub ? `_${group(sub)}` : ''}${sup ? `^${group(sup)}` : ''} ${seq(child(el, 'e'))}`;
		}
		case 'func': {
			const name = seq(child(el, 'fName')).trim();
			const fn = /^\\[a-zA-Z]+$/.test(name) ? name : FUNCS.has(name) ? `\\${name}` : `\\operatorname{${name.replace(/\\text\{(.*)\}/, '$1')}}`;
			return `${fn}{${seq(child(el, 'e'))}}`;
		}
		case 'limLow': {
			const base = seq(child(el, 'e')).trim();
			return `${base}_${group(seq(child(el, 'lim')))}`;
		}
		case 'limUpp': return `${seq(child(el, 'e'))}^${group(seq(child(el, 'lim')))}`;
		case 'acc': {
			const chr = prop(el, 'accPr', 'chr') ?? '̂';
			return `${ACCENT[chr] ?? '\\hat'}{${seq(child(el, 'e'))}}`;
		}
		case 'bar': return (prop(el, 'barPr', 'pos') ?? 'top') === 'bot' ? `\\underline{${seq(child(el, 'e'))}}` : `\\overline{${seq(child(el, 'e'))}}`;
		case 'groupChr': {
			const chr = prop(el, 'groupChrPr', 'chr') ?? '⏟';
			const pos = prop(el, 'groupChrPr', 'pos') ?? 'bot';
			if (chr === '⏞' || pos === 'top') return `\\overbrace{${seq(child(el, 'e'))}}`;
			return `\\underbrace{${seq(child(el, 'e'))}}`;
		}
		case 'borderBox': return `\\boxed{${seq(child(el, 'e'))}}`;
		case 'box': case 'phant': return seq(child(el, 'e'));
		case 'm': {
			const rows = kids(el).filter((k) => local(k) === 'mr').map((mr) => kids(mr).filter((k) => local(k) === 'e').map((e) => seq(e)).join(' & '));
			return `\\begin{matrix}${rows.join(' \\\\ ')}\\end{matrix}`;
		}
		case 'eqArr': {
			const rows = kids(el).filter((k) => local(k) === 'e').map((e) => seq(e));
			return `\\begin{aligned}${rows.join(' \\\\ ')}\\end{aligned}`;
		}
		case 'oMath': return seq(el);
		case 'e': case 'num': case 'den': case 'sub': case 'sup': case 'lim': case 'fName': case 'deg': return seq(el);
		case 'ctrlPr': case 'rPr': case 'fPr': case 'dPr': case 'naryPr': case 'sSupPr': case 'sSubPr': case 'sSubSupPr': case 'radPr': case 'funcPr': case 'accPr': case 'barPr': case 'mPr': case 'eqArrPr': case 'limLowPr': case 'limUppPr': case 'groupChrPr': case 'borderBoxPr': case 'boxPr': case 'oMathParaPr': case 'sPrePr': case 'phantPr':
			return '';
		default: {
			// w:r inside math (normal text run) and anything unknown: keep its text
			if (local(el) === 't') return esc(textOf(el));
			return seq(el);
		}
	}
}

/** Plain-text fallback for the free version (what Word shows, without layout). */
/** Free fallback: the equation as readable text, with ^ and _ for scripts and / for fractions. */
export function ommlPlainText(el: Element): string {
	const wrap = (s: string) => (s.length > 1 ? `(${s})` : s);
	const walk = (e: Element | null): string => {
		if (!e) return '';
		let out = '';
		for (const k of kids(e)) {
			switch (local(k)) {
				case 't': out += textOf(k); break;
				case 'sSup': out += `${walk(child(k, 'e'))}^${wrap(walk(child(k, 'sup')))}`; break;
				case 'sSub': out += `${walk(child(k, 'e'))}_${wrap(walk(child(k, 'sub')))}`; break;
				case 'sSubSup': out += `${walk(child(k, 'e'))}_${wrap(walk(child(k, 'sub')))}^${wrap(walk(child(k, 'sup')))}`; break;
				case 'f': out += `${wrap(walk(child(k, 'num')))}/${wrap(walk(child(k, 'den')))}`; break;
				case 'rad': out += `√${wrap(walk(child(k, 'e')))}`; break;
				case 'rPr': case 'ctrlPr': case 'fPr': case 'sSupPr': case 'sSubPr': case 'radPr': break;
				default: out += walk(k);
			}
		}
		return out;
	};
	return walk(el);
}
