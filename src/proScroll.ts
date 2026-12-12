/**
 * Scroll the open settings tab to the Pro section.
 * Same idea as the other FormChime plugins: prefer the consent block once it
 * is on screen, otherwise the Pro heading. No network and no new window.
 */

/** Command palette entry: hidden once Pro is on, or when this build cannot check out. */
export function upgradeCommandShown(isPro: boolean, checkoutReady: boolean): boolean {
	return !isPro && checkoutReady;
}

interface ElLike {
	hidden?: boolean;
	parentElement?: ElLike | null;
	style?: { display?: string };
	ownerDocument?: { defaultView?: { getComputedStyle?: (el: unknown) => { display: string; visibility: string } | null } | null } | null;
	querySelector?: (sel: string) => ElLike | null;
	closest?: (sel: string) => ElLike | null;
	scrollIntoView?: (opts?: ScrollIntoViewOptions) => void;
}

function asEl(root: unknown): ElLike | null {
	if (!root || typeof root !== 'object') return null;
	return root;
}

function isShown(el: ElLike | null | undefined): el is ElLike {
	let n: ElLike | null | undefined = el;
	while (n) {
		if (n.hidden) return false;
		if (n.style?.display === 'none') return false;
		const view = n.ownerDocument?.defaultView;
		const cs = view?.getComputedStyle?.(n);
		if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) return false;
		n = n.parentElement;
	}
	return !!el;
}

/** Prefer the visible consent block; otherwise the Pro heading or status row. */
export function findProScrollTarget(root: unknown): ElLike | null {
	const el = asEl(root);
	if (!el?.querySelector) return null;
	const consent = el.querySelector('.iw-consent-block');
	if (isShown(consent)) return consent;
	return el.querySelector('.iw-pro-section');
}

export function scrollProSectionIntoView(root: unknown): boolean {
	const target = findProScrollTarget(root);
	if (!target?.scrollIntoView) return false;
	target.scrollIntoView({ block: 'center', inline: 'nearest' });
	return true;
}

/** Whether the consent block is on screen, so retries can stop. */
export function proConsentIsShown(root: unknown): boolean {
	const el = asEl(root);
	return !!el?.querySelector && isShown(el.querySelector('.iw-consent-block'));
}
