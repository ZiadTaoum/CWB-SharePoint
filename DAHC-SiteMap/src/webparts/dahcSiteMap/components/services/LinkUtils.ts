export function isExternalLink(rawFlag: any, candidateLinks: (string | undefined | null)[], siteUrl?: string): boolean {
    const rawTrue = rawFlag === true || rawFlag === 'true' || rawFlag === 'True' || rawFlag === 'TRUE' || rawFlag === 1 || rawFlag === '1';
    if (rawTrue) return true;
    if (typeof window === 'undefined') return !!rawTrue;

    for (const lnRaw of (candidateLinks || [])) {
        if (!lnRaw) continue;
        const trimmed = lnRaw.trim();
        const lower = trimmed.toLowerCase();

        // Explicit non-http schemes or anchors → internal
        if (
            lower.indexOf('javascript:') === 0 ||
            lower.indexOf('mailto:') === 0 ||
            lower.indexOf('tel:') === 0 ||
            lower.indexOf('#') === 0
        ) {
            continue;
        }

        try {
            const base = siteUrl || window.location.href;
            // Use indexOf instead of startsWith for compatibility
            const toParse = trimmed.indexOf('//') === 0 ? (window.location.protocol + trimmed) : trimmed;
            const parsed = new URL(toParse, base);
            if ((parsed.protocol === 'http:' || parsed.protocol === 'https:') && parsed.hostname && parsed.hostname !== window.location.hostname) {
                return true;
            }
        } catch (e) {
            // parse error -> treat as internal
        }
    }

    return false;
}