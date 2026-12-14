export function isExternalLink(rawFlag: any, candidateLinks: (string | undefined | null)[], siteUrl?: string): boolean {
    const rawTrue = rawFlag === true || rawFlag === 'true' || rawFlag === 'True' || rawFlag === 'TRUE' || rawFlag === 1 || rawFlag === '1';
    if (rawTrue) return true;
    if (typeof window === 'undefined') return !!rawTrue;

    for (const lnRaw of (candidateLinks || [])) {
        if (!lnRaw) continue;
        const trimmed = lnRaw.trim();
        const lower = trimmed.toLowerCase();

        // Explicit non-http schemes or anchors → internal
        if (lower.startsWith('javascript:') || lower.startsWith('mailto:') || lower.startsWith('tel:') || lower.startsWith('#')) {
            continue;
        }

        try {
            const base = siteUrl || window.location.href;
            const toParse = trimmed.startsWith('//') ? (window.location.protocol + trimmed) : trimmed;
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

export function normalizeUrlSlashes(rawUrl: string): string {
    const trimmed = (rawUrl || '').trim();
    if (!trimmed) return '';

    const normalizedSeparators = trimmed.replace(/\\/g, '/');

    const protocolIndex = normalizedSeparators.indexOf('://');
    if (protocolIndex > -1) {
        const scheme = normalizedSeparators.slice(0, protocolIndex);
        const rest = normalizedSeparators.slice(protocolIndex + 3);
        return `${scheme}://${rest.replace(/\/{2,}/g, '/')}`;
    }

    if (normalizedSeparators.startsWith('//')) {
        return `//${normalizedSeparators.slice(2).replace(/\/{2,}/g, '/')}`;
    }

    return normalizedSeparators.replace(/\/{2,}/g, '/');
    
}

