// FooterMenuService.ts
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { isExternalLink } from './LinkUtils';
import { LoggerService } from './logService';

const LOG_SOURCE = 'FooterMenuService';
const FOOTER_MENU_LIST_TITLE = 'Footer Menu';

export interface IFooterMenuItem {
    Id: number;
    English_Title: string;
    Arabic_Title: string;
    English_Link: string;
    Arabic_Link: string;
    Order: number;      // Number column (unique)
    Show: boolean;      // Yes/No
    IsExternal: boolean;// Yes/No
}

export interface IFooterMenuConfig {
    spHttpClient: SPHttpClient;
    siteUrl: string; // pass the English site URL here
}

export class FooterMenuService {
    private spHttpClient: SPHttpClient;
    private siteUrl: string;

    constructor(config: IFooterMenuConfig) {
        this.spHttpClient = config.spHttpClient;
        this.siteUrl = (config.siteUrl || '').replace(/\/$/, ''); // trim trailing slash
    }

    /**
     * Fetch footer menu items (always live; no cache)
     */
    public async getFooterMenuItems(): Promise<IFooterMenuItem[]> {
        try {
            // Log.info(LOG_SOURCE, 'Fetching footer menu items');

            const orderField = 'Order0';

            // Server-side filter: be tolerant to multiple stored representations for Show (boolean, number, string)
            const serverFilter = `(Show eq true) or (Show eq 1) or (Show eq 'true') or (Show eq '1')`;
            const apiUrl =
                `${this.siteUrl}/_api/web/lists/getbytitle('${FOOTER_MENU_LIST_TITLE}')/items?` +
                `$select=Id,Title,Arabic_Title,Link,Arabic_Link,${orderField},Show,IsExternal&` +
                `$filter=${encodeURIComponent(serverFilter)}&` +
                `$orderby=${orderField} asc,Id asc`;

            // Log.info(LOG_SOURCE, `API URL: ${apiUrl}`);
            // console.log('[FooterMenuService] Server-side API URL used:', apiUrl);

            // console.log('[FooterMenuService] About to call API:', apiUrl);
            const response: SPHttpClientResponse = await this.spHttpClient.get(
                apiUrl,
                SPHttpClient.configurations.v1
            );

            // console.log('[FooterMenuService] Response received:', { ok: (response as any).ok, status: (response as any).status, statusText: (response as any).statusText });
            // Log.info(LOG_SOURCE, `Response status: ${(response as any).status}`);

            if (!response.ok) {
                // Try to capture response body for debugging if available
                // (left commented to avoid noisy logs in normal operation)
                /*
                try {
                    const respText = await (response as any).text();
                    // console.error('[FooterMenuService] Response not OK. Status:', (response as any).status, 'Body:', respText);
                } catch (e) { // ignore
                }
                */
                throw new Error(`Failed to fetch footer menu items: ${response.status} - ${response.statusText}`);
            }

            const data = await response.json();
            // console.log('[FooterMenuService] Raw JSON payload:', data);
            // Log.info(LOG_SOURCE, `Raw payload keys: ${Object.keys(data || {}).join(',')}`);

            const rawItems: any[] = data?.value ?? [];
            // console.log('[FooterMenuService] RAW ITEMS array length:', Array.isArray(rawItems) ? rawItems.length : 'NOT-ARRAY');
            // if (Array.isArray(rawItems) && rawItems.length > 0) {
            //     console.log('[FooterMenuService] RAW ITEMS sample (0..4):', rawItems.slice(0, 5));
            // } else {
            //     console.warn('[FooterMenuService] RAW ITEMS is empty or not an array. Full data object:', data);
            // }

            // Log all items regardless of Show value
            rawItems.forEach((item, idx) => {
                // Keep per-item raw log for debugging IsExternal values
                // console.log(`[FooterMenuService] RAW ITEM[${idx}] id=${item?.Id} Show=${item?.Show} Order0=${item?.Order0} IsExternal=${item?.IsExternal} English_Title=${item?.English_Title}`);
            });

            // Map items and perform robust client-side Show handling (accept true/'true'/1/'1')
            const mapped = rawItems.map(item => {
                const rawShow = item?.Show;
                const showFlag = rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE';
                const englishTitle = (item?.Title ?? item?.English_Title ?? '').trim();
                const englishLink = this.normalizeLinkValue(item?.Link ?? item?.English_Link);
                const arabicLink = this.normalizeLinkValue(item?.Arabic_Link);
                const candidateLinks = [englishLink, arabicLink].filter(Boolean);
                const isExternalFlag = isExternalLink(item?.IsExternal, candidateLinks, this.siteUrl);

                return {
                    Id: item.Id,
                    English_Title: englishTitle,
                    Arabic_Title: item.Arabic_Title || '',
                    English_Link: englishLink,
                    Arabic_Link: arabicLink,
                    Order: item[orderField] || item.Order || 999999,
                    Show: showFlag,
                    IsExternal: isExternalFlag
                } as IFooterMenuItem;
            });

            // console.log('[FooterMenuService] MAPPED ITEMS (before filtering):', mapped);

            // Filter by computed Show flag
            const items: IFooterMenuItem[] = mapped.filter(i => i.Show === true);

            // console.log('[FooterMenuService] FINAL ITEMS (after filtering):', items);

            items.sort((a, b) => {
                return a.Order - b.Order || a.Id - b.Id;
            });

            // Log.info(LOG_SOURCE, `Fetched ${items.length} footer menu items`);
            // Keep per-item info logs for IsExternal debugging
            items.forEach((it, i) => {
                Log.info(
                    LOG_SOURCE,
                    `#${i + 1}: Order=${it.Order}, Show=${it.Show}, IsExternal=${it.IsExternal}, EN="${it.English_Title}", AR="${it.Arabic_Title}"`
                );
            });

            return items;
        } catch (error) {
            await LoggerService.logError(error, "FooterMenu");

            Log.error(LOG_SOURCE, new Error(`Error fetching footer menu items: ${error}`));
            return [];
        }
    }

    /**
     * Return minimal UL for server-side rendering paths
     */
    public generateFooterMenuHtml(menuItems: IFooterMenuItem[]): string {
        const ulOpen = `<ul class="footer-links d-flex flex-wrap justify-content-center mb-0" data-dynamic="true">`;
        const ulClose = `</ul>`;

        if (!menuItems?.length) {
            return `${ulOpen}${ulClose}`;
        }

        const html = menuItems.map((item) => {
            const enUrl = this.sanitizeUrl(item.English_Link);
            const arUrl = this.sanitizeUrl(item.Arabic_Link);
            return `
                <li>
                    <a href="${enUrl}"
                         class="footer-link hide-ar"
                         title="${this.escapeHtml(item.English_Title)}" target="_blank" rel="noopener noreferrer">
                        ${this.escapeHtml(item.English_Title)}
                    </a>
                    <a href="${arUrl}"
                         class="footer-link hide-en"
                         title="${this.escapeHtml(item.Arabic_Title)}" target="_blank" rel="noopener noreferrer">
                        ${this.escapeHtml(item.Arabic_Title)}
                    </a>
                </li>`;
        }).join('');

        return `${ulOpen}${html}${ulClose}`;
    }


    public updateFooterMenuInDOM(menuItems: IFooterMenuItem[], rootElement?: HTMLElement): void {
        // Log.info(LOG_SOURCE, `updateFooterMenuInDOM called with ${menuItems?.length ?? 0} items`);
        // console.log('[FooterMenuService] updateFooterMenuInDOM items:', menuItems);

        const searchScope: ParentNode = rootElement || document;
        let list = searchScope.querySelector('.footer-links') as HTMLUListElement | null;

        if (!list) {
            // Create the container if it doesn't exist
            const canvasElement = rootElement
                ? (rootElement.closest('.SPCanvas') as HTMLElement | null) || document.querySelector('.SPCanvas')
                : document.querySelector('.SPCanvas');

            let container: Element | null = null;
            if (rootElement) {
                container = rootElement.querySelector('.footer-left') || rootElement.querySelector('footer') || rootElement;
            } else {
                const footerLeft = canvasElement
                    ? (canvasElement.querySelector('.footer-left') || canvasElement.querySelector('footer'))
                    : null;
                container = footerLeft || document.querySelector('.footer-left') || document.querySelector('footer');
            }

            // CRITICAL: Never append to document.body if .SPCanvas exists but footer isn't in it
            if (!container || (!rootElement && canvasElement && !canvasElement.contains(container))) {
                // console.warn('[FooterMenuService] Footer container not found in .SPCanvas, skipping injection');
                return;
            }

            // console.log('[FooterMenuService] No .footer-links found, appending to container:', container);
            list = document.createElement('ul');
            list.className = 'footer-links d-flex flex-wrap justify-content-center mb-0';
            list.setAttribute('data-dynamic', 'true');
            container.appendChild(list);
            // Log.info(LOG_SOURCE, 'Created .footer-links container');
        } else {
            // Verify existing list is inside .SPCanvas
            if (!rootElement) {
                const canvasElement = document.querySelector('.SPCanvas');
                if (canvasElement && !canvasElement.contains(list)) {
                    // console.warn('[FooterMenuService] .footer-links found but outside .SPCanvas, skipping injection');
                    return;
                }
            } else if (!rootElement.contains(list)) {
                // console.warn('[FooterMenuService] .footer-links found but outside .SPCanvas, skipping injection');
                return;
            }
        }

        // Clear any server/static markup immediately to avoid flashing static links
        list.innerHTML = '';

        if (!menuItems?.length) {
            // No fallback; leave it empty
            list.setAttribute('data-ready', '1');
            // Log.warn(LOG_SOURCE, 'No footer menu items to render (Show=false or list empty)');
            // console.warn('[FooterMenuService] No menuItems to render; leaving .footer-links empty.');
            return;
        }

        const html = menuItems.map((item) => {
            const enUrl = this.sanitizeUrl(item.English_Link);
            const arUrl = this.sanitizeUrl(item.Arabic_Link);
            if (item.IsExternal) {
                return `
                <li>
                    <a href="${enUrl}" data-external="1"
                         class="footer-link hide-ar"
                         title="${this.escapeHtml(item.English_Title)}" target="_blank" rel="noopener noreferrer">
                        ${this.escapeHtml(item.English_Title)}
                    </a>
                    <a href="${arUrl}" data-external="1"
                         class="footer-link hide-en"
                         title="${this.escapeHtml(item.Arabic_Title)}" target="_blank" rel="noopener noreferrer">
                        ${this.escapeHtml(item.Arabic_Title)}
                    </a>
                </li>`;
            }

            return `
                <li>
                    <a href="${enUrl}"
                         class="footer-link hide-ar"
                         title="${this.escapeHtml(item.English_Title)}">
                        ${this.escapeHtml(item.English_Title)}
                    </a>
                    <a href="${arUrl}"
                         class="footer-link hide-en"
                         title="${this.escapeHtml(item.Arabic_Title)}">
                        ${this.escapeHtml(item.Arabic_Title)}
                    </a>
                </li>`;
        }).join('');

        list.innerHTML = html;
        list.setAttribute('data-ready', '1');
        // Document-level capture handler: force footer link clicks to open in a new tab
        try {
            if (!(window as any).__spfx_footer_doc_click_attached) {
                (window as any).__spfx_footer_doc_click_attached = true;
                document.addEventListener('click', (e) => {
                    try {
                        const target = e.target as HTMLElement | null;
                        if (!target) return;
                        const anchor = (target.closest && (target.closest('a.footer-link') as HTMLAnchorElement)) || null;
                        if (!anchor) return;
                        // ensure anchor is inside our footer-links
                        if (!anchor.closest || !anchor.closest('.footer-links')) return;

                        // Only handle anchors explicitly marked as external
                        if (anchor.getAttribute('data-external') !== '1') return;

                        const me = e as MouseEvent;
                        // allow native behavior for middle/modifier clicks
                        if (me.button === 1 || me.ctrlKey || me.metaKey || me.shiftKey) return;
                        if (e.defaultPrevented) return;

                        try { (e as any).stopImmediatePropagation(); } catch (_) { }
                        try { e.preventDefault(); } catch (_) { }

                        const href = anchor.href;
                        if (!href) return;
                        try {
                            const win = window.open(href, '_blank', 'noopener,noreferrer');
                            if (!win) {
                                // console.warn('[FooterMenuService] popup blocked for', href);
                            }
                        } catch (err) { /* ignore */ }
                    } catch (outerErr) { /* ignore */ }
                }, { capture: true, passive: false });
            }
        } catch (attachErr) { /* ignore */ }
        // Log.info(LOG_SOURCE, `Footer menu updated with ${menuItems.length} items`);
        // inserted HTML logging commented out to reduce noise
        // console.log('[FooterMenuService] Inserted HTML length:', html.length);
        // console.log('[FooterMenuService] Inserted HTML:', html);


    }

    public clearCache(): void {

        Log.info(LOG_SOURCE, 'No cache to clear (always live fetch)');
    }

    private sanitizeUrl(url: string): string {
        if (!url) return 'javascript:void(0)';
        const u = url.trim();

        // Allow obvious safe schemes and relative/hash paths
        if (u.startsWith('http://') || u.startsWith('https://') || u.startsWith('mailto:') || u.startsWith('tel:') || u.startsWith('/') || u.startsWith('#') || u.startsWith('//')) {
            return u;
        }

        // Try to parse using URL constructor; if it resolves to http(s) keep it
        try {
            // Use siteUrl as base if present, otherwise page location
            const base = this.siteUrl || (typeof window !== 'undefined' ? window.location.href : undefined);
            const parsed = base ? new URL(u, base) : new URL(u);
            if (parsed.protocol === 'http:' || parsed.protocol === 'https:' || parsed.protocol === 'mailto:' || parsed.protocol === 'tel:') {
                return parsed.href;
            }
        } catch (e) {
            // parsing failed - fall through to safe fallback
        }

        // Unknown or unsafe value -> return a harmless hash so anchors don't execute code
        return 'javascript:void(0)';
    }

    private escapeHtml(text: string): string {
        if (!text) return '';
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }

    private normalizeLinkValue(value: any): string {
        if (!value) {
            return '';
        }
        if (typeof value === 'string') {
            return value;
        }
        if (typeof value?.Url === 'string') {
            return value.Url;
        }
        if (typeof value?.url === 'string') {
            return value.url;
        }
        return '';
    }

    /** One-call helper */
    public async refreshFooterMenu(rootElement?: HTMLElement): Promise<void> {
        Log.info(LOG_SOURCE, 'refreshFooterMenu called');
        // console.log('[FooterMenuService] refreshFooterMenu starting...');
        this.clearCache();
        const items = await this.getFooterMenuItems();
        // console.log('[FooterMenuService] refreshFooterMenu fetched items:', items);
        Log.info(LOG_SOURCE, `refreshFooterMenu fetched ${items?.length ?? 0} items`);
        this.updateFooterMenuInDOM(items, rootElement);
    }
}
