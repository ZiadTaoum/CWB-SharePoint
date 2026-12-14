// FooterContactsService.ts
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { LoggerService } from './logService';

const LOG_SOURCE = 'FooterContactsService';
const FOOTER_CONTACTS_LIST_TITLE = 'Footer Contacts';

export interface IFooterContactItem {
    Id: number;
    English_Title: string;
    Arabic_Title: string;
    English_Number: string;    // Primary phone number
    Link: string;              // Link field (can include tel: prefix)
    Icon: string;              // URL or path to icon image
    Order: number;             // Number column (unique)
    Show: boolean;             // Yes/No
    IsExternal: boolean;       // Yes/No
}

export interface IFooterContactsConfig {
    spHttpClient: SPHttpClient;
    siteUrl: string; // pass the English site URL here
}

export class FooterContactsService {
    private spHttpClient: SPHttpClient;
    private siteUrl: string;

    constructor(config: IFooterContactsConfig) {
        this.spHttpClient = config.spHttpClient;
        this.siteUrl = (config.siteUrl || '').replace(/\/$/, ''); // trim trailing slash
    }

    /**
     * Fetch footer contact items (always live; no cache)
     */
    public async getFooterContactItems(): Promise<IFooterContactItem[]> {
        try {
            // Server-side filter: be tolerant to multiple stored representations for Show (boolean, number, string)
            const serverFilter = `(Show eq true) or (Show eq 1) or (Show eq 'true') or (Show eq '1')`;
            const apiUrl =
                `${this.siteUrl}/_api/web/lists/getbytitle('${FOOTER_CONTACTS_LIST_TITLE}')/items?` +
                `$select=Id,Title,Arabic_Title,English_Number,Link,Icon,Order0,Show,IsExternal&` +
                `$filter=${encodeURIComponent(serverFilter)}&` +
                `$orderby=Order0 asc,Id asc`;

            const response: SPHttpClientResponse = await this.spHttpClient.get(
                apiUrl,
                SPHttpClient.configurations.v1
            );

            if (!response.ok) {
                throw new Error(`Failed to fetch footer contact items: ${response.status} - ${response.statusText}`);
            }

            const data = await response.json();
            const rawItems: any[] = data?.value ?? [];

            // Map items and perform robust client-side Show handling
            const mapped = rawItems.map(item => {
                const rawShow = item?.Show;
                const showFlag = rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE';
                
                const isExternalRaw = item?.IsExternal;
                // Handle IsExternal flag (for tel: links and external URLs)
                let isExternalFlag = !!(isExternalRaw === true || isExternalRaw === 'true' || isExternalRaw === 1 || isExternalRaw === '1');
                
                // Check if link is tel: link or external URL
                try {
                    const link = item?.Link || '';
                    
                    if (!isExternalFlag && link) {
                        // Check for tel: links
                        if (link.startsWith('tel:')) {
                            isExternalFlag = true;
                        }
                        // Check for external URLs
                        else if (typeof window !== 'undefined') {
                            const base = this.siteUrl || window.location.href;
                            try {
                                const linkParsed = new URL(link, base);
                                
                                if (linkParsed.hostname !== window.location.hostname) {
                                    isExternalFlag = true;
                                }
                            } catch (e) { /* ignore parse errors */ }
                        }
                    }
                } catch (e) { /* ignore parse errors */ }

                const englishTitle = item?.Title || item?.English_Title || '';

                return {
                    Id: item.Id,
                    English_Title: englishTitle,
                    Arabic_Title: item.Arabic_Title || '',
                    English_Number: item.English_Number || '',
                    Link: item.Link || '',
                    Icon: item.Icon || '',
                    Order: item.Order0 || 999999,
                    Show: showFlag,
                    IsExternal: isExternalFlag
                } as IFooterContactItem;
            });

            // Filter by computed Show flag
            const items: IFooterContactItem[] = mapped.filter(i => i.Show === true);

            items.sort((a, b) => {
                return a.Order - b.Order || a.Id - b.Id;
            });

            items.forEach((it, i) => {
                Log.info(
                    LOG_SOURCE,
                    `#${i + 1}: Order=${it.Order}, Show=${it.Show}, IsExternal=${it.IsExternal}, EN="${it.English_Title}", AR="${it.Arabic_Title}", Number="${it.English_Number}"`
                );
            });

            return items;
        } catch (error) {
              await LoggerService.logError(error, "FooterContact");
               
            Log.error(LOG_SOURCE, new Error(`Error fetching footer contact items: ${error}`));
            return [];
        }
    }

    /**
     * Return minimal contact HTML for server-side rendering paths
     */
    public generateFooterContactsHtml(contactItems: IFooterContactItem[]): string {
        const containerOpen = `<div class="footer-contacts mt-4 mt-lg-0" data-dynamic="true">`;
        const containerClose = `</div>`;

        if (!contactItems?.length) {
            return `${containerOpen}${containerClose}`; 
        }

        const html = contactItems.map((item) => {
            const iconUrl = this.sanitizeUrl(item.Icon);
            const link = this.sanitizeLinkUrl(item.Link);
            const enDisplay = this.getDisplayText(item.Link, item.English_Number);
            const arDisplay = enDisplay;

            // Add target="_blank" for external links (including tel: links)
            const targetAttr = item.IsExternal ? ' target="_blank" rel="noopener noreferrer"' : '';

            return `
            <div class="d-flex flex-column px-4 border-footer-contact">
                <div class="contact-footer hide-ar">${this.escapeHtml(item.English_Title)}</div>
                <div class="contact-footer hide-en">${this.escapeHtml(item.Arabic_Title)}</div>
                <div class="d-flex justify-content-center">
                    <img src="${iconUrl}" alt="${this.escapeHtml(item.English_Title)}" />
                    <a href="${link}" class="mx-2 number hide-ar"${targetAttr} title="${this.escapeHtml(item.English_Title)}">${this.escapeHtml(enDisplay)}</a>
                    <a href="${link}" class="mx-2 number hide-en"${targetAttr} title="${this.escapeHtml(item.Arabic_Title)}">${this.escapeHtml(arDisplay)}</a>
                </div>
            </div>`;
        }).join('');

        return `${containerOpen}${html}${containerClose}`;
    }

    /**
     * Update footer contacts in DOM
     */
    public updateFooterContactsInDOM(contactItems: IFooterContactItem[], rootElement?: HTMLElement): void {
        const searchScope: ParentNode = rootElement || document;
        let container = searchScope.querySelector('.footer-contacts') as HTMLElement | null;

        if (!container) {
            // Create the container if it doesn't exist
            const canvasElement = rootElement
                ? (rootElement.closest('.SPCanvas') as HTMLElement | null) || document.querySelector('.SPCanvas')
                : document.querySelector('.SPCanvas');

            let footerRight: Element | null = null;
            if (rootElement) {
                footerRight = rootElement.querySelector('.footer-row') || rootElement.querySelector('footer') || rootElement;
            } else {
                const footerRow = canvasElement
                    ? (canvasElement.querySelector('.footer-row') || canvasElement.querySelector('footer'))
                    : null;
                footerRight = footerRow || document.querySelector('.footer-row') || document.querySelector('footer');
            }

            if (!footerRight || (!rootElement && canvasElement && !canvasElement.contains(footerRight))) {
                // console.warn('[FooterContactsService] Footer container not found in .SPCanvas, skipping injection');
                Log.warn(LOG_SOURCE, 'Footer container not found in .SPCanvas, skipping contacts injection');
                return;
            }
            
            container = document.createElement('div');
            container.className = 'footer-contacts mt-4 mt-lg-0';
            container.setAttribute('data-dynamic', 'true');
            footerRight.appendChild(container);
            Log.info(LOG_SOURCE, 'Created .footer-contacts container');
        } else {
            // Verify existing container is inside .SPCanvas
            if (!rootElement) {
                const canvasElement = document.querySelector('.SPCanvas');
                if (canvasElement && !canvasElement.contains(container)) {
                    // console.warn('[FooterContactsService] .footer-contacts found but outside .SPCanvas, skipping injection');
                    Log.warn(LOG_SOURCE, '.footer-contacts found but outside .SPCanvas, skipping injection');
                    return;
                }
            } else if (!rootElement.contains(container)) {
                // console.warn('[FooterContactsService] .footer-contacts found but outside .SPCanvas, skipping injection');
                Log.warn(LOG_SOURCE, '.footer-contacts found but outside .SPCanvas, skipping injection');
                return;
            }
        }

        // Clear any server/static markup immediately
        container.innerHTML = '';

        if (!contactItems?.length) {
            container.setAttribute('data-ready', '1');
            Log.warn(LOG_SOURCE, 'No footer contact items to render (Show=false or list empty)');
            return;
        }

        const html = contactItems.map((item) => {
            const iconUrl = this.sanitizeUrl(item.Icon);
            const link = this.sanitizeLinkUrl(item.Link);
            const enDisplay = this.getDisplayText(item.Link, item.English_Number);
            const arDisplay = enDisplay;

            // Add target="_blank" for external links (including tel: links)
            const targetAttr = item.IsExternal ? ' target="_blank" rel="noopener noreferrer"' : '';

            return `
            <div class="d-flex flex-column px-4 border-footer-contact">
                <div class="contact-footer hide-ar">${this.escapeHtml(item.English_Title)}</div>
                <div class="contact-footer hide-en">${this.escapeHtml(item.Arabic_Title)}</div>
                <div class="d-flex justify-content-center">
                    <img src="${iconUrl}" alt="${this.escapeHtml(item.English_Title)}" />
                    <a href="${link}" class="mx-2 number hide-ar" title="${this.escapeHtml(item.English_Title)}" ${targetAttr}>${this.escapeHtml(enDisplay)}</a>
                    <a href="${link}" class="mx-2 number hide-en" title="${this.escapeHtml(item.Arabic_Title)}" ${targetAttr}>${this.escapeHtml(arDisplay)}</a>
                </div>
            </div>`;
        }).join('');

        container.innerHTML = html;
        container.setAttribute('data-ready', '1');

        Log.info(LOG_SOURCE, `Footer contacts updated with ${contactItems.length} items`);
    }

    /**
     * Clear cache (no cache in this implementation)
     */
    public clearCache(): void {
        Log.info(LOG_SOURCE, 'No cache to clear (always live fetch)');
    }

    /**
     * Sanitize URL for icons
     */
    private sanitizeUrl(url: string): string {
        if (!url) return '../../Assets/images/phone.svg'; // default icon

        const u = url.trim();

        // Allow obvious safe schemes and relative paths
        if (u.startsWith('http://') || u.startsWith('https://') || u.startsWith('/') || u.startsWith('data:')) {
            return u;
        }

        // Try to parse using URL constructor
        try {
            const base = this.siteUrl || (typeof window !== 'undefined' ? window.location.href : undefined);
            const parsed = base ? new URL(u, base) : new URL(u);
            if (parsed.protocol === 'http:' || parsed.protocol === 'https:' || parsed.protocol === 'data:') {
                return parsed.href;
            }
        } catch (e) {
            // parsing failed - fall through to default
        }

        // Return default icon path
        return '../../Assets/images/phone.svg';
    }

    /**
     * Sanitize link URL (handles tel:, http:, https:, etc.)
     */
    private sanitizeLinkUrl(url: string): string {
        if (!url) return 'javascript:void(0)';

        const u = url.trim();

        // Allow tel:, mailto:, sms: and other safe schemes
        if (u.startsWith('tel:') || u.startsWith('mailto:') || u.startsWith('sms:') || 
            u.startsWith('http://') || u.startsWith('https://') || 
            u.startsWith('/') || u.startsWith('#') || u.startsWith('//')) {
            return u;
        }

        // Try to parse using URL constructor
        try {
            const base = this.siteUrl || (typeof window !== 'undefined' ? window.location.href : undefined);
            const parsed = base ? new URL(u, base) : new URL(u);
            if (parsed.protocol === 'http:' || parsed.protocol === 'https:' || 
                parsed.protocol === 'tel:' || parsed.protocol === 'mailto:' || 
                parsed.protocol === 'sms:') {
                return parsed.href;
            }
        } catch (e) {
            // If it looks like a phone number, add tel: prefix
            const cleanNumber = u.replace(/[^\d+\-\(\)\s]/g, '');
            if (cleanNumber.length > 0) {
                return `tel:${cleanNumber}`;
            }
        }

        // Return safe fallback
        return 'javascript:void(0)';
    }

    /**
     * Get display text (prefers number over link display)
     */
    private getDisplayText(link: string, number: string): string {
        // If we have a number, use it for display
        if (number && number.trim()) {
            return number.trim();
        }

        // If no number, try to extract from link
        if (link && link.trim()) {
            const l = link.trim();
            
            // For tel: links, extract the number part
            if (l.startsWith('tel:')) {
                return l.substring(4);
            }
            
            // For other links, return as-is
            return l;
        }

        return '';
    }

    /**
     * Escape HTML to prevent XSS
     */
    private escapeHtml(text: string): string {
        if (!text) return '';
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }

    /**
     * One-call helper to refresh footer contacts
     */
    public async refreshFooterContacts(rootElement?: HTMLElement): Promise<void> {
        Log.info(LOG_SOURCE, 'refreshFooterContacts called');
        this.clearCache();
        const items = await this.getFooterContactItems();
        Log.info(LOG_SOURCE, `refreshFooterContacts fetched ${items?.length ?? 0} items`);
        this.updateFooterContactsInDOM(items, rootElement);
    }
}
