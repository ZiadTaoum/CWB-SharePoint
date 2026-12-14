import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { LoggerService } from './logService';

const LOG_SOURCE = 'FooterSocialService';
const FOOTER_SOCIAL_LIST_TITLE = 'Footer Social';

export interface IFooterSocialItem {
    Id: number;
    English_Title: string;
    Arabic_Title: string;
    Link: string;
    Icon: string;
    IsExternal: boolean;
    Order: number;
    Show: boolean;
}

export interface IFooterSocialConfig {
    spHttpClient: SPHttpClient;
    siteUrl: string;
}

export class FooterSocialService {
    private spHttpClient: SPHttpClient;
    private siteUrl: string;

    constructor(config: IFooterSocialConfig) {
        this.spHttpClient = config.spHttpClient;
        this.siteUrl = (config.siteUrl || '').replace(/\/$/, '');
    }

    public async getFooterSocialItems(): Promise<IFooterSocialItem[]> {
        try {
            const orderField = 'Order0';
            const apiUrl =
                `${this.siteUrl}/_api/web/lists/getbytitle('${FOOTER_SOCIAL_LIST_TITLE}')/items?` +
                `$select=Id,Title,Arabic_Title,Link,Icon,IsExternal,Show,${orderField}&` +
                `$filter=(Show eq 1 or Show eq true or Show eq '1' or Show eq 'true')&` +
                `$orderby=${orderField} asc,Id asc`;

            const response: SPHttpClientResponse = await this.spHttpClient.get(
                apiUrl,
                SPHttpClient.configurations.v1
            );

            if (!response.ok) {
                throw new Error(`Failed to fetch footer social items: ${response.status} - ${response.statusText}`);
            }

            const data = await response.json();
            const rawItems: any[] = data?.value ?? [];

            const mapped = rawItems.map(item => {
                const rawShow = item?.Show;
                const showFlag = rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE';
                const isExternalRaw = item?.IsExternal;
                const isExternalFlag = isExternalRaw === true || isExternalRaw === 'true' || isExternalRaw === 1 || isExternalRaw === '1';

                const englishTitle = item?.Title || item?.English_Title || '';

                return {
                    Id: item.Id,
                    English_Title: englishTitle,
                    Arabic_Title: item.Arabic_Title || '',
                    Link: item.Link || '',
                    Icon: item.Icon || '',
                    IsExternal: isExternalFlag,
                    Order: item[orderField] ?? 999999,
                    Show: showFlag
                } as IFooterSocialItem;
            });

            const items: IFooterSocialItem[] = mapped.filter(i => i.Show === true);

            items.sort((a, b) => a.Order - b.Order || a.Id - b.Id);

            return items;
        } catch (error) {
            await LoggerService.logError(error, "FooterSocial");

            Log.error(LOG_SOURCE, new Error(`Error fetching footer social items: ${error}`));
            return [];
        }
    }

    /**
     * Render social links HTML (English and Arabic)
     */
    public generateFooterSocialHtml(socialItems: IFooterSocialItem[]): string {
        if (!socialItems?.length) return '';

        return socialItems.map(item => {
            const iconUrl = this.sanitizeUrl(item.Icon);
            const link = this.sanitizeLinkUrl(item.Link);
            const targetAttr = item.IsExternal ? ' target="_blank" rel="noopener noreferrer"' : '';

            return `
                <a href="${link}" class="social-link hide-ar" title="${this.escapeHtml(item.English_Title)}"${targetAttr}>
                    <img src="${iconUrl}" alt="${this.escapeHtml(item.English_Title)}" class="social-media" style="cursor:pointer;">
                </a>
                <a href="${link}" class="social-link hide-en" title="${this.escapeHtml(item.Arabic_Title)}"${targetAttr}>
                    <img src="${iconUrl}" alt="${this.escapeHtml(item.Arabic_Title)}" class="social-media" style="cursor:pointer;">
                </a>
            `;
        }).join('');
    }

    /**
     * Update social links in DOM
     */
    public updateFooterSocialInDOM(
        socialItems: IFooterSocialItem[],
        containerSelector: string = '.footer-social',
        rootElement?: HTMLElement
    ): void {
        const searchScope: ParentNode = rootElement || document;
        let container = searchScope.querySelector(containerSelector) as HTMLElement | null;
        if (!container) {
            // Try to find footer containers inside .SPCanvas first
            const canvasElement = rootElement
                ? (rootElement.closest('.SPCanvas') as HTMLElement | null) || document.querySelector('.SPCanvas')
                : document.querySelector('.SPCanvas');
            let targetContainer: Element | null = null;
            if (rootElement) {
                targetContainer = rootElement.querySelector('.footer-social-wrapper') || rootElement.querySelector('footer') || rootElement;
            } else {
                const footerSocial = canvasElement
                    ? (canvasElement.querySelector('.footer-social-wrapper') || canvasElement.querySelector('footer'))
                    : null;
                targetContainer = footerSocial || document.querySelector('.footer-social-wrapper') || document.querySelector('footer');
            }
            
            if (!targetContainer || (!rootElement && canvasElement && !canvasElement.contains(targetContainer))) {
                // console.warn('[FooterSocialService] Footer container not found in .SPCanvas, skipping injection');
                Log.warn(LOG_SOURCE, 'Footer container not found in .SPCanvas, skipping social links injection');
                return;
            }
            
            // Create the container if not found
            container = document.createElement('div');
            container.className = 'footer-social d-flex';
            targetContainer.appendChild(container);
        } else {
            // Verify existing container is inside .SPCanvas
            if (!rootElement) {
                const canvasElement = document.querySelector('.SPCanvas');
                if (canvasElement && !canvasElement.contains(container)) {
                    // console.warn('[FooterSocialService] .footer-social found but outside .SPCanvas, skipping injection');
                    Log.warn(LOG_SOURCE, '.footer-social found but outside .SPCanvas, skipping injection');
                    return;
                }
            } else if (!rootElement.contains(container)) {
                // console.warn('[FooterSocialService] .footer-social found but outside .SPCanvas, skipping injection');
                Log.warn(LOG_SOURCE, '.footer-social found but outside .SPCanvas, skipping injection');
                return;
            }
        }
        container.innerHTML = this.generateFooterSocialHtml(socialItems);
        container.setAttribute('data-ready', '1');
        Log.info(LOG_SOURCE, `Footer social updated with ${socialItems.length} items`);
    }

    /**
     * Sanitize URL for icons
     */
    private sanitizeUrl(url: string): string {
        if (!url) return '../../Assets/images/social.svg';
        const u = url.trim();
        if (u.startsWith('http://') || u.startsWith('https://') || u.startsWith('/') || u.startsWith('data:')) {
            return u;
        }
        try {
            const base = this.siteUrl || (typeof window !== 'undefined' ? window.location.href : undefined);
            const parsed = base ? new URL(u, base) : new URL(u);
            if (parsed.protocol === 'http:' || parsed.protocol === 'https:') {
                return parsed.href;
            }
        } catch (e) { }
        return '../../Assets/images/social.svg';
    }

    /**
     * Sanitize link URL (handles http:, https:, etc.)
     */
    private sanitizeLinkUrl(url: string): string {
        if (!url) return 'javascript:void(0)';
        const u = url.trim();
        if (u.startsWith('http://') || u.startsWith('https://') || u.startsWith('/') || u.startsWith('//')) {
            return u;
        }
        try {
            const base = this.siteUrl || (typeof window !== 'undefined' ? window.location.href : undefined);
            const parsed = base ? new URL(u, base) : new URL(u);
            if (parsed.protocol === 'http:' || parsed.protocol === 'https:') {
                return parsed.href;
            }
        } catch (e) { }
        return 'javascript:void(0)';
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
}
