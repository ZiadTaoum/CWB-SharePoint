import * as React from 'react';
import styles from './DhApplicationBank.module.scss';
import { IDhApplicationBankProps } from './IDhApplicationBankProps';
import { IApplicationBankApiItem, IApplicationBankItem } from './IApplicationBankItem';

import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp";
import "@pnp/sp/presets/all";

interface IDhApplicationBankState {
  loading: boolean;
  error?: string;
  items: IApplicationBankItem[];
}

interface IGroup {
  key: string;
  label: string;
  items: IApplicationBankItem[];
}

const GlobeIcon: React.FC = () => (
  <svg
    width="22"
    height="22"
    viewBox="0 0 24 24"
    fill="none"
    xmlns="http://www.w3.org/2000/svg"
    aria-hidden="true"
  >
    <path
      d="M12 21C16.9706 21 21 16.9706 21 12C21 7.02943 16.9706 3 12 3C7.02943 3 3 7.02943 3 12C3 16.9706 7.02943 21 12 21Z"
      stroke="currentColor"
      strokeWidth="1.7"
    />
    <path d="M3.6 9H20.4" stroke="currentColor" strokeWidth="1.7" />
    <path d="M3.6 15H20.4" stroke="currentColor" strokeWidth="1.7" />
    <path
      d="M12 3C14.2 5.4 15.45 8.58 15.5 12C15.45 15.42 14.2 18.6 12 21"
      stroke="currentColor"
      strokeWidth="1.7"
    />
    <path
      d="M12 3C9.8 5.4 8.55 8.58 8.5 12C8.55 15.42 9.8 18.6 12 21"
      stroke="currentColor"
      strokeWidth="1.7"
    />
  </svg>
);

export default class DhApplicationBank extends React.Component<IDhApplicationBankProps, IDhApplicationBankState> {
  public constructor(props: IDhApplicationBankProps) {
    super(props);

    this.state = {
      loading: true,
      items: [],
      error: undefined
    };
  }

  public componentDidMount(): void {
    this.loadItems().catch((error: Error) => {
      this.setState({
        loading: false,
        error: error.message || 'Failed to load Application Bank items.'
      });
    });
  }

  private isEnglishPage(): boolean {
    return /\/English\//i.test(window.location.pathname);
  }

  private isArabicPage(): boolean {
    return !this.isEnglishPage();
  }

  private getCurrentLanguage(): 'en' | 'ar' {
    return this.isArabicPage() ? 'ar' : 'en';
  }

  private getSiteCollectionRoot(): string {
    const absoluteUrl = this.props.context.pageContext.web.absoluteUrl;
    const url = new URL(absoluteUrl);
    const match = url.pathname.match(/(\/sites\/[^/]+)/i);

    if (match && match[1]) {
      return `${url.origin}${match[1]}`;
    }

    return url.origin;
  }

  private getEnglishListWebUrl(): string {
    return `${this.getSiteCollectionRoot()}/English`;
  }

  private sanitizeMultilineUrl(value?: string): string {
    if (!value) {
      return '';
    }

    return String(value)
      .replace(/<[^>]*>/g, ' ')
      .replace(/\r/g, ' ')
      .replace(/\n/g, ' ')
      .trim();
  }

  private parseIconUrl(raw: any): string | undefined {
    if (!raw) {
      return undefined;
    }

    try {
      // Modern SharePoint image column often returns JSON string
      if (typeof raw === 'string') {
        const trimmed = raw.trim();

        if (!trimmed) {
          return undefined;
        }

        try {
          const parsed = JSON.parse(trimmed);

          if (parsed?.serverRelativeUrl) {
            return parsed.serverRelativeUrl;
          }

          if (parsed?.serverUrl && parsed?.serverRelativeUrl) {
            return `${parsed.serverUrl}${parsed.serverRelativeUrl}`;
          }

          if (parsed?.Url) {
            return parsed.Url;
          }

          if (parsed?.url) {
            return parsed.url;
          }
        } catch {
          // not JSON, continue
        }

        if (/^https?:\/\//i.test(trimmed) || trimmed.startsWith('/')) {
          return trimmed;
        }

        return undefined;
      }

      if (raw?.serverRelativeUrl) {
        return raw.serverRelativeUrl;
      }

      if (raw?.Url) {
        return raw.Url;
      }

      if (raw?.url) {
        return raw.url;
      }
    } catch {
      return undefined;
    }

    return undefined;
  }

  private async loadItems(): Promise<void> {
    try {
      const englishWebUrl = this.getEnglishListWebUrl();
      const listTitle = this.props.listName || 'Application Bank';

      // Always load from /English
      const englishSp = spfi(englishWebUrl).using(SPFx(this.props.context));

      const rawItems: IApplicationBankApiItem[] = await englishSp.web.lists
        .getByTitle(listTitle)
        .items.select(
          'Id',
          'Title',
          'ArabicTitle',
          'URL',
          'ArabicUrl',
          'Category',
          'ArabicCategory',
          'ToolTip',
          'ArabicToolTip',
          'IsExternal',
          'Show',
          'Icon'
        )
        .filter('Show eq 1')
        .top(5000)();

      const items: IApplicationBankItem[] = (rawItems || []).map((item: IApplicationBankApiItem) => ({
        id: item.Id,
        title: item.Title || '',
        arabicTitle: item.ArabicTitle || '',
        url: this.sanitizeMultilineUrl(item.URL),
        arabicUrl: (item.ArabicUrl || '').trim(),
        category: item.Category || '',
        arabicCategory: item.ArabicCategory || '',
        tooltip: item.ToolTip || '',
        arabicTooltip: item.ArabicToolTip || '',
        isExternal: !!item.IsExternal,
        show: !!item.Show,
        iconUrl: this.parseIconUrl(item.Icon)
      }));

      this.setState({
        loading: false,
        error: undefined,
        items
      });
    } catch (error: any) {
      console.error('Application Bank load error:', error);

      this.setState({
        loading: false,
        error: error?.message || 'Error loading Application Bank data.',
        items: []
      });
    }
  }

  private getDisplayText(item: IApplicationBankItem): string {
    return this.isArabicPage()
      ? (item.arabicTitle || item.title)
      : item.title;
  }

  private getDisplayTooltip(item: IApplicationBankItem): string {
    return this.isArabicPage()
      ? (item.arabicTooltip || item.tooltip || item.arabicTitle || item.title)
      : (item.tooltip || item.title);
  }

  private getDisplayLink(item: IApplicationBankItem): string {
    return this.isArabicPage()
      ? (item.arabicUrl || item.url || '').trim()
      : (item.url || '').trim();
  }

  private getDisplayCategory(item: IApplicationBankItem): string {
    return this.isArabicPage()
      ? (item.arabicCategory || item.category || 'Other')
      : (item.category || 'Other');
  }

  private getTarget(item: IApplicationBankItem): string | undefined {
    return item.isExternal ? '_blank' : undefined;
  }

  private getRel(item: IApplicationBankItem): string | undefined {
    return item.isExternal ? 'noopener noreferrer' : undefined;
  }

  private getSortedGroups(): IGroup[] {
    const groupsMap: { [key: string]: IGroup } = {};
    const locale = this.getCurrentLanguage() === 'ar' ? 'ar' : 'en';

    this.state.items.forEach((item) => {
      const category = this.getDisplayCategory(item);

      if (!groupsMap[category]) {
        groupsMap[category] = {
          key: category,
          label: category,
          items: []
        };
      }

      groupsMap[category].items.push(item);
    });

    const groups: IGroup[] = Object.keys(groupsMap).map((key) => ({
      key: groupsMap[key].key,
      label: groupsMap[key].label,
      items: groupsMap[key].items.sort((a, b) =>
        this.getDisplayText(a).localeCompare(this.getDisplayText(b), locale, {
          sensitivity: 'base'
        })
      )
    }));

    groups.sort((a, b) =>
      a.label.localeCompare(b.label, locale, {
        sensitivity: 'base'
      })
    );

    return groups;
  }

  public render(): React.ReactElement<IDhApplicationBankProps> {
    const isArabic = this.isArabicPage();
    const groups = this.getSortedGroups();
    const wrapperClass = `${styles.applicationBank} ${isArabic ? styles.arabic : styles.english}`;

    return (
      <section className={wrapperClass} dir={isArabic ? 'rtl' : 'ltr'}>
        {this.props.title && (
          <div className={styles.webPartTitle}>
            {this.props.title}
          </div>
        )}

        {this.state.loading && (
          <div className={styles.status}>
            {isArabic ? 'جارٍ تحميل التطبيقات...' : 'Loading applications...'}
          </div>
        )}

        {!this.state.loading && this.state.error && (
          <div className={styles.error}>
            {this.state.error}
          </div>
        )}

        {!this.state.loading && !this.state.error && groups.length === 0 && (
          <div className={styles.status}>
            {isArabic ? 'لا توجد تطبيقات متاحة.' : 'No applications available.'}
          </div>
        )}

        {!this.state.loading && !this.state.error && groups.map((group) => (
          <div key={group.key} className={styles.groupSection}>
            <h2 className={styles.groupTitle} title={group.label}>
              {group.label}
            </h2>

            <div className={styles.cardGrid}>
              {group.items.map((item) => {
                const link = this.getDisplayLink(item);
                const label = this.getDisplayText(item);
                const tooltip = this.getDisplayTooltip(item);
                const target = this.getTarget(item);
                const rel = this.getRel(item);

                return (
                  <a
                    key={item.id}
                    href={link || '#'}
                    className={styles.card}
                    title={tooltip}
                    aria-label={tooltip || label}
                    target={target}
                    rel={rel}
                    onClick={(e) => {
                      if (!link) {
                        e.preventDefault();
                      }
                    }}
                  >
                    <div className={styles.cardInner}>
                      <div className={styles.iconBox} aria-hidden="true">
                        {item.iconUrl ? (
                          <img
                            src={item.iconUrl}
                            alt=""
                            className={styles.iconImage}
                          />
                        ) : (
                          <GlobeIcon />
                        )}
                      </div>

                      <div className={styles.textBox}>
                        {label}
                      </div>
                    </div>
                  </a>
                );
              })}
            </div>
          </div>
        ))}
      </section>
    );
  }
}
