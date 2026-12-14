import * as React from 'react';
import { ISideMenuItem } from '../services/SideMenuService';
import { normalizeUrlSlashes } from '../services/LinkUtils';

export interface ISideMenuProps {
  items: ISideMenuItem[];
  isArabic: boolean;
  onLinkClick?: () => void; // Callback to close menu when link is clicked
}

interface ISideMenuState {
  expandedItems: Set<number>; // Track which parent items are expanded
}

export default class SideMenu extends React.Component<ISideMenuProps, ISideMenuState> {
  constructor(props: ISideMenuProps) {
    super(props);
    this.state = {
      expandedItems: new Set<number>()
    };
  }

  public componentDidMount(): void {
    this._ensureActiveExpanded();
  }

  public componentDidUpdate(prevProps: ISideMenuProps): void {
    if (prevProps.items !== this.props.items || prevProps.isArabic !== this.props.isArabic) {
      this._ensureActiveExpanded();
    }
  }

  private _normalizePath(path: string): string {
    const noQuery = (path || '').split('?')[0].split('#')[0];
    return noQuery.replace(/\/{2,}/g, '/').replace(/\/+$/, '').toLowerCase();
  }

  private _isLinkActive(href: string | undefined | null): boolean {
    if (!href) return false;
    const raw = href.trim();
    if (!raw || raw === '#' || raw.toLowerCase().startsWith('javascript:')) return false;
    if (typeof window === 'undefined') return false;

    const currentPath = this._normalizePath(window.location.pathname);
    const currentHref = (window.location.href || '').split('#')[0].toLowerCase();

    const rawLower = raw.toLowerCase();
    if (rawLower === currentHref) return true;

    try {
      const parsed = new URL(raw, window.location.origin);
      const linkPath = this._normalizePath(parsed.pathname);
      return linkPath === currentPath;
    } catch (e) {
      // If URL parsing fails (e.g., relative without leading slash), fallback to simple compare
      const linkPathGuess = this._normalizePath(raw);
      return linkPathGuess === currentPath;
    }
  }

  /**
   * Force a hard navigation for system/list pages so Application Customizers re-initialize.
   */
  private _shouldForceHardReload(href: string | undefined | null): boolean {
    if (!href || typeof window === 'undefined') return false;

    const raw = href.trim();
    if (!raw || raw === '#' || raw.toLowerCase().startsWith('javascript:')) return false;

    const isSystemLikePath = (path: string): boolean => {
      const normalized = path.toLowerCase();
      return (
        normalized.includes('/_layouts/15/') ||
        normalized.includes('/sitecontents') ||
        normalized.includes('/viewlsts.aspx') ||
        normalized.includes('/lists/') ||
        normalized.includes('/forms/') ||
        normalized.endsWith('.aspx')
      );
    };

    try {
      const parsed = new URL(raw, window.location.origin);
      if (parsed.origin !== window.location.origin) return false;
      return isSystemLikePath(parsed.pathname);
    } catch (e) {
      return isSystemLikePath(raw.split('?')[0].split('#')[0]);
    }
  }

  private _ensureActiveExpanded(): void {
    const nextToExpand = new Set<number>();
    const walk = (items: ISideMenuItem[]): void => {
      (items || []).forEach(it => {
        if (it.children && it.children.length > 0) {
          const childHasActive = it.children.some(ch => this._isLinkActive(this.getLink(ch)));
          if (childHasActive) {
            nextToExpand.add(it.Id);
          }
          walk(it.children);
        }
      });
    };

    walk(this.props.items || []);

    if (nextToExpand.size === 0) {
      return;
    }

    this.setState(prev => {
      const merged = new Set(prev.expandedItems);
      nextToExpand.forEach(id => merged.add(id));
      return { expandedItems: merged };
    });
  }

  /**
   * Toggle expansion of a parent item
   */
  private toggleExpand = (itemId: number): void => {
    this.setState(prevState => {
      const newExpanded = new Set(prevState.expandedItems);
      if (newExpanded.has(itemId)) {
        newExpanded.delete(itemId);
      } else {
        newExpanded.add(itemId);
      }
      return { expandedItems: newExpanded };
    });
  };

  /**
   * Check if an item is expanded
   */
  private isExpanded = (itemId: number): boolean => {
    return this.state.expandedItems.has(itemId);
  };

  /**
   * Check if link is external - uses the IsExternal field computed by SideMenuService
   */
  private isExternalLink(item: ISideMenuItem): boolean {
    // IsExternal is already computed by SideMenuService using the LinkUtils helper
    // which checks the IsExternal field first, then falls back to URL pattern matching
    return item.IsExternal === true;
  }

  /**
   * Get the appropriate title based on language
   */
  private getTitle(item: ISideMenuItem): string {
    return this.props.isArabic ? (item.ArabicTitle || item.Title) : item.Title;
  }

  /**
   * Get the appropriate link based on language
   */
  private getLink(item: ISideMenuItem): string {
    return this.props.isArabic ? (item.ArabicLink || item.Link) : item.Link;
  }

  /**
   * Render a single menu item (can be parent or child)
   */
  private renderMenuItem = (item: ISideMenuItem, isChild: boolean = false): React.ReactElement | null => {
    const title = this.getTitle(item);
    const link = normalizeUrlSlashes(this.getLink(item));
    const isExternal = this.isExternalLink(item);
    const forceHardReload = this._shouldForceHardReload(link);
    const hasChildren = item.children && item.children.length > 0;
    const isExpanded = this.isExpanded(item.Id);
    const isActive = this._isLinkActive(link);

    if (!title) {
      return null; // Skip items without valid title
    }

    const isRtl = this.props.isArabic;
    const itemClasses = `dh-sidenav-menu-item ${isChild ? 'dh-sidenav-menu-item-child' : ''}`;

    return (
      <li
        key={item.Id}
        className={itemClasses}
      >
        {/* Parent item with children - show expand/collapse and link if available */}
        {hasChildren ? (
          <div className="dh-sidenav-menu-parent-wrapper">
            {link ? (
              /* Parent with link - whole div toggles, title link navigates */
              <div 
                className={`dh-sidenav-menu-link dh-sidenav-menu-parent ${isExpanded ? 'dh-sidenav-menu-parent-expanded' : ''}`}
                onClick={(e) => {
                  // Clicking anywhere on parent div - toggle expand/collapse
                  this.toggleExpand(item.Id);
                }}
              >
                <a
                  href={link}
                  className={`dh-sidenav-menu-parent-link ${isActive ? 'active' : ''}`}
                  target={isExternal ? '_blank' : undefined}
                  rel={isExternal ? 'noopener noreferrer' : undefined}
                  data-interception={(isExternal || forceHardReload) ? 'off' : undefined}
                  onClick={(e) => {
                    // Stop propagation so parent div click doesn't fire
                    e.stopPropagation();

                    // For list/system .aspx pages, force a real navigation so SPFx customizers initialize.
                    if (forceHardReload && link) {
                      e.preventDefault();
                      if (this.props.onLinkClick) {
                        this.props.onLinkClick();
                      }
                      window.location.href = link;
                      return;
                    }

                    // Clicking on title link - navigate and close menu
                    if (this.props.onLinkClick) {
                      console.log('[SideMenu] 🔗 Parent link clicked, closing menu immediately');
                      this.props.onLinkClick();
                    }
                  }}
                >
                  <span className="dh-sidenav-menu-parent-title">{title}</span>
                </a>
                <svg
                  className={`dh-sidenav-menu-arrow ${isExpanded ? 'dh-sidenav-menu-arrow-expanded' : ''} ${isRtl ? 'dh-sidenav-menu-arrow-rtl' : ''}`}
                  width="16"
                  height="16"
                  viewBox="0 0 16 16"
                  fill="none"
                  xmlns="http://www.w3.org/2000/svg"
                >
                  <path
                    d="M6 4L10 8L6 12"
                    stroke="currentColor"
                    strokeWidth="2"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              </div>
            ) : (
              /* Parent without link - only expand/collapse */
              <div
                className={`dh-sidenav-menu-link dh-sidenav-menu-parent ${isExpanded ? 'dh-sidenav-menu-parent-expanded' : ''}`}
                onClick={(e) => {
                  e.preventDefault();
                  this.toggleExpand(item.Id);
                }}
              >
                <span className="dh-sidenav-menu-parent-title">{title}</span>
                <svg
                  className={`dh-sidenav-menu-arrow ${isExpanded ? 'dh-sidenav-menu-arrow-expanded' : ''} ${isRtl ? 'dh-sidenav-menu-arrow-rtl' : ''}`}
                  width="16"
                  height="16"
                  viewBox="0 0 16 16"
                  fill="none"
                  xmlns="http://www.w3.org/2000/svg"
                >
                  <path
                    d="M6 4L10 8L6 12"
                    stroke="currentColor"
                    strokeWidth="2"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              </div>
            )}
            {/* Children list - show when expanded */}
            {isExpanded && (
              <ul className="dh-sidenav-menu-children">
                {item.children!.map(child => this.renderMenuItem(child, true))}
              </ul>
            )}
          </div>
        ) : (
          /* Regular link item (no children) */
          link ? (
            <a
              href={link}
              className={`dh-sidenav-menu-link ${isChild ? 'dh-sidenav-menu-link-child' : ''} ${isActive ? 'active' : ''}`}
              target={isExternal ? '_blank' : undefined}
              rel={isExternal ? 'noopener noreferrer' : undefined}
              data-interception={(isExternal || forceHardReload) ? 'off' : undefined}
              onClick={(e) => {
                if (forceHardReload && link) {
                  e.preventDefault();
                  if (this.props.onLinkClick) {
                    this.props.onLinkClick();
                  }
                  window.location.href = link;
                  return;
                }

                if (this.props.onLinkClick) {
                  console.log('[SideMenu] 🔗 Link clicked, closing menu immediately');
                  this.props.onLinkClick();
                }
              }}
            >
              {title}
            </a>
          ) : (
            <a
              href="javascript:void(0)"
              className={`dh-sidenav-menu-link ${isChild ? 'dh-sidenav-menu-link-child' : ''}`}
              onClick={(e) => {
                e.preventDefault();
                e.stopPropagation();
              }}
            >
              {title}
            </a>
          )
        )}
      </li>
    );
  };

  render(): React.ReactElement<ISideMenuProps> {
    const { items, isArabic } = this.props;

    if (!items || items.length === 0) {
      return (
        <div className="dh-sidenav-menu-empty">
          <div className="dh-sidenav-menu-empty-title">
            {isArabic ? 'القائمة غير متوفرة' : 'Menu Not Available'}
          </div>
          <div className="dh-sidenav-menu-empty-message">
            {isArabic
              ? 'يرجى إنشاء قائمة "Side Menu" في الموقع الإنجليزي'
              : 'Please create the "Side Menu" list in the English site'}
          </div>
        </div>
      );
    }

    return (
      <nav
        className="dh-sidenav-menu"
        dir={isArabic ? 'rtl' : 'ltr'}
      >
        <ul className="dh-sidenav-menu-list">
          {items.map(item => this.renderMenuItem(item))}
        </ul>
      </nav>
    );
  }
}
