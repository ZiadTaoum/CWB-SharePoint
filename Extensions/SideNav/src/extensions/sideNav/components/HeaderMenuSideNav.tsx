import * as React from 'react';
import { IHeaderMenuNode } from '../services/HeaderMenuSideNavService';
import { normalizeUrlSlashes } from '../services/LinkUtils';

export interface IHeaderMenuSideNavProps {
  items: IHeaderMenuNode[];
  isArabic: boolean;
  onLinkClick?: () => void;
}

interface IHeaderMenuSideNavState {
  expandedItems: Set<number>;
  activeSubMenu?: {
    title: string;
    items: IHeaderMenuNode[];
    showAll: boolean;
  };
}

export default class HeaderMenuSideNav extends React.Component<IHeaderMenuSideNavProps, IHeaderMenuSideNavState> {
  constructor(props: IHeaderMenuSideNavProps) {
    super(props);
    this.state = { expandedItems: new Set<number>() };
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
      const linkPathGuess = this._normalizePath(raw);
      return linkPathGuess === currentPath;
    }
  }

  private toggleExpand = (itemId: number): void => {
    this.setState(prevState => {
      const next = new Set(prevState.expandedItems);
      if (next.has(itemId)) {
        next.delete(itemId);
      } else {
        next.add(itemId);
      }
      return { expandedItems: next };
    });
  };

  private isExpanded = (itemId: number): boolean => this.state.expandedItems.has(itemId);

  private getTitle(node: IHeaderMenuNode): string {
    return this.props.isArabic ? (node.titleAR || node.titleEN) : node.titleEN;
  }

  private getLink(node: IHeaderMenuNode): string {
    return this.props.isArabic ? (node.urlAR || node.urlEN) : node.urlEN;
  }

  private isMobile(): boolean {
    if (typeof window === 'undefined') return true;
    return window.innerWidth <= 768;
  }

  private openSubMenu = (title: string, items: IHeaderMenuNode[]): void => {
    this.setState({
      activeSubMenu: {
        title,
        items,
        showAll: false
      }
    });
  };

  private closeSubMenu = (): void => {
    this.setState({ activeSubMenu: undefined });
  };

  private showAllSubMenuItems = (): void => {
    this.setState(prevState => {
      if (!prevState.activeSubMenu) {
        return null;
      }
      return {
        activeSubMenu: {
          ...prevState.activeSubMenu,
          showAll: true
        }
      };
    });
  };

  private renderArrow(isExpanded: boolean): React.ReactElement {
    const isRtl = this.props.isArabic;
    return (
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
    );
  }

  private renderNode = (
    node: IHeaderMenuNode,
    depth: 'root' | 'child' | 'subchild' = 'root'
  ): React.ReactElement | null => {
    const title = this.getTitle(node);
    const link = normalizeUrlSlashes(this.getLink(node));
    const hasChildren = node.children && node.children.length > 0;
    const hasSubChildren = node.subChildren && node.subChildren.length > 0;
    const isExpandable = hasChildren || hasSubChildren;
    const isExpanded = this.isExpanded(node.id);
    const isActive = this._isLinkActive(link);

    if (!title) {
      return null;
    }

    const linkClass =
      depth === 'child'
        ? 'dh-sidenav-menu-link dh-sidenav-menu-link-child'
        : depth === 'subchild'
          ? 'dh-sidenav-menu-link dh-sidenav-menu-link-subchild'
          : 'dh-sidenav-menu-link';

    return (
      <li key={node.id} className="dh-sidenav-menu-item">
        {isExpandable ? (
          <div className="dh-sidenav-menu-parent-wrapper">
            {depth === 'child' && hasSubChildren ? (
              <div
                className={`dh-sidenav-menu-link dh-sidenav-menu-link-child ${isExpanded ? 'dh-sidenav-menu-parent-expanded' : ''}`}
                onClick={(e) => {
                  e.preventDefault();
                  if (this.isMobile()) {
                    this.openSubMenu(title, node.subChildren || []);
                    return;
                  }
                  this.toggleExpand(node.id);
                }}
              >
                <span className="dh-sidenav-menu-parent-title">{title}</span>
                <div className="dh-sidenav-mega-child-arrow" aria-hidden="true">
                  {this.props.isArabic ? '‹' : '›'}
                </div>
              </div>
            ) : link ? (
              <div
                className={`dh-sidenav-menu-link dh-sidenav-menu-parent ${isExpanded ? 'dh-sidenav-menu-parent-expanded' : ''}`}
                onClick={() => this.toggleExpand(node.id)}
              >
                <a
                  href={link}
                  className={`dh-sidenav-menu-parent-link ${isActive ? 'active' : ''}`}
                  target={node.isExternal ? '_blank' : undefined}
                  rel={node.isExternal ? 'noopener noreferrer' : undefined}
                  data-interception={node.isExternal ? 'off' : undefined}
                  onClick={(e) => {
                    e.stopPropagation();
                    if (this.props.onLinkClick) {
                      this.props.onLinkClick();
                    }
                  }}
                >
                  <span className="dh-sidenav-menu-parent-title">{title}</span>
                </a>
                {this.renderArrow(isExpanded)}
              </div>
            ) : (
              <div
                className={`dh-sidenav-menu-link dh-sidenav-menu-parent ${isExpanded ? 'dh-sidenav-menu-parent-expanded' : ''}`}
                onClick={(e) => {
                  e.preventDefault();
                  this.toggleExpand(node.id);
                }}
              >
                <span className="dh-sidenav-menu-parent-title">{title}</span>
                {this.renderArrow(isExpanded)}
              </div>
            )}

            {isExpanded && hasChildren && (
              <ul className="dh-sidenav-menu-children">
                {node.children.map(child => this.renderNode(child, 'child'))}
              </ul>
            )}

            {isExpanded && !hasChildren && hasSubChildren && (
              <ul className="dh-sidenav-menu-children">
                {node.subChildren!.map(sub => this.renderNode(sub, 'subchild'))}
              </ul>
            )}
          </div>
        ) : (
          link ? (
            <a
              href={link}
              className={`${linkClass} ${isActive ? 'active' : ''}`}
              target={node.isExternal ? '_blank' : undefined}
              rel={node.isExternal ? 'noopener noreferrer' : undefined}
              data-interception={node.isExternal ? 'off' : undefined}
              onClick={() => {
                if (this.props.onLinkClick) {
                  this.props.onLinkClick();
                }
              }}
            >
              {title}
            </a>
          ) : (
            <a
              href="javascript:void(0)"
              className={`${linkClass}`}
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

  private renderSubMenuOverlay(): React.ReactElement | null {
    const active = this.state.activeSubMenu;
    if (!active) return null;

    const displayItems = active.showAll ? active.items : active.items.slice(0, 10);
    const showViewAll = !active.showAll && active.items.length > 10;

    return (
      <div className="dh-sidenav-submenu-overlay">
        <div className="dh-sidenav-submenu-header">
          <button
            type="button"
            className="dh-sidenav-submenu-back"
            onClick={(e) => {
              e.preventDefault();
              e.stopPropagation();
              this.closeSubMenu();
            }}
          >
            <span className="dh-sidenav-submenu-back-icon" aria-hidden="true">
              {this.props.isArabic ? '›' : '‹'}
            </span>
          </button>
          <div className="dh-sidenav-submenu-title">{active.title}</div>
        </div>

        <div className="dh-sidenav-submenu-content">
          <div className="dh-sidenav-submenu-list">
            {displayItems.map(item => {
              const title = this.getTitle(item);
              const link = normalizeUrlSlashes(this.getLink(item));
              const isActive = this._isLinkActive(link);
              return (
                <div key={item.id} className="dh-sidenav-submenu-item">
                  {link ? (
                    <a
                      href={link}
                      className={`dh-sidenav-submenu-link ${isActive ? 'active' : ''}`}
                      target={item.isExternal ? '_blank' : undefined}
                      rel={item.isExternal ? 'noopener noreferrer' : undefined}
                      data-interception={item.isExternal ? 'off' : undefined}
                      onClick={() => {
                        if (this.props.onLinkClick) {
                          this.props.onLinkClick();
                        }
                      }}
                    >
                      {title}
                    </a>
                  ) : (
                    <a
                      href="javascript:void(0)"
                      className="dh-sidenav-submenu-link"
                      onClick={(e) => {
                        e.preventDefault();
                        e.stopPropagation();
                      }}
                    >
                      {title}
                    </a>
                  )}
                </div>
              );
            })}
          </div>

          {showViewAll && (
            <button
              type="button"
              className="dh-sidenav-submenu-viewall"
              onClick={(e) => {
                e.preventDefault();
                e.stopPropagation();
                this.showAllSubMenuItems();
              }}
            >
              {this.props.isArabic ? 'عرض الكل' : 'View All'}
            </button>
          )}
        </div>
      </div>
    );
  }

  render(): React.ReactElement<IHeaderMenuSideNavProps> {
    const { items, isArabic } = this.props;

    if (!items || items.length === 0) {
      return (
        <div className="dh-sidenav-menu-empty">
          <div className="dh-sidenav-menu-empty-title">
            {isArabic ? 'القائمة غير متوفرة' : 'Menu Not Available'}
          </div>
          <div className="dh-sidenav-menu-empty-message">
            {isArabic
              ? 'يرجى إنشاء قائمة "Header Menu" في موقع English الرئيسي'
              : 'Please create the "Header Menu" list in the root English site'}
          </div>
        </div>
      );
    }

    return (
      <nav className="dh-sidenav-menu" dir={isArabic ? 'rtl' : 'ltr'}>
        {this.renderSubMenuOverlay()}
        <ul className="dh-sidenav-menu-list">
          {items.map(node => this.renderNode(node, 'root'))}
        </ul>
      </nav>
    );
  }
}
