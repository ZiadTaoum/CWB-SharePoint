import * as React from 'react';
import * as ReactDOM from 'react-dom';
import SideMenu from './SideMenu';
import { ISideMenuItem } from '../services/SideMenuService';
import { SPHttpClient } from '@microsoft/sp-http';
import { HeaderMenuSideNavService, IHeaderMenuNode } from '../services/HeaderMenuSideNavService';
import HeaderMenuSideNav from './HeaderMenuSideNav';
import { normalizeUrlSlashes } from '../services/LinkUtils';

export interface ISideNavOverlayProps {
  isOpen: boolean;
  onClose: () => void;
  menuItems: ISideMenuItem[];
  isArabic: boolean;
  spHttpClient?: SPHttpClient;
  rootEnglishUrl?: string;
  workspaceTitle?: string;
  workspaceUrl?: string;
  isRootHomeMode?: boolean;
  headerMenuItems?: IHeaderMenuNode[];
}

export interface ISideNavOverlayState {
  mounted: boolean;
  headerMenuItems: IHeaderMenuNode[];
}

export default class SideNavOverlay extends React.Component<ISideNavOverlayProps, ISideNavOverlayState> {
  private containerRef = React.createRef<HTMLDivElement>();
  private clickOutsideHandler?: (e: MouseEvent) => void;
  private escapeHandler?: (e: KeyboardEvent) => void;


  constructor(props: ISideNavOverlayProps) {
    super(props);
    this.state = {
      mounted: false,
      headerMenuItems: props.headerMenuItems || []
    };
  }

  componentDidMount(): void {
    this.setState({ mounted: true });
    this.setupEventHandlers();
    if (!this.props.headerMenuItems || this.props.headerMenuItems.length === 0) {
      this.loadHeaderMenu().catch(() => {
        // ignore
      });
    }
  }

  componentDidUpdate(prevProps: ISideNavOverlayProps): void {
    // Update body overflow when open state changes
    if (prevProps.isOpen !== this.props.isOpen) {
      if (this.props.isOpen) {
        document.body.style.overflow = 'hidden';
      } else {
        document.body.style.overflow = '';
      }
    }

    // Re-setup handlers if open state changes
    if (prevProps.isOpen !== this.props.isOpen) {
      this.cleanupEventHandlers();
      this.setupEventHandlers();
    }

    if (prevProps.headerMenuItems !== this.props.headerMenuItems && this.props.headerMenuItems) {
      this.setState({ headerMenuItems: this.props.headerMenuItems });
    }
  }

  componentWillUnmount(): void {
    this.cleanupEventHandlers();
    document.body.style.overflow = '';
  }


  private setupEventHandlers(): void {
    if (!this.props.isOpen) return;

    // Click outside handler
    this.clickOutsideHandler = (e: MouseEvent) => {
      const target = e.target as HTMLElement;
      
      // Don't close if clicking inside the overlay
      if (this.containerRef.current?.contains(target)) {
        return;
      }

      // Close on backdrop click
      this.props.onClose();
    };

    // Escape key handler
    this.escapeHandler = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && this.props.isOpen) {
        this.props.onClose();
      }
    };

    // Add event listeners
    document.addEventListener('click', this.clickOutsideHandler, true);
    document.addEventListener('keydown', this.escapeHandler);
  }

  private cleanupEventHandlers(): void {
    if (this.clickOutsideHandler) {
      document.removeEventListener('click', this.clickOutsideHandler, true);
    }
    if (this.escapeHandler) {
      document.removeEventListener('keydown', this.escapeHandler);
    }
  }

  private handleNavLinkClick = (e: React.MouseEvent): void => {
    const target = e.target as HTMLElement;
    const link = target.closest('a') as HTMLAnchorElement | null;

    if (!link) {
      return;
    }

    const hrefRaw = (link.getAttribute('href') || '').trim();
    const href = normalizeUrlSlashes(hrefRaw);
    if (!href || href === '#' || href.toLowerCase().startsWith('javascript:')) {
      return;
    }

    console.log('[SideNavOverlay] 🔗 Link clicked, closing menu');
    this.props.onClose();
  };

  private async loadHeaderMenu(): Promise<void> {
    if (!this.props.spHttpClient || !this.props.rootEnglishUrl) {
      return;
    }

    const svc = new HeaderMenuSideNavService(this.props.spHttpClient, this.props.rootEnglishUrl);
    const tree = await svc.getMenuTree();
    this.setState({ headerMenuItems: tree });
  }

  render(): React.ReactElement | null {
    if (!this.state.mounted) return null;

    return ReactDOM.createPortal(
      <div
        ref={this.containerRef}
        className="dh-sidenav-overlay-container"
        style={{
          position: 'fixed',
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          zIndex: 10000,
          pointerEvents: this.props.isOpen ? 'auto' : 'none',
          visibility: this.props.isOpen ? 'visible' : 'hidden',
          transition: 'visibility 0.3s ease'
        }}
      >
        {/* Backdrop */}
        <div
          className="dh-sidenav-backdrop"
          style={{
            position: 'absolute',
            top: 0,
            left: 0,
            right: 0,
            bottom: 0,
            backgroundColor: 'rgba(0, 0, 0, 0.5)',
            opacity: this.props.isOpen ? 1 : 0,
            transition: 'opacity 0.3s ease'
          }}
          onClick={this.props.onClose}
        />

        {/* Side Navigation Panel */}
        <div
          className="dh-sidenav-panel"
          style={{
            position: 'absolute',
            top: 0,
            left: 0,
            width: '365px',
            height: '100%',
            backgroundColor: '#ffffff',
            boxShadow: '2px 0 8px rgba(0, 0, 0, 0.15)',
            transform: this.props.isOpen ? 'translateX(0)' : 'translateX(-100%)',
            transition: 'transform 0.3s ease',
            overflowY: 'auto',
            pointerEvents: 'auto'
          }}
          onClick={this.handleNavLinkClick}
        >
          {/* Close Button */}
          <button
            type="button"
            className="dh-sidenav-close-button"
            onClick={this.props.onClose}
            style={{
              position: 'absolute',
              top: '16px',
              right: this.props.isArabic ? 'auto' : '16px',
              left: this.props.isArabic ? '16px' : 'auto',
              width: '32px',
              height: '32px',
              border: 'none',
              background: 'transparent',
              cursor: 'pointer',
              zIndex: 10001,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center'
            }}
            aria-label={this.props.isArabic ? 'إغلاق القائمة' : 'Close navigation'}
          >
            <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M18 6L6 18M6 6L18 18" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
            </svg>
          </button>

          {/* Navigation Content */}
          <div
            className="dh-sidenav-content"
            style={{
              padding: '16px 0',
              height: '100%',
              overflowY: 'auto'
            }}
          >
            <div className="dh-sidenav-mobile-only">
              <div className="dh-sidenav-top-sections">
                

                <HeaderMenuSideNav
                  items={this.state.headerMenuItems}
                  isArabic={this.props.isArabic}
                  onLinkClick={this.props.onClose}
                />

                {!!this.props.workspaceTitle && (
                  <div className="dh-sidenav-workspace-title">
                    {this.props.workspaceUrl ? (
                      <a href={normalizeUrlSlashes(this.props.workspaceUrl)} data-interception="off">{this.props.workspaceTitle}</a>
                    ) : (
                      <span>{this.props.workspaceTitle}</span>
                    )}
                  </div>
                )}
                
              </div>
            </div>

            {!this.props.isRootHomeMode && (
              <SideMenu 
                items={this.props.menuItems} 
                isArabic={this.props.isArabic}
                onLinkClick={this.props.onClose}
              />
            )}
          </div>
        </div>
      </div>,
      document.body
    );
  }
}
