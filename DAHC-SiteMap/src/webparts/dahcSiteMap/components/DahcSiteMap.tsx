import * as React from "react";
import styles from "./DahcSiteMap.module.scss";
import { IDahcSiteMapProps } from "./IDahcSiteMapProps";
import { HeaderMenuService } from "./services/HeaderMenuService";
import { getSP } from "../../pnpjsConfig";

interface ISitePage {
  Title: string;
  FileRef: string;
}

interface INavItem {
  title: string;
  url: string;
  children?: INavItem[];
  isExpanded?: boolean;
}

interface ISiteMapState {
  navItems: INavItem[];
  pages: ISitePage[];
}

export default class DahcSiteMap extends React.Component<IDahcSiteMapProps, ISiteMapState> {
  private menuService: HeaderMenuService;
  private targetSP: ReturnType<typeof getSP>;
  private targetSiteUrl: string;

  constructor(props: IDahcSiteMapProps) {
    super(props);

    this.targetSiteUrl = this.props.siteRoot && this.props.siteRoot.trim() !== ""
      ? `${this.props.context.pageContext.site.absoluteUrl}${this.props.siteRoot}`
      : this.props.context.pageContext.site.absoluteUrl;

    this.targetSP = getSP(this.props.context, this.props.siteRoot);

    this.menuService = new HeaderMenuService(
      this.targetSP,
      this.targetSiteUrl
    );

    this.state = {
      navItems: [],
      pages: []
    };
  }

  public async componentDidMount() {
    await this._loadHeaderMenu();
    await this._loadSitePages();
  }

  private async _loadHeaderMenu(): Promise<void> {
    try {
      const menuTree = await this.menuService.getMenuTree();

      // 1. Always filter out the Home page first
      let filtered = menuTree.filter(p => {
        const isHome = p.titleEN?.toLowerCase() === "home" || p.urlEN === "/";
        return !isHome;
      });

      // 2. Apply secondary filters if enabled
      if (this.props.hideEmptyLinks) {
        filtered = filtered.filter(p => p.urlEN && p.urlEN.trim() !== "");
      }

      // 3. Apply sorting
      if (this.props.sortByOrder) {
        filtered = filtered.sort((a, b) => a.order - b.order);
      }

      // 4. Keep your existing mapping implementation exactly as is
      const formattedNav = filtered.map(parent => ({
        title: parent.titleEN,
        url: parent.urlEN,
        isExpanded: false,
        children: parent.children?.map(child => ({
          title: child.titleEN,
          url: child.urlEN,
          isExpanded: false,
          children: child.subChildren?.map(sub => ({
            title: sub.titleEN,
            url: sub.urlEN
          })) || []
        })) || []
      }));

      this.setState({ navItems: formattedNav });
    } catch (err) {
      console.error("❌ Failed to load menu tree", err);
    }
  }
  private async _loadSitePages(): Promise<void> {
    try {
      const pageItems = await this.targetSP.web.lists
        .getByTitle("Site Pages")
        .items.select("Title", "FileRef", "PromotedState", "HideOnSiteMap")();

      const pages: ISitePage[] = pageItems
        .filter((p: any) => p.PromotedState !== 2 && p.HideOnSiteMap !== true)
        .map((p: any) => ({
          Title: p.Title,
          FileRef: p.FileRef
        }));

      this.setState({ pages });
    } catch (err) {
      console.error("Failed to load site pages", err);
      this.setState({ pages: [] });
    }
  }

  private toggleNavItem = (path: number[]): void => {
    this.setState((prevState): ISiteMapState => ({
      navItems: this.recursiveToggle(prevState.navItems, path),
      pages: prevState.pages
    }));
  };

  private recursiveToggle = (items: INavItem[], path: number[]): INavItem[] => {
    if (path.length === 0) return items;
    const [currentIndex, ...restPath] = path;

    return items.map((item, index) => {
      if (index === currentIndex) {
        if (restPath.length === 0) {
          return {
            ...item,
            isExpanded: !(item.isExpanded ?? false)
          };
        }
        return { ...item, children: item.children ? this.recursiveToggle(item.children, restPath) : undefined };
      }
      return item;
    });
  };

  private _renderNav = (items: INavItem[], level: number = 0, currentPath: number[] = []): React.ReactNode => {
    return (
      <ul className={styles.navList}>
        {items.map((item, i) => {
          const itemPath = [...currentPath, i];
          const hasChildren = item.children && item.children.length > 0;
          const isExpanded = item.isExpanded ?? true;

          return (
            <li key={i} className={styles.navItem}>
              <div
                className={styles.navHeader}
              >
                <a href={item.url} className={styles.siteMapLink}>{item.title}</a>
                {hasChildren && (
                  <div 
                    style={{ cursor: 'pointer', padding: '0 8px', display: 'flex', alignItems: 'center' }}
                    onClick={(e) => { e.stopPropagation(); this.toggleNavItem(itemPath); }}
                  >
                  <svg
                    className={`${styles.arrow} ${isExpanded ? styles.rotated : ''}`}
                    width="12"
                    height="8"
                    viewBox="0 0 12 8"
                    fill="none"
                    xmlns="http://www.w3.org/2000/svg"
                  >
                    <path fillRule="evenodd" clipRule="evenodd" d="M1.41 7.41L6 2.83L10.59 7.41L12 6L6 3.8147e-06L0 6L1.41 7.41Z" fill="#002F70" />
                  </svg>
                  </div>
                )}
              </div>
              {hasChildren && isExpanded && this._renderNav(item.children!, level + 1, itemPath)}
            </li>
          );
        })}
      </ul>
    );
  };

  public render(): React.ReactElement<IDahcSiteMapProps> {
    const { navItems, pages } = this.state;
    const headerTitle = this.props.CustomHeader || " Site Map";
    const { customCss } = this.props;
    return (
      <section className={styles.dahcSiteMap} >
        {customCss && <style dangerouslySetInnerHTML={{ __html: customCss }} />}

        < div className={styles.siteMapHeader} > {headerTitle}</div >
        <div className="row">
          <div className="col-lg-3">
            {this.props.showNavigation && (
              <div className={styles.section}>
                <h3 className={styles.sectionTitle}>Navigation</h3>
                {navItems.length > 0 ? this._renderNav(navItems) : <p>No navigation items.</p>}
              </div>
            )}
          </div>
          <div className="col-lg-9">
            {this.props.showPages && (
              <div className={styles.section}>
                {/* <h3 className={styles.sectionTitle}>Pages</h3> */}
                {pages.length > 0 ? (
                  <div className="row">
                    {pages.map((p, i) => (
                      <div key={i} className="col-lg-4">
                        <a href={p.FileRef}>{p.Title}</a>
                      </div>
                    ))}
                  </div>
                ) : (
                  <p>No pages found.</p>
                )}
              </div>
            )}
          </div>
        </div>
      </section >
    );
  }
}
