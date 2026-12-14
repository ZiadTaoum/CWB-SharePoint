// HeaderMenuService.ts
import { Log } from '@microsoft/sp-core-library';
import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { isExternalLink } from './LinkUtils';
// import { LoggerService } from './logService';

const LOG_SOURCE = 'HeaderMenuService';
const HEADER_MENU_LIST_TITLE = 'Header Menu';

/** ======== SharePoint row (flat) ======== */
export interface IHeaderMenuRow {
  Id: number;
  English_Title: string;
  Arabic_Title: string;
  English_Link: string;
  Arabic_Link: string;
  Order: number;
  Show: boolean;
  IsExternal: boolean;
  Level: 'Parent' | 'Child' | 'SubChild';  // NEW: 3-level hierarchy
  ParentId?: number; // lookup for Child items
  SubParentId?: number; // NEW: lookup for SubChild items
  ShowOnEnglish?: boolean;
  ShowOnArabic?: boolean;
  Icon?: string;  // NEW: Icon field from list (SVG file path)
  English_Description?: string;  // NEW: English description from list
  Arabic_Description?: string;  // NEW: Arabic description from list
}

/** ======== View model (tree) ======== */
export interface IHeaderMenuNode {
  id: number;
  titleEN: string;
  titleAR: string;
  urlEN: string;
  urlAR: string;
  isExternal: boolean;
  order: number;
  level: 'Parent' | 'Child' | 'SubChild';  // NEW: 3-level hierarchy
  children: IHeaderMenuNode[];
  subChildren?: IHeaderMenuNode[];  // NEW: for sub-children
  icon?: string;  // NEW: icon class
  descriptionEN?: string;  // NEW: English description
  descriptionAR?: string;  // NEW: Arabic description
}


/** ======== Service: fetch + build tree ======== */
export class HeaderMenuService {
  constructor(private sp: SPFI, private siteUrl: string) {
    this.siteUrl = (siteUrl || '').replace(/\/$/, '');
  }


  public async getMenuTree(): Promise<IHeaderMenuNode[]> {
    const list = HEADER_MENU_LIST_TITLE;

    // First try with new fields, then fallback to old fields
    const newSelect = [
      'Id',
      'English_Title', 'Arabic_Title',
      'English_Link', 'Arabic_Link',
      'Order0', 'Show', 'IsExternal',
      'Level',
      'Parent/Id', 'SubParentId/Id',
      'Icon', 'English_Description', 'Arabic_Description'
    ].join(',');

    const oldSelect = [
      'Id',
      'English_Title', 'Arabic_Title',
      'English_Link', 'Arabic_Link',
      'Order0', 'Show', 'IsExternal',
      'Parent/Id',
      'Icon', 'English_Description', 'Arabic_Description'
    ].join(',');

    try {
      const items = await this.sp.web.lists
        .getByTitle(list)
        .items.select(newSelect)
        .expand('Parent', 'SubParentId')
        .filter('Show eq 1')
        .orderBy('Order0', true)();

      const rows: IHeaderMenuRow[] = (items || []).map((r: any) => {
        const candidateLinks = [r.English_Link, r.Arabic_Link].filter(Boolean);
        const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

        const cleanLink = (link: string | undefined | null): string => {
          const trimmed = (link || '').trim();
          if (!trimmed || trimmed === '#' || trimmed === '/' || /^[#\\/\\s]*$/.test(trimmed)) {
            return '';
          }
          return trimmed;
        };

        return {
          Id: r.Id,
          English_Title: r.English_Title || '',
          Arabic_Title: r.Arabic_Title || '',
          English_Link: cleanLink(r.English_Link),
          Arabic_Link: cleanLink(r.Arabic_Link),
          Order: Number(r.Order0) || 0,
          Show: !!r.Show,
          IsExternal: isExternalFlag,
          Level: r.Level || 'Parent',
          ParentId: r?.Parent?.Id,
          SubParentId: r?.SubParentId?.Id,
          ShowOnEnglish: typeof r.ShowOnEnglish === 'boolean' ? r.ShowOnEnglish : undefined,
          ShowOnArabic: typeof r.ShowOnArabic === 'boolean' ? r.ShowOnArabic : undefined,
          Icon: r.Icon || '',
          English_Description: r.English_Description || '',
          Arabic_Description: r.Arabic_Description || ''
        };
      });

      return this._buildTree(rows);
    } catch (e) {
      console.warn('[HeaderMenuService] New PnP query failed, trying fallback fields...', e);

      try {
        const fallbackItems = await this.sp.web.lists
          .getByTitle(list)
          .items.select(oldSelect)
          .expand('Parent')
          .filter('Show eq 1')
          .orderBy('Order0', true)();

        return this._buildTreeFromOldData(fallbackItems || []);
      } catch (fallbackError) {
        Log.error(LOG_SOURCE, fallbackError as any);
        return [];
      }
    }
  }

  /** Turn a flat list into a 3-level parent/children/sub-children tree */
  private _buildTree(rows: IHeaderMenuRow[]): IHeaderMenuNode[] {
    // console.log('[HeaderMenuService] 🌳 Building tree from', rows.length, 'rows');

    const byId = new Map<number, IHeaderMenuNode>();
    const roots: IHeaderMenuNode[] = [];

    // Create all nodes
    rows.forEach(r => {
      const node = {
        id: r.Id,
        titleEN: r.English_Title,
        titleAR: r.Arabic_Title,
        urlEN: r.English_Link,
        urlAR: r.Arabic_Link,
        isExternal: r.IsExternal,
        order: r.Order,
        level: r.Level,
        children: [],
        subChildren: [],
        icon: r.Icon || '',  // Use icon from list only (SVG file path)
        descriptionEN: r.English_Description || '',  // Use description from list only
        descriptionAR: r.Arabic_Description || ''  // Use description from list only
      };

      byId.set(r.Id, node);
      // console.log(`[HeaderMenuService] 🏗️ Created node: ${r.English_Title} (Level: ${r.Level}) with icon: ${r.Icon || 'none'}`);
    });

    // Build relationships based on Level
    rows.forEach(r => {
      const node = byId.get(r.Id)!;

      // console.log(`[HeaderMenuService] 🔗 Processing relationship for: ${r.English_Title} (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId})`);

      if (r.Level === 'Child' && r.ParentId && byId.has(r.ParentId)) {
        // Child items go under Parent
        byId.get(r.ParentId)!.children.push(node);
        // console.log(`[HeaderMenuService] ✅ Added child "${r.English_Title}" to parent ID ${r.ParentId}`);
      }
      else if (r.Level === 'SubChild' && r.SubParentId && byId.has(r.SubParentId)) {
        // SubChild items go under Child (SubParent)
        byId.get(r.SubParentId)!.subChildren!.push(node);
        // console.log(`[HeaderMenuService] ✅ Added sub-child "${r.English_Title}" to sub-parent ID ${r.SubParentId}`);
      }
      else if (r.Level === 'Parent') {
        // Parent items are root level
        roots.push(node);
        // console.log(`[HeaderMenuService] ✅ Added root parent "${r.English_Title}"`);
      }
      else {
        // Skip orphan items that don't have proper Level or relationships
        console.warn(`[HeaderMenuService] ⚠️ Skipping orphan item [${r.Id}] "${r.English_Title}" (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId})`);
        Log.warn(LOG_SOURCE, `Skipping orphan item [${r.Id}] "${r.English_Title}" (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId}).`);
      }
    });

    // Sort all levels
    const sortFn = (a: IHeaderMenuNode, b: IHeaderMenuNode) =>
      (a.order - b.order) || a.titleEN.localeCompare(b.titleEN);

    roots.sort(sortFn);
    byId.forEach(n => {
      n.children.sort(sortFn);
      n.subChildren?.sort(sortFn);
    });

    // console.log('[HeaderMenuService] 🌳 Final tree structure:');
    // console.log(`[HeaderMenuService] 🌳 Root items: ${roots.length}`);
    // roots.forEach(root => {
    //   console.log(`[HeaderMenuService] 🌳 Root: ${root.titleEN} (${root.children.length} children)`);
    //   root.children.forEach(child => {
    //     console.log(`[HeaderMenuService] 🌳   Child: ${child.titleEN} (${child.subChildren?.length || 0} sub-children)`);
    //     child.subChildren?.forEach(subChild => {
    //       console.log(`[HeaderMenuService] 🌳     Sub-child: ${subChild.titleEN}`);
    //     });
    //   });
    // });

    return roots;
  }

  /** Fallback method for old data structure (2-level only) */
  private _buildTreeFromOldData(rawItems: any[]): IHeaderMenuNode[] {
    // console.log('[HeaderMenuService] 🔄 Building tree from old data structure');

    // Helper function to clean and validate links
    const cleanLink = (link: string | undefined | null): string => {
      const trimmed = (link || '').trim();
      // If link is empty, just '#', or only contains whitespace/special chars, treat as empty
      if (!trimmed || trimmed === '#' || trimmed === '/' || trimmed === '' || /^[#\/\s]*$/.test(trimmed)) {
        return '';
      }
      return trimmed;
    };

    const rows: IHeaderMenuRow[] = rawItems.map((r: any) => {
      const candidateLinks = [r.English_Link, r.Arabic_Link].filter(Boolean);
      const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

      return {
        Id: r.Id,
        English_Title: r.English_Title || '',
        Arabic_Title: r.Arabic_Title || '',
        English_Link: cleanLink(r.English_Link),
        Arabic_Link: cleanLink(r.Arabic_Link),
        Order: Number(r.Order0) || 0,
        Show: !!r.Show,
        IsExternal: isExternalFlag,
        Level: r.IsChild ? 'Child' : 'Parent', // Map old IsChild to new Level
        ParentId: r?.Parent?.Id,
        SubParentId: undefined, // No sub-parents in old structure
        ShowOnEnglish: undefined,
        ShowOnArabic: undefined,
        Icon: r.Icon || '',  // NEW: Icon field from list (SVG file path)
        English_Description: r.English_Description || '',  // NEW: English description from list
        Arabic_Description: r.Arabic_Description || ''  // NEW: Arabic description from list
      };
    });

    // console.log('[HeaderMenuService] 🔄 Mapped old data to new structure:', rows.length, 'items');

    // Use the existing tree builder
    return this._buildTree(rows);
  }
}



/** ======== Render helpers ======== */
function escapeHtml(text: string): string {
  if (!text) return '';
  return text.replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** consistent anchor builder */
function linkTag(href: string, text: string, isExternal: boolean, className: string) {
  const safeHref = escapeHtml(href || 'javascript:void(0)');
  const safeText = escapeHtml(text || '');
  const ext = isExternal ? ' target="_blank" rel="noopener noreferrer" data-interception="off"' : '';
  return `<a href="${safeHref}" class="${className} header-link" title="${safeText}"${ext}>${safeText}</a>`;
}

/** ✅ Getter لحساب base site URL بدون الحاجة إلى props */
export function baseSiteUrl(): string {
  const currentUrl =  window.location.href;

  try {
    const url = new URL(currentUrl);
    const pathSegments = url.pathname.split('/').filter(function(seg) { return seg.length > 0; });

    let langIndex = -1;
    for (let i = 0; i < pathSegments.length; i++) {
      const seg = pathSegments[i];
      if (typeof seg === "string" && 
         (seg.toLowerCase() === "english" || seg.toLowerCase() === "arabic")) {
        langIndex = i;
        break;
      }
    }

    const baseSegments =
      langIndex !== -1 ? pathSegments.slice(0, langIndex) : pathSegments;

    const basePath =
      baseSegments.length > 0 ? `/${baseSegments.join('/')}` : '';

    return `${url.origin}${basePath}`;
  } catch (error) {
    console.error('[baseSiteUrl] Error parsing URL:', error);
    return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
  }
}
/** Render a FULL <ul>…</ul> menu with 3-level hierarchy (use a DIV container) */
export function renderHeaderMenu(tree: IHeaderMenuNode[], container: HTMLElement) {
  // console.log('[HeaderMenuService] 🎨 Rendering menu with', tree.length, 'root items');
  // console.log('[HeaderMenuService] 🎨 Container element:', container);

  const html = [
    '<ul class="navbar-nav mb-2 mb-lg-0 d-flex flex-row">',
    ...tree.map(node => {
      // console.log(`[HeaderMenuService] 🎨 Rendering node: ${node.titleEN} (${node.children.length} children)`);

      if (node.children.length === 0) {
        // console.log(`[HeaderMenuService] 🎨 Simple link: ${node.titleEN}`);
        return `<li class="nav-item">
          ${linkTag(node.urlEN, node.titleEN, node.isExternal, 'nav-link hide-ar')}
          ${linkTag(node.urlAR, node.titleAR, node.isExternal, 'nav-link hide-en')}
        </li>`;
      }

      // Render children with sub-children support - limit to top 4 based on order for desktop
      const sortedChildren = [...node.children].sort((a, b) => a.order - b.order);
      const top4Children = sortedChildren.slice(0, 4);
  const enChildren = top4Children.map(child => {
        // console.log(`[HeaderMenuService] 🎨 Rendering child: ${child.titleEN} (${child.subChildren?.length || 0} sub-children)`);

        if (child.subChildren && child.subChildren.length > 0) {
          // console.log(`[HeaderMenuService] 🎨 Creating sub-dropdown for: ${child.titleEN}`);
          // Store sub-children data for hover functionality
          const subChildrenData = child.subChildren.map(subChild => ({
            titleEN: subChild.titleEN,
            titleAR: subChild.titleAR,
            urlEN: subChild.urlEN,
            urlAR: subChild.urlAR,
            isExternal: subChild.isExternal
          }));

          return `<li class="dropdown-item-with-sub" data-child-id="${child.id}" data-sub-children='${JSON.stringify(subChildrenData)}'>
            <details class="child-details" open>
              <summary class="dropdown-item child-summary">
                <div class="dropdown-item-content">
                  ${child.icon ? `<div class="dropdown-item-icon">
                    <img src="${child.icon}" alt="${child.titleEN}" class="menu-icon" />
                  </div>` : ''}
                  <div class="dropdown-item-text">
                    <div class="dropdown-item-title hide-ar">${escapeHtml(child.titleEN)}</div>
                    <div class="dropdown-item-title hide-en" dir="rtl">${escapeHtml(child.titleAR)}</div>
                    ${child.descriptionEN ? `<div class="dropdown-item-desc hide-ar">${escapeHtml(child.descriptionEN)}</div>` : ''}
                    ${child.descriptionAR ? `<div class="dropdown-item-desc hide-en" dir="rtl">${escapeHtml(child.descriptionAR)}</div>` : ''}
                  </div>
                  <div class="dropdown-item-arrow child-arrow">
                    <i class="fa fa-chevron-right hide-ar"></i>
                    <i class="fa fa-chevron-left hide-en"></i>
                  </div>
                </div>
              </summary>
              <div class="child-subcontent">
                <p class="child-sub-placeholder">Click to view sub-items</p>
              </div>
            </details>
          </li>`;
        } else {
          // console.log(`[HeaderMenuService] 🎨 Simple child link: ${child.titleEN}`);
          return `<li>${linkTag(child.urlEN, child.titleEN, child.isExternal, 'dropdown-item hide-ar')}</li>`;
        }
      }).join('');

      // Similar for Arabic - use the same top 4 children
      const arChildren = top4Children.map(child => {
        if (child.subChildren && child.subChildren.length > 0) {
          // Store sub-children data for hover functionality
          const subChildrenData = child.subChildren.map(subChild => ({
            titleEN: subChild.titleEN,
            titleAR: subChild.titleAR,
            urlEN: subChild.urlEN,
            urlAR: subChild.urlAR,
            isExternal: subChild.isExternal
          }));

          return `<li class="dropdown-item-with-sub" data-child-id="${child.id}" data-sub-children='${JSON.stringify(subChildrenData)}'>
            <details class="child-details" open>
              <summary class="dropdown-item child-summary">
                <div class="dropdown-item-content">
                  ${child.icon ? `<div class="dropdown-item-icon">
                    <img src="${child.icon}" alt="${child.titleEN}" class="menu-icon" />
                  </div>` : ''}
                  <div class="dropdown-item-text">
                    <div class="dropdown-item-title hide-ar">${escapeHtml(child.titleEN)}</div>
                    <div class="dropdown-item-title hide-en" dir="rtl">${escapeHtml(child.titleAR)}</div>
                    ${child.descriptionEN ? `<div class="dropdown-item-desc hide-ar">${escapeHtml(child.descriptionEN)}</div>` : ''}
                    ${child.descriptionAR ? `<div class="dropdown-item-desc hide-en" dir="rtl">${escapeHtml(child.descriptionAR)}</div>` : ''}
                  </div>
                  <div class="dropdown-item-arrow child-arrow">
                    <i class="fa fa-chevron-right hide-ar"></i>
                    <i class="fa fa-chevron-left hide-en"></i>
                  </div>
                </div>
              </summary>
              <div class="child-subcontent">
                <p class="child-sub-placeholder">Click to view sub-items</p>
              </div>
            </details>
          </li>`;
        } else {
          return `<li>${linkTag(child.urlAR, child.titleAR, child.isExternal, 'dropdown-item hide-en')}</li>`;
        }
      }).join('');

      // Mobile-specific children rendering (single column with scrollable sub-menu)
      const mobileChildren = sortedChildren.map(child => {
        if (child.subChildren && child.subChildren.length > 0) {
          // Store sub-children data for mobile functionality
          const subChildrenData = child.subChildren.map(subChild => ({
            titleEN: subChild.titleEN,
            titleAR: subChild.titleAR,
            urlEN: subChild.urlEN,
            urlAR: subChild.urlAR,
            isExternal: subChild.isExternal
          }));

          return `<li class="mobile-dropdown-item-with-sub" data-sub-children='${JSON.stringify(subChildrenData)}'>
            <div class="mobile-dropdown-item">
              <div class="mobile-dropdown-item-content">
                ${child.icon ? `<div class="mobile-dropdown-item-icon">
                  <img src="${child.icon}" alt="${child.titleEN}" class="mobile-menu-icon" />
                </div>` : ''}
                <div class="mobile-dropdown-item-text">
                  <div class="mobile-dropdown-item-title hide-ar">${escapeHtml(child.titleEN)}</div>
                  <div class="mobile-dropdown-item-title hide-en" dir="rtl">${escapeHtml(child.titleAR)}</div>
                  ${child.descriptionEN ? `<div class="mobile-dropdown-item-desc hide-ar">${escapeHtml(child.descriptionEN)}</div>` : ''}
                  ${child.descriptionAR ? `<div class="mobile-dropdown-item-desc hide-en" dir="rtl">${escapeHtml(child.descriptionAR)}</div>` : ''}
                </div>
                <div class="mobile-dropdown-item-arrow">
                  <i class="fa fa-chevron-right hide-ar"></i>
                  <i class="fa fa-chevron-left hide-en"></i>
                </div>
              </div>
            </div>
          </li>`;
        } else {
          return `<li class="mobile-dropdown-item-simple">
            <div class="mobile-dropdown-item">
              <div class="mobile-dropdown-item-content">
                ${child.icon ? `<div class="mobile-dropdown-item-icon">
                  <img src="${child.icon}" alt="${child.titleEN}" class="mobile-menu-icon" />
                </div>` : ''}
                <div class="mobile-dropdown-item-text">
                  <a href="${child.urlEN}" class="mobile-dropdown-link hide-ar" data-interception="off">${escapeHtml(child.titleEN)}</a>
                  <a href="${child.urlAR}" class="mobile-dropdown-link hide-en" data-interception="off" dir="rtl">${escapeHtml(child.titleAR)}</a>
                  ${child.descriptionEN ? `<div class="mobile-dropdown-item-desc hide-ar">${escapeHtml(child.descriptionEN)}</div>` : ''}
                  ${child.descriptionAR ? `<div class="mobile-dropdown-item-desc hide-en" dir="rtl">${escapeHtml(child.descriptionAR)}</div>` : ''}
                </div>
              </div>
            </div>
          </li>`;
        }
      }).join('');

      return `<li class="nav-item position-relative">
        <details class="nojs-dropdown">
          <summary class="nav-link d-inline-flex align-items-center">
            <span class="hide-ar fw-normal">${escapeHtml(node.titleEN)}</span>
            <span class="hide-en fw-normal" dir="rtl">${escapeHtml(node.titleAR)}</span>
            <i class="fa fa-chevron-down" style="margin-inline-start:1rem;"></i>
          </summary>
          <div class="dropdown-menu header-mega-dropdown">
            <div class="header-dropdown-content dropdown-custom-cont container">
              <div class="header-dropdown-wrapper">
                <div class="header-dropdown-left-column">
                  <ul class="header-menu-children hide-ar">${enChildren}</ul>
                  <ul class="header-menu-children-ar hide-en" dir="rtl">${arChildren}</ul>
                </div>
                <div class="header-dropdown-right-column">
                  <div class="header-sub-children-content">
                    <p class="header-sub-children-placeholder">Select a category to view options</p>
                  </div>
                </div>
              </div>
            </div>
            <!-- Mobile single column layout -->
            <div class="header-dropdown-mobile-content container">
              <ul class="header-mobile-children">${mobileChildren}</ul>
            </div>
          </div>
        </details>
      </li>`;
    }),
    '</ul>'
  ].join('');

  // console.log('[HeaderMenuService] 🎨 Final HTML length:', html.length);
  // console.log('[HeaderMenuService] 🎨 Setting innerHTML on container');
  // console.log('[HeaderMenuService] 🎨 Generated HTML preview:', html.substring(0, 500) + '...');

  container.innerHTML = html;

  /* setupChildToggles(container); // TODO: Add function */

  // DISABLED HOVER - CLICK ONLY
  // Add event listeners for desktop sub-dropdown hover functionality (DISABLED per user request)
  /*
  const subDropdownItems = container.querySelectorAll('.dropdown-item-with-sub');
  subDropdownItems.forEach(item => {
    item.addEventListener('mouseenter', () => { ... });
    item.addEventListener('mouseleave', () => { ... });
  });
  */

  // Add event listeners for mobile sub-dropdown functionality
  const mobileSubDropdownItems = container.querySelectorAll('.mobile-dropdown-item-with-sub');
  mobileSubDropdownItems.forEach(item => {
    const childTitle = item.querySelector('.mobile-dropdown-item-title')?.textContent?.trim();
    // console.log('[HeaderMenuService] 📱 Setting up mobile interaction for:', childTitle);

    item.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();

      // Find the mega dropdown container
      const megaDropdown = item.closest('.header-mega-dropdown');
      if (megaDropdown) {
        const mobileContent = megaDropdown.querySelector('.header-dropdown-mobile-content') as HTMLElement;
        if (mobileContent) {
          // Get the sub-children data from the data attribute
          const subChildrenData = item.getAttribute('data-sub-children');
          if (subChildrenData) {
            try {
              const subChildren = JSON.parse(subChildrenData);
              // console.log('[HeaderMenuService] 📱 Mobile sub-children count:', subChildren.length);

              // Show first 10 items, then "View All" button (mobile-specific: 10+ items)
              const displayItems = subChildren.slice(0, 10);
              const showViewAll = subChildren.length > 10;

              const subChildrenHtml = displayItems.map((subChild: any) => {
                const urlEN = (subChild.urlEN && subChild.urlEN.trim()) || '#';
                const urlAR = (subChild.urlAR && subChild.urlAR.trim()) || '#';
                return `<div class="mobile-sub-child-item">
                  <a href="${urlEN}" class="mobile-sub-child-link hide-ar" data-interception="off">${escapeHtml(subChild.titleEN)}</a>
                  <a href="${urlAR}" class="mobile-sub-child-link hide-en" data-interception="off" dir="rtl">${escapeHtml(subChild.titleAR)}</a>
                </div>`;
              }).join('');

              const viewAllButton = showViewAll ? `
                <div class="mobile-view-all-section">
                  <a href="#" class="header-view-all-btn mobile-view-all-btn" data-interception="off">
                    <span class="hide-ar">View All <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow"></span>
                    <span class="hide-en" dir="rtl">عرض الكل <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow arrow-flipped"></span>
                  </a>
                </div>
              ` : '';

              // Create the mobile sub-menu overlay
              const mobileSubMenu = document.createElement('div');
              mobileSubMenu.className = 'mobile-sub-menu-overlay';
              mobileSubMenu.innerHTML = `
                <div class="mobile-sub-menu-header">
                  <button class="mobile-sub-menu-back-btn">
                    <i class="fa fa-chevron-left hide-ar"></i>
                    <i class="fa fa-chevron-right hide-en"></i>
                  </button>
                  <h3 class="mobile-sub-menu-title">
                    <span class="hide-ar">${escapeHtml(childTitle || '')}</span>
                    <span class="hide-en" dir="rtl">${escapeHtml(childTitle || '')}</span>
                  </h3>
                </div>
                <div class="mobile-sub-menu-content">
                  <div class="mobile-sub-children-list">${subChildrenHtml}</div>
                  ${viewAllButton}
                </div>
              `;

              // Hide the main mobile content and show sub-menu
              mobileContent.style.display = 'none';
              megaDropdown.appendChild(mobileSubMenu);

              // Add back button functionality
              const backBtn = mobileSubMenu.querySelector('.mobile-sub-menu-back-btn') as HTMLElement;
              if (backBtn) {
                backBtn.addEventListener('click', (e) => {
                  e.preventDefault();
                  e.stopPropagation();

                  // Remove the sub-menu overlay and show the main mobile content again
                  mobileSubMenu.remove();
                  mobileContent.style.display = 'block';
                });
              }

              // Add view all button functionality
              const viewAllBtn = mobileSubMenu.querySelector('.header-view-all-btn') as HTMLElement;
              if (viewAllBtn && showViewAll) {
                viewAllBtn.addEventListener('click', (e) => {
                  e.preventDefault();
                  e.stopPropagation();

                  // Show all items instead of just 10
                  const allSubChildrenHtml = subChildren.map((subChild: any) => {
                    return `<div class="mobile-sub-child-item">
                      <a href="${subChild.urlEN}" class="mobile-sub-child-link hide-ar" data-interception="off">${escapeHtml(subChild.titleEN)}</a>
                      <a href="${subChild.urlAR}" class="mobile-sub-child-link hide-en" data-interception="off" dir="rtl">${escapeHtml(subChild.titleAR)}</a>
                    </div>`;
                  }).join('');

                  const subMenuContent = mobileSubMenu.querySelector('.mobile-sub-menu-content') as HTMLElement;
                  if (subMenuContent) {
                    subMenuContent.innerHTML = `
                      <div class="mobile-sub-children-list">${allSubChildrenHtml}</div>
                    `;
                  }
                });
              }

            } catch (error) {
              console.error('[HeaderMenuService] Error parsing mobile sub-children data:', error);
            }
          }
        }
      }
    });
  });

  // Add hover listeners to dropdown menus to maintain parent active state
  const dropdownMenus = container.querySelectorAll('.header-mega-dropdown');
  dropdownMenus.forEach(dropdown => {
    const parentNavItem = dropdown.closest('.nav-item');

    dropdown.addEventListener('mouseenter', () => {
      if (parentNavItem) {
        parentNavItem.classList.add('active');
      }
    });

    dropdown.addEventListener('mouseleave', () => {
      // When leaving the entire dropdown, restore proper active state after a delay
      setTimeout(() => {
        if (parentNavItem && !parentNavItem.matches(':hover') && !dropdown.matches(':hover')) {
          highlightActiveMenuItemUpdated(container);
        }
      }, 100);
    });
  });

  // console.log('[HeaderMenuService] 🎨 Menu rendered successfully');
  // console.log('[HeaderMenuService] 🎨 Container children count:', container.children.length);
  // console.log('[HeaderMenuService] 🎨 Container innerHTML length:', container.innerHTML.length);

  // Debug: Check if elements are visible
  const navItems = container.querySelectorAll('.nav-item');
  // const navLinks = container.querySelectorAll('.nav-link');
  // const dropdownMenus = container.querySelectorAll('.dropdown-menu');
  // const subDropdowns = container.querySelectorAll('.sub-dropdown');
  const subDropdownMenus = container.querySelectorAll('.sub-dropdown-menu');
  // const subDropdownItemElements = container.querySelectorAll('.sub-dropdown-item');

  // console.log('[HeaderMenuService] 🔍 Debug - Found elements:');
  // console.log('[HeaderMenuService] 🔍 - Nav items:', navItems.length);
  // console.log('[HeaderMenuService] 🔍 - Nav links:', navLinks.length);
  // console.log('[HeaderMenuService] 🔍 - Dropdown menus:', dropdownMenus.length);
  // console.log('[HeaderMenuService] 🔍 - Sub-dropdowns:', subDropdowns.length);
  // console.log('[HeaderMenuService] 🔍 - Sub-dropdown menus:', subDropdownMenus.length);
  // console.log('[HeaderMenuService] 🔍 - Sub-dropdown items:', subDropdownItems.length);

  // Check computed styles
  if (navItems.length > 0) {
    // const firstNavItem = navItems[0] as HTMLElement;
    // const computedStyle = window.getComputedStyle(firstNavItem);
    // console.log('[HeaderMenuService] 🔍 First nav item styles:');
    // console.log('[HeaderMenuService] 🔍 - display:', computedStyle.display);
    // console.log('[HeaderMenuService] 🔍 - visibility:', computedStyle.visibility);
    // console.log('[HeaderMenuService] 🔍 - opacity:', computedStyle.opacity);
    // console.log('[HeaderMenuService] 🔍 - position:', computedStyle.position);
    // console.log('[HeaderMenuService] 🔍 - z-index:', computedStyle.zIndex);
  }

  // Check sub-dropdown styles
  if (subDropdownMenus.length > 0) {
    // const firstSubMenu = subDropdownMenus[0] as HTMLElement;
    // const computedStyle = window.getComputedStyle(firstSubMenu);
    // console.log('[HeaderMenuService] 🔍 First sub-dropdown menu styles:');
    // console.log('[HeaderMenuService] 🔍 - display:', computedStyle.display);
    // console.log('[HeaderMenuService] 🔍 - visibility:', computedStyle.visibility);
    // console.log('[HeaderMenuService] 🔍 - opacity:', computedStyle.opacity);
    // console.log('[HeaderMenuService] 🔍 - position:', computedStyle.position);
    // console.log('[HeaderMenuService] 🔍 - z-index:', computedStyle.zIndex);
    // console.log('[HeaderMenuService] 🔍 - left:', computedStyle.left);
    // console.log('[HeaderMenuService] 🔍 - top:', computedStyle.top);
  }

  // Log the actual HTML structure for debugging
  // console.log('[HeaderMenuService] 🔍 Full HTML structure:', container.innerHTML);

  // Add active menu item detection after rendering
  setTimeout(() => {
    highlightActiveMenuItemUpdated(container);
    addClickHandlers(container);
  }, 100);
}

/** Render ONLY <li>…</li> items (use an existing <ul> as container) so i'm not using it currently [look at nav menu items div in header]*/
export function renderHeaderMenuIntoUl(tree: IHeaderMenuNode[], ul: HTMLUListElement) {
  const liHtml = tree.map(node => {
    if (node.children.length === 0) {
      return `<li class="nav-item">
        ${linkTag(node.urlEN, node.titleEN, node.isExternal, 'nav-link hide-ar')}
        ${linkTag(node.urlAR, node.titleAR, node.isExternal, 'nav-link hide-en')}
      </li>`;
    }

    const enChildren = node.children.map(ch =>
      `<li>${linkTag(ch.urlEN, ch.titleEN, ch.isExternal, 'dropdown-item hide-ar')}</li>`
    ).join('');

    const arChildren = node.children.map(ch =>
      `<li>${linkTag(ch.urlAR, ch.titleAR, ch.isExternal, 'dropdown-item hide-en')}</li>`
    ).join('');

    return `<li class="nav-item position-relative">
      <details class="nojs-dropdown">
        <summary class="nav-link d-inline-block hide-ar">${escapeHtml(node.titleEN)} <i class="fa fa-chevron-down" style="margin-left:1rem;"></i></summary>
        <ul class="dropdown-menu nav-sub-menu hide-ar">${enChildren}</ul>
        <summary class="nav-link d-inline-block hide-en" dir="rtl">${escapeHtml(node.titleAR)} <i class="fa fa-chevron-down" style="margin-right:1rem;"></i></summary>
        <ul class="dropdown-menu nav-sub-menu-ar hide-en">${arChildren}</ul>
      </details>
    </li>`;
  }).join('');

  ul.innerHTML = liHtml;
}

/**
 * Simple active menu item highlighting - Parent items only (SharePoint optimized)
 */
export function highlightActiveMenuItemUpdated(container: HTMLElement): void {
  const currentUrl = window.location.href;
  const currentPath = window.location.pathname;

  console.log(`[HeaderMenuService] 🔍 Current URL: ${currentUrl}`);
  console.log(`[HeaderMenuService] 🔍 Current Path: ${currentPath}`);

  // Remove any existing active classes
  container.querySelectorAll('.nav-item.active').forEach(el => {
    el.classList.remove('active');
  });

  // Find all parent nav items
  const navItems = container.querySelectorAll('.nav-item');
  console.log(`[HeaderMenuService] 🔍 Found ${navItems.length} nav items`);

  navItems.forEach((navItem, index) => {
    const navLink = navItem.querySelector('.nav-link');
    if (!navLink) return;

    const href = navLink.getAttribute('href');
    const linkText = navLink.textContent?.trim();

    console.log(`[HeaderMenuService] 🔍 Menu ${index + 1}: "${linkText}" -> ${href}`);

    // Check if this nav item has dropdown children
    const dropdownItems = navItem.querySelectorAll('.dropdown-item a, .header-sub-child-link');
    let hasActiveChild = false;

    // Check dropdown children for matches
    dropdownItems.forEach(dropdownLink => {
      const dropdownHref = dropdownLink.getAttribute('href');
      if (dropdownHref && (dropdownHref.toLowerCase() === currentUrl.toLowerCase() || dropdownHref.toLowerCase() === currentPath.toLowerCase())) {
        hasActiveChild = true;
        console.log(`[HeaderMenuService] 🎯 Found active child in dropdown: ${dropdownLink.textContent?.trim()}`);
      }
    });

    // If this nav item has an active child, highlight the parent
    if (hasActiveChild) {
      navItem.classList.add('active');
      console.log(`[HeaderMenuService] 🎯 Highlighting parent dropdown: ${linkText}`);
      return; // Stop after finding the first match
    }

    // Check direct URL match for this nav item
    if (href && href !== '#' && href !== 'javascript:void(0)') {
      if (href.toLowerCase() === currentUrl.toLowerCase() || href.toLowerCase() === currentPath.toLowerCase()) {
        navItem.classList.add('active');
        console.log(`[HeaderMenuService] 🎯 MATCH! Active menu: ${linkText} (URL: ${href})`);
        return; // Stop after finding the first match
      }
    }
  });

  console.log(`[HeaderMenuService] ⚠️ No exact match found`);
}

/**
 * Adds click handlers to menu items for immediate active state changes
 */
export function addClickHandlers(container: HTMLElement): void {
  const navItems = container.querySelectorAll('.nav-item');

  navItems.forEach(navItem => {
    const navLink = navItem.querySelector('.nav-link');
    if (!navLink) return;

    // Add click handler to nav link
    navLink.addEventListener('click', (e) => {
      // Remove active class from all nav items
      container.querySelectorAll('.nav-item.active').forEach(el => {
        el.classList.remove('active');
      });

      // Add active class to clicked nav item
      navItem.classList.add('active');

      const linkText = navLink.textContent?.trim();
      console.log(`[HeaderMenuService] 🖱️ Clicked menu: ${linkText}`);
    });

    // Handle dropdown summary clicks and dropdown state changes
    const dropdownSummary = navItem.querySelector('details summary');
    const detailsElement = navItem.querySelector('details');

    if (dropdownSummary && detailsElement) {
      dropdownSummary.addEventListener('click', (e) => {
        // Remove active class from all nav items
        container.querySelectorAll('.nav-item.active').forEach(el => {
          el.classList.remove('active');
        });

        // Add active class to clicked nav item
        navItem.classList.add('active');

        const linkText = navLink.textContent?.trim();
        console.log(`[HeaderMenuService] 🖱️ Clicked dropdown: ${linkText}`);
      });

      // Listen for dropdown close events
      detailsElement.addEventListener('toggle', (e) => {
        const target = e.target as HTMLDetailsElement;

        if (!target.open) {
          // Dropdown is closing - restore active state to parent nav item
          setTimeout(() => {
            // Check if we're still hovering over the nav item
            if (!navItem.matches(':hover')) {
              // Re-run the active menu detection to restore proper active state
              highlightActiveMenuItemUpdated(container);
            }
          }, 100);
        }
      });
    }

    // Handle dropdown item clicks to maintain parent active state
    const dropdownItems = navItem.querySelectorAll('.dropdown-item a, .header-sub-child-link');
    dropdownItems.forEach(dropdownItem => {
      dropdownItem.addEventListener('click', (e) => {
        // Keep the parent nav item active
        container.querySelectorAll('.nav-item.active').forEach(el => {
          el.classList.remove('active');
        });
        navItem.classList.add('active');

        const dropdownText = dropdownItem.textContent?.trim();
        const parentText = navLink.textContent?.trim();
        console.log(`[HeaderMenuService] 🖱️ Clicked dropdown item: ${dropdownText} in ${parentText}`);
      });
    });
  });
}

/**
 * Highlights the active menu item based on current page URL
 */
export function highlightActiveMenuItem(container: HTMLElement): void {
  const currentPath = window.location.pathname;

  // Remove any existing active classes
  container.querySelectorAll('.nav-item.active').forEach(el => {
    el.classList.remove('active');
  });

  // Find all parent nav items
  const navItems = container.querySelectorAll('.nav-item');

  navItems.forEach(navItem => {
    const navLink = navItem.querySelector('.nav-link');
    if (!navLink) return;

    const href = navLink.getAttribute('href');
    if (!href || href === '#' || href === 'javascript:void(0)') return;

    // Simple check: if currentPath contains href or vice versa (using indexOf for ES5 compatibility)
    if (currentPath.indexOf(href) !== -1 || href.indexOf(currentPath) !== -1) {
      navItem.classList.add('active');
      console.log(`[HeaderMenuService] �� Active menu: ${navLink.textContent?.trim()}`);
      return; // Stop after finding the first match
    }

  });
}
