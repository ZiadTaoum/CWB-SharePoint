// HeaderMenuService.ts
import { SPHttpClient } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { isExternalLink } from './LinkUtils';
import { LoggerService } from './logService';

const LOG_SOURCE = 'HeaderMenuService';
const HEADER_MENU_LIST_TITLE = 'Header Menu';

/** ======== SharePoint row (flat) ======== */
export interface IHeaderMenuRow {
  Id: number;
  Title: string;
  Arabic_Title: string;
  Link: string;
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
  Description?: string;  // NEW: description from list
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

interface IRestCollection<T> {
  value?: T[];
  d?: {
    results?: T[];
    __next?: string;
  };
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
}

interface IRoleAssignment {
  Member?: { Id?: number };
  RoleDefinitionBindings?: Array<{ Name?: string }> | { results?: Array<{ Name?: string }> };
}


/** ======== Service: fetch + build tree ======== */
export class HeaderMenuService {
  constructor(private spHttpClient: SPHttpClient, private siteUrl: string) {
    this.siteUrl = (siteUrl || '').replace(/\/$/, '');
  }

  public async hasDashboardPermission(siteUrls: string[] = [this.siteUrl]): Promise<boolean> {
    const permittedRoleNames = new Set(['full control', 'contribute', 'approvers', 'edit']);

    for (const siteUrl of siteUrls) {
      try {
        if (await this._hasDashboardPermissionOnWeb(siteUrl, permittedRoleNames)) {
          return true;
        }
      } catch (error) {
        await LoggerService.logError(error, `${LOG_SOURCE} - ${siteUrl}`);
        Log.error(LOG_SOURCE, error instanceof Error ? error : new Error(String(error)));
      }
    }

    return false;
  }

  private async _hasDashboardPermissionOnWeb(
    siteUrl: string,
    permittedRoleNames: Set<string>
  ): Promise<boolean> {
    const webApiUrl = `${siteUrl.replace(/\/$/, '')}/_api/web`;
    const currentUser = await this._getJson(
      `${webApiUrl}/currentuser?$select=Id,IsSiteAdmin,Groups/Id&$expand=Groups`
    );
    const user = currentUser.d || currentUser;
    if (user.IsSiteAdmin === true) {
      return true;
    }

    const principalIds = new Set<number>([Number(user.Id)]);
    const groups = user.Groups?.results || user.Groups || [];
    groups.forEach((group: { Id?: number }) => {
      if (group.Id !== undefined) {
        principalIds.add(Number(group.Id));
      }
    });

    if (await this._hasPermittedRole(`${webApiUrl}/RoleAssignments`, principalIds, permittedRoleNames)) {
      return true;
    }

    const lists = await this._getCollection<{ Id: string; HasUniqueRoleAssignments: boolean }>(
      `${webApiUrl}/lists?$select=Id,HasUniqueRoleAssignments`
    );
    const securedLists = lists.filter(list => list.HasUniqueRoleAssignments);
    console.log(`[HeaderMenuService] 🔐 Found ${securedLists.length} secured lists in ${securedLists}`);
    for (let i = 0; i < securedLists.length; i += 8) {
      console.log(`i is ${i}`);
      console.log('arrays is : ', securedLists.slice(i, i + 8));
      const foundPermission = await Promise.all(
        securedLists.slice(i, i + 8).map(async list => {
          try {
            return await this._hasPermittedRole(
              `${webApiUrl}/lists(guid'${list.Id}')/RoleAssignments`,
              principalIds,
              permittedRoleNames
            );
          }
          catch (error) {
            return false;
          }
        }
        )
      );
      if (foundPermission.some(Boolean)) {
        return true;
      }
    }

    return false;
  }

  private async _hasPermittedRole(
    assignmentsUrl: string,
    principalIds: Set<number>,
    permittedRoleNames: Set<string>
  ): Promise<boolean> {
    const expandedAssignmentsUrl = `${assignmentsUrl}?$select=Member/Id,RoleDefinitionBindings/Name` +
      '&$expand=Member,RoleDefinitionBindings';
    const assignments = await this._getCollection<IRoleAssignment>(expandedAssignmentsUrl);
    return assignments.some(assignment => {
      const memberId = Number(assignment.Member?.Id);
      if (!principalIds.has(memberId)) {
        return false;
      }

      const bindings = assignment.RoleDefinitionBindings;
      const roleBindings = Array.isArray(bindings) ? bindings : bindings?.results || [];
      return roleBindings.some(binding =>
        permittedRoleNames.has((binding.Name || '').trim().toLowerCase())
      );
    });
  }

  private async _getCollection<T>(url: string): Promise<T[]> {
    const items: T[] = [];
    let nextUrl: string | undefined = url;

    while (nextUrl) {
      const response = await this._getJson(nextUrl) as IRestCollection<T>;
      if (response.d) {
        items.push(...(response.d.results || []));
        nextUrl = response.d.__next;
      } else {
        items.push(...(response.value || []));
        nextUrl = response['@odata.nextLink'] || response['odata.nextLink'];
      }
    }

    return items;
  }

  private async _getJson(url: string): Promise<any> {
    const response = await this.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`SharePoint permission request failed (${response.status} ${response.statusText}): ${url}`);
    }
    return response.json();
  }

  public async getMenuTree(simpleMode: boolean = false): Promise<IHeaderMenuNode[]> {
    const list = HEADER_MENU_LIST_TITLE;

    // First try with new fields, then fallback to old fields
    const newSelect = [
      'Id',
      'Title', 'Arabic_Title',
      'Link', 'Arabic_Link',
      'Order0', 'Show', 'IsExternal',
      'Level',
      'Parent/Id', 'SubParentId/Id',
      'Icon', 'Description', 'Arabic_Description'
    ].join(',');

    const oldSelect = [
      'Id',
      'Title', 'Arabic_Title',
      'Link', 'Arabic_Link',
      'Order0', 'Show', 'IsExternal',
      'Parent/Id',
      'Icon', 'Description', 'Arabic_Description'
    ].join(',');

    // Try new API first
    let url = `${this.siteUrl}/_api/web/lists/getByTitle('${list}')/items` +
      `?$select=${newSelect}&$expand=Parent,SubParentId&$filter=Show eq 1&$orderby=Order0 asc`;

    // console.log('[HeaderMenuService] 🔍 Trying new API with 3-level fields:', url);

    try {
      const res = await this.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const json = await res.json();

      // console.log('[HeaderMenuService] 📊 Raw API response:', json);
      // console.log('[HeaderMenuService] 📊 Response status:', res.status);
      // console.log('[HeaderMenuService] 📊 Response ok:', res.ok);

      if (json.error) {
        // console.error('[HeaderMenuService] ❌ New API failed, trying fallback...');
        // console.error('[HeaderMenuService] ❌ API Error:', json.error);

        // Fallback to old API
        const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${list}')/items` +
          `?$select=${oldSelect}&$expand=Parent&$filter=Show eq 1&$orderby=Order0 asc`;

        // console.log('[HeaderMenuService] 🔄 Trying fallback API:', fallbackUrl);

        const fallbackRes = await this.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1);
        const fallbackJson = await fallbackRes.json();

        if (fallbackJson.error) {
          // await LoggerService.logError(fallbackJson.error, "HeaderMenuService");
          // console.error('[HeaderMenuService] ❌ Fallback API also failed:', fallbackJson.error);
          throw new Error(`SharePoint API Error: ${fallbackJson.error.message?.value || fallbackJson.error.message}`);
        }

        // console.log('[HeaderMenuService] ✅ Fallback API succeeded');
        return this._buildTreeFromOldData(fallbackJson.value || []);
      }

      // console.log('[HeaderMenuService] 📊 Total items received:', json?.value?.length || 0);

      const rows: IHeaderMenuRow[] = (json?.value || []).map((r: any) => {
        const candidateLinks = [r.Link, r.Arabic_Link].filter(Boolean);
        const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

        // Helper function to clean and validate links
        const cleanLink = (link: string | undefined | null): string => {
          const trimmed = (link || '').trim();
          // If link is empty, just '#', or only contains whitespace/special chars, treat as empty
          if (!trimmed || trimmed === '#' || trimmed === '/' || trimmed === '' || /^[#/\s]*$/.test(trimmed)) {
            return '';
          }
          return trimmed;
        };

        const mappedRow = {
          Id: r.Id,
          Title: r.Title || '',
          Arabic_Title: r.Arabic_Title || '',
          Link: cleanLink(r.Link),
          Arabic_Link: cleanLink(r.Arabic_Link),
          Order: Number(r.Order0) || 0,
          Show: !!r.Show,
          IsExternal: isExternalFlag,
          Level: r.Level || 'Parent',  // NEW: Default to Parent if not set
          ParentId: r?.Parent?.Id,
          SubParentId: r?.SubParentId?.Id,  // NEW: SubParent lookup (expanded field)
          ShowOnEnglish: typeof r.ShowOnEnglish === 'boolean' ? r.ShowOnEnglish : undefined,
          ShowOnArabic: typeof r.ShowOnArabic === 'boolean' ? r.ShowOnArabic : undefined,
          Icon: r.Icon || '',  // NEW: Icon field from list (SVG file path)
          Description: r.Description || '',  // NEW: description from list
          Arabic_Description: r.Arabic_Description || ''  // NEW: Arabic description from list
        };

        // console.log(`[HeaderMenuService] 📝 Mapped item:`, {
        //   Id: mappedRow.Id,
        //   Title: mappedRow.Title,
        //   Level: mappedRow.Level,
        //   ParentId: mappedRow.ParentId,
        //   SubParentId: mappedRow.SubParentId,
        //   Order: mappedRow.Order
        // });

        return mappedRow;
      });

      // console.log('[HeaderMenuService] 📋 Total mapped rows:', rows.length);
      // console.log('[HeaderMenuService] 📋 Rows by level:', {
      //   Parent: rows.filter(r => r.Level === 'Parent').length,
      //   Child: rows.filter(r => r.Level === 'Child').length,
      //   SubChild: rows.filter(r => r.Level === 'SubChild').length
      // });

      // In simple mode we keep all rows (SubChild data is needed to know which children have sub-items)
      // but we only render Parent/Child in the simple dropdown
      const effectiveRows = rows;

      return this._buildTree(effectiveRows);
    } catch (e) {
      await LoggerService.logError(e, "HeaderMenuService");
      //  LoggerService.init(context)
      Log.error(LOG_SOURCE, e as any);
      return [];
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
        titleEN: r.Title,
        titleAR: r.Arabic_Title,
        urlEN: r.Link,
        urlAR: r.Arabic_Link,
        isExternal: r.IsExternal,
        order: r.Order,
        level: r.Level,
        children: [],
        subChildren: [],
        icon: r.Icon || '',  // Use icon from list only (SVG file path)
        descriptionEN: r.Description || '',  // Use description from list only
        descriptionAR: r.Arabic_Description || ''  // Use description from list only
      };

      byId.set(r.Id, node);
      // console.log(`[HeaderMenuService] 🏗️ Created node: ${r.Title} (Level: ${r.Level}) with icon: ${r.Icon || 'none'}`);
    });

    // Build relationships based on Level
    rows.forEach(r => {
      const node = byId.get(r.Id)!;

      // console.log(`[HeaderMenuService] 🔗 Processing relationship for: ${r.Title} (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId})`);

      if (r.Level === 'Child' && r.ParentId && byId.has(r.ParentId)) {
        // Child items go under Parent
        byId.get(r.ParentId)!.children.push(node);
        // console.log(`[HeaderMenuService] ✅ Added child "${r.Title}" to parent ID ${r.ParentId}`);
      }
      else if (r.Level === 'SubChild' && r.SubParentId && byId.has(r.SubParentId)) {
        // SubChild items go under Child (SubParent)
        byId.get(r.SubParentId)!.subChildren!.push(node);
        // console.log(`[HeaderMenuService] ✅ Added sub-child "${r.Title}" to sub-parent ID ${r.SubParentId}`);
      }
      else if (r.Level === 'Parent') {
        // Parent items are root level
        roots.push(node);
        // console.log(`[HeaderMenuService] ✅ Added root parent "${r.Title}"`);
      }
      else {
        // Skip orphan items that don't have proper Level or relationships
        // console.warn(`[HeaderMenuService] ⚠️ Skipping orphan item [${r.Id}] "${r.Title}" (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId})`);
        Log.warn(LOG_SOURCE, `Skipping orphan item [${r.Id}] "${r.Title}" (Level: ${r.Level}, ParentId: ${r.ParentId}, SubParentId: ${r.SubParentId}).`);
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
      if (!trimmed || trimmed === '#' || trimmed === '/' || trimmed === '' || /^[#/\s]*$/.test(trimmed)) {
        return '';
      }
      return trimmed;
    };

    const rows: IHeaderMenuRow[] = rawItems.map((r: any) => {
      const candidateLinks = [r.Link, r.Arabic_Link].filter(Boolean);
      const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

      return {
        Id: r.Id,
        Title: r.Title || '',
        Arabic_Title: r.Arabic_Title || '',
        Link: cleanLink(r.Link),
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
        Description: r.Description || '',  // NEW: description from list
        Arabic_Description: r.Arabic_Description || ''  // NEW: Arabic description from list
      };
    });

    // console.log('[HeaderMenuService] 🔄 Mapped old data to new structure:', rows.length, 'items');

    // Use the existing tree builder
    return this._buildTree(rows);
  }
}

export function filterDashboardMenuItems(
  tree: IHeaderMenuNode[],
  hasDashboardPermission: boolean
): IHeaderMenuNode[] {
  if (hasDashboardPermission) {
    return tree;
  }

  const isDashboard = (node: IHeaderMenuNode): boolean => {
    const titles = `${node.titleEN} ${node.titleAR}`.toLowerCase();
    const urls = `${node.urlEN} ${node.urlAR}`.toLowerCase();
    return titles.includes('dashboard') ||
      titles.includes('لوحة الإدارة الخاصة بي') ||
      titles.includes('لوحة القيادة') ||
      /\/dashboard(?:\/|$|[?#])/.test(urls);
  };

  return tree
    .filter(node => !isDashboard(node))
    .map(node => ({
      ...node,
      children: filterDashboardMenuItems(node.children, false),
      subChildren: node.subChildren ? filterDashboardMenuItems(node.subChildren, false) : undefined
    }));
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
  // Try to use SharePoint context if available (more reliable)
  if (typeof window !== 'undefined' && (window as any)._spPageContextInfo) {
    const pageContext = (window as any)._spPageContextInfo;
    if (pageContext.siteAbsoluteUrl) {
      return pageContext.siteAbsoluteUrl;
    }
  }

  // Fallback: parse from current URL
  const currentUrl = window.location.href;

  try {
    const url = new URL(currentUrl);
    const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);

    // Find the first language segment (English or Arabic) - everything before it is the site collection root
    const langIndex = pathSegments.findIndex(seg =>
      seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
    );

    const baseSegments =
      langIndex !== -1 ? pathSegments.slice(0, langIndex) : pathSegments;

    const basePath =
      baseSegments.length > 0 ? `/${baseSegments.join('/')}` : '';

    return `${url.origin}${basePath}`;
  } catch (error) {
    // console.error('[baseSiteUrl] Error parsing URL:', error);
    // Fallback: strip language paths and any subweb paths
    return currentUrl.replace(/(\/English|\/Arabic)(\/.*)?$/i, '');
  }
}
/** Render a FULL <ul>…</ul> menu with 3-level hierarchy (use a DIV container) */
export function renderHeaderMenu(tree: IHeaderMenuNode[], container: HTMLElement) {
  // console.log('[HeaderMenuService] 🎨 Rendering menu with', tree.length, 'root items');
  // console.log('[HeaderMenuService] 🎨 Container element:', container);

  const html = [
    '<ul class="navbar-nav mb-2 mb-lg-0 flex-row">',
    ...tree.map(node => {
      // console.log(`[HeaderMenuService] 🎨 Rendering node: ${node.titleEN} (${node.children.length} children)`);

      if (node.children.length === 0) {
        // console.log(`[HeaderMenuService] 🎨 Simple link: ${node.titleEN}`);
        return `<li class="nav-item">
          ${linkTag(node.urlEN, node.titleEN, node.isExternal, 'nav-link hide-ar')}
          ${linkTag(node.urlAR, node.titleAR, node.isExternal, 'nav-link hide-en')}
        </li>`;
      }

      // Note: Dropdown menus are generated separately and appended to .header-wrapper
      // The children HTML generation is done in the code block below after container.innerHTML

      // Generate unique ID for this dropdown
      const dropdownId = `header-dropdown-${node.id}`;

      return `<li class="nav-item position-relative" data-dropdown-id="${dropdownId}">
        <details class="nojs-dropdown">
          <summary class="nav-link d-inline-flex align-items-center">
            <span class="hide-ar ">${escapeHtml(node.titleEN)}</span>
            <span class="hide-en " dir="rtl">${escapeHtml(node.titleAR)}</span>
            <i class="fa fa-chevron-down" style="margin-inline-start:1rem;"></i>
          </summary>
        </details>
      </li>`;
    }),
    '</ul>'
  ].join('');

  // console.log('[HeaderMenuService] 🎨 Final HTML length:', html.length);
  // console.log('[HeaderMenuService] 🎨 Setting innerHTML on container');
  // console.log('[HeaderMenuService] 🎨 Generated HTML preview:', html.substring(0, 500) + '...');

  container.innerHTML = html;

  // Debug: Check if nav items were created with data-dropdown-id
  // const allNavItems = container.querySelectorAll('.nav-item');
  // const navItemsWithDropdownId = container.querySelectorAll('.nav-item[data-dropdown-id]');
  //console.log(`[HeaderMenuService] 📊 Total nav items: ${allNavItems.length}, with dropdown-id: ${navItemsWithDropdownId.length}`);

  // Log which nav items have dropdown-id
  // navItemsWithDropdownId.forEach((item, idx) => {
  //   const title = item.querySelector('.nav-link')?.textContent?.trim() || 'Unknown';
  //   const dropdownId = item.getAttribute('data-dropdown-id');
  //   //console.log(`[HeaderMenuService] 📋 Nav item ${idx + 1}: "${title}" -> dropdown-id: ${dropdownId}`);
  // });

  // Create dropdown menus and append them to .header-wrapper
  const headerWrapper = container.closest('.header-wrapper') || document.querySelector('.header-wrapper') as HTMLElement;

  if (headerWrapper) {
    //console.log('[HeaderMenuService] 🎯 Found .header-wrapper, creating dropdown menus...');
    const navItems = container.querySelectorAll('.nav-item[data-dropdown-id]');
    //console.log(`[HeaderMenuService] 🔍 Found ${navItems.length} nav items with data-dropdown-id attribute`);
    //console.log(`[HeaderMenuService] 🔍 Tree has ${tree.length} nodes`);

    navItems.forEach((navItem) => {
      const dropdownId = navItem.getAttribute('data-dropdown-id');
      if (!dropdownId) {
        // console.warn('[HeaderMenuService] ⚠️ Nav item found but no dropdown-id attribute');
        return;
      }

      // Extract node ID from dropdown ID (format: "header-dropdown-{nodeId}")
      const nodeIdMatch = dropdownId.match(/header-dropdown-(\d+)/);
      if (!nodeIdMatch) {
        // console.warn(`[HeaderMenuService] ⚠️ Could not extract node ID from dropdown ID: ${dropdownId}`);
        return;
      }

      const nodeId = parseInt(nodeIdMatch[1], 10);

      // Find the corresponding node by ID
      const node = tree.find(n => n.id === nodeId);
      if (!node) {
        // console.warn(`[HeaderMenuService] ⚠️ Could not find node with ID ${nodeId} in tree`);
        return;
      }

      if (node.children.length === 0) {
        //console.log(`[HeaderMenuService] ℹ️ Node "${node.titleEN}" has no children, skipping dropdown creation`);
        return;
      }

      //console.log(`[HeaderMenuService] ✅ Found node "${node.titleEN}" with ${node.children.length} children, creating dropdown...`);

      // Generate dropdown HTML
      const sortedChildren = [...node.children].sort((a, b) => a.order - b.order);
      const top4Children = sortedChildren.slice(0, 4);

      // Generate children HTML (reuse the same logic from above)
      const enChildren = top4Children.map(child => {
        if (child.subChildren && child.subChildren.length > 0) {
          const subChildrenData = child.subChildren.map(subChild => ({
            titleEN: subChild.titleEN,
            titleAR: subChild.titleAR,
            urlEN: subChild.urlEN,
            urlAR: subChild.urlAR,
            isExternal: subChild.isExternal
          }));

          return `<li class="dropdown-item-with-sub" data-sub-children='${JSON.stringify(subChildrenData)}'>
            <div class="dropdown-item">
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
                <div class="dropdown-item-arrow">
                  <i class="fa fa-chevron-right hide-ar"></i>
                  <i class="fa fa-chevron-left hide-en"></i>
                </div>
              </div>
            </div>
          </li>`;
        } else {
          return `<li class="dropdown-item-with-sub Clickable">
            <a href="${escapeHtml(child.urlEN || '#')}" class="dropdown-item hide-ar header-link"${child.isExternal ? ' target="_blank" rel="noopener noreferrer"' : ''} data-interception="off" title="${escapeHtml(child.titleEN)}">
              <div class="dropdown-item-content">
                ${child.icon ? `<div class="dropdown-item-icon">
                  <img src="${child.icon}" alt="${child.titleEN}" class="menu-icon" />
                </div>` : ''}
                <div class="dropdown-item-text">
                  <div class="dropdown-item-title hide-ar">${escapeHtml(child.titleEN)}</div>
                  ${child.descriptionEN ? `<div class="dropdown-item-desc hide-ar">${escapeHtml(child.descriptionEN)}</div>` : ''}
                </div>
              </div>
            </a>
          </li>`;
        }
      }).join('');

      const arChildren = top4Children.map(child => {
        if (child.subChildren && child.subChildren.length > 0) {
          const subChildrenData = child.subChildren.map(subChild => ({
            titleEN: subChild.titleEN,
            titleAR: subChild.titleAR,
            urlEN: subChild.urlEN,
            urlAR: subChild.urlAR,
            isExternal: subChild.isExternal
          }));

          return `<li class="dropdown-item-with-sub" data-sub-children='${JSON.stringify(subChildrenData)}'>
            <div class="dropdown-item">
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
                <div class="dropdown-item-arrow">
                  <i class="fa fa-chevron-right hide-ar"></i>
                  <i class="fa fa-chevron-left hide-en"></i>
                </div>
              </div>
            </div>
          </li>`;
        } else {
          return `<li class="dropdown-item-with-sub Clickable">
            <a href="${escapeHtml(child.urlAR || '#')}" class="dropdown-item hide-en header-link"${child.isExternal ? ' target="_blank" rel="noopener noreferrer"' : ''} data-interception="off" dir="rtl" title="${escapeHtml(child.titleAR)}">
              <div class="dropdown-item-content">
                ${child.icon ? `<div class="dropdown-item-icon">
                  <img src="${child.icon}" alt="${child.titleAR}" class="menu-icon" />
                </div>` : ''}
                <div class="dropdown-item-text">
                  <div class="dropdown-item-title hide-en" dir="rtl">${escapeHtml(child.titleAR)}</div>
                  ${child.descriptionAR ? `<div class="dropdown-item-desc hide-en" dir="rtl">${escapeHtml(child.descriptionAR)}</div>` : ''}
                </div>
              </div>
            </a>
          </li>`;
        }
      }).join('');

      const mobileChildren = sortedChildren.map(child => {
        if (child.subChildren && child.subChildren.length > 0) {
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

      // Create dropdown element
      const dropdown = document.createElement('div');
      dropdown.className = 'dropdown-menu header-mega-dropdown';
      dropdown.id = dropdownId;
      dropdown.style.display = 'none';
      dropdown.innerHTML = `
        <div class="header-dropdown-content dropdown-custom-cont container">
          <div class="header-dropdown-left-column">
            <ul class="header-menu-children hide-ar">${enChildren}</ul>
            <ul class="header-menu-children-ar hide-en" dir="rtl">${arChildren}</ul>
          </div>
          <div class="header-dropdown-right-column">
            <div class="header-sub-children-content">
              <p class="header-sub-children-placeholder">
                <span class="hide-ar">Select a category to view options</span>
                <span class="hide-en" dir="rtl">اختر فئة لعرض الخيارات</span>
              </p>
            </div>
          </div>
        </div>
        <!-- Mobile single column layout -->
        <div class="header-dropdown-mobile-content container">
          <ul class="header-mobile-children">${mobileChildren}</ul>
        </div>
      `;

      // Append to header-wrapper
      headerWrapper.appendChild(dropdown);
      //console.log(`[HeaderMenuService] ✅ Created dropdown "${dropdownId}" and appended to .header-wrapper`);

      // Sync dropdown visibility with details element state
      const detailsElement = navItem.querySelector('details') as HTMLDetailsElement;
      if (detailsElement) {
        // Prevent clicks inside the dropdown from closing the details element
        // Since dropdown is outside details, we need to prevent the details from closing on any click
        dropdown.addEventListener('click', (e) => {
          e.stopPropagation();
          // Don't prevent default - allow links to work normally
        });

        dropdown.addEventListener('mousedown', (e) => {
          e.stopPropagation();
        });

        // Listen for toggle events
        detailsElement.addEventListener('toggle', () => {
          if (detailsElement.open) {
            dropdown.style.display = 'block';
            // Position the dropdown relative to the header-wrapper
            dropdown.style.position = 'absolute';
            dropdown.style.top = '100%';
            dropdown.style.left = '0';
            dropdown.style.right = '0';
            dropdown.style.width = '100%';
            //console.log(`[HeaderMenuService] 🔽 Opened dropdown "${dropdownId}"`);
          } else {
            dropdown.style.display = 'none';
            //console.log(`[HeaderMenuService] 🔼 Closed dropdown "${dropdownId}"`);
          }
        });

        // Close dropdown when clicking outside (but not when clicking inside)
        // Use a single document-level listener that checks all dropdowns
        if (!(window as any).__headerDropdownClickHandlerAttached) {
          (window as any).__headerDropdownClickHandlerAttached = true;
          document.addEventListener('click', (e) => {
            const target = e.target as HTMLElement;
            if (!target) return;

            // Find the container and headerWrapper dynamically
            const menuContainer = document.querySelector('#dh-header-menu-root') as HTMLElement;
            const wrapper = document.querySelector('.header-wrapper') as HTMLElement;

            if (!menuContainer || !wrapper) return;

            // Find all open dropdowns and their associated nav items
            const allNavItems = menuContainer.querySelectorAll('.nav-item[data-dropdown-id]');
            allNavItems.forEach((itemElement) => {
              const item = itemElement as HTMLElement;
              const itemDropdownId = item.getAttribute('data-dropdown-id');
              if (!itemDropdownId) return;

              const itemDropdown = wrapper.querySelector(`#${itemDropdownId}`) as HTMLElement;
              const itemDetails = item.querySelector('details') as HTMLDetailsElement;

              if (itemDetails && itemDetails.open && itemDropdown) {
                // If click is outside both the nav item summary and the dropdown, close it
                const summary = item.querySelector('summary') as HTMLElement | null;
                const isClickOnSummary = summary ? (summary.contains(target) || target === summary) : false;
                const isClickInsideDropdown = itemDropdown.contains(target);
                // Only close if clicking outside both the summary and the dropdown
                if (!isClickOnSummary && !isClickInsideDropdown) {
                  itemDetails.open = false;
                  //console.log(`[HeaderMenuService] 🔼 Closing dropdown "${itemDropdownId}" - click outside`);
                } else {
                  //console.log(`[HeaderMenuService] 🔄 Keeping dropdown "${itemDropdownId}" open - click inside`);
                }
              }
            });
          }, true); // Use capture phase to catch clicks early
        }
      }
    });

    // Log summary
    // const dropdownCount = headerWrapper.querySelectorAll('.header-mega-dropdown').length;
    //console.log(`[HeaderMenuService] ✅ Successfully created ${dropdownCount} dropdown menu(s) as direct children of .header-wrapper`);

    // Set up event listeners AFTER dropdowns are created
    // Use setTimeout to ensure DOM is fully ready
    setTimeout(() => {
      setupHoverEventListeners(container, headerWrapper as HTMLElement);
      // Add active menu item detection after rendering
      highlightActiveMenuItemUpdated(container);
      addClickHandlers(container);
    }, 100);
  } else {
    // console.warn('[HeaderMenuService] ⚠️ .header-wrapper not found! Dropdowns will not be positioned correctly.');
  }
}

// Separate function to set up hover event listeners
function setupHoverEventListeners(container: HTMLElement, headerWrapper: HTMLElement | null): void {
  // Add event listeners for desktop sub-dropdown hover functionality
  // Note: dropdown-item-with-sub elements are now inside dropdowns in header-wrapper
  const headerWrapperForEvents = container.closest('.header-wrapper') || document.querySelector('.header-wrapper') as HTMLElement;
  const subDropdownItems = headerWrapperForEvents ? headerWrapperForEvents.querySelectorAll('.dropdown-item-with-sub:not(.Clickable)') : container.querySelectorAll('.dropdown-item-with-sub:not(.Clickable)');

  //console.log(`[HeaderMenuService] 🖱️ Setting up hover listeners for ${subDropdownItems.length} dropdown-item-with-sub elements`);

  subDropdownItems.forEach(item => {
    item.querySelector('.dropdown-item-title')?.textContent?.trim();
    //console.log(`[HeaderMenuService] 🖱️ Setting up hover for: ${childTitle}`);

    item.addEventListener('mouseenter', () => {
      //console.log(`[HeaderMenuService] 🖱️ Hovering over: ${childTitle}`);

      // Find the parent mega dropdown (the dropdown-item-with-sub is inside the mega dropdown)
      const megaDropdown = item.closest('.header-mega-dropdown') as HTMLElement;
      if (!megaDropdown) {
        // console.warn('[HeaderMenuService] ⚠️ Could not find parent .header-mega-dropdown');
        return;
      }

      // Find the parent nav item using the dropdown ID
      const dropdownId = megaDropdown.id;
      const parentNavItem = container.querySelector(`.nav-item[data-dropdown-id="${dropdownId}"]`) as HTMLElement;
      if (parentNavItem) {
        parentNavItem.classList.add('active');
      }

      // Find the right column in the mega dropdown
      if (megaDropdown) {
        // Try multiple selectors to find the right column
        let rightColumn = megaDropdown.querySelector('.header-dropdown-right-column .header-sub-children-content') as HTMLElement;
        if (!rightColumn) {
          rightColumn = megaDropdown.querySelector('.header-sub-children-content') as HTMLElement;
        }
        if (!rightColumn) {
          const rightColumnContainer = megaDropdown.querySelector('.header-dropdown-right-column') as HTMLElement;
          if (rightColumnContainer) {
            rightColumn = rightColumnContainer.querySelector('.header-sub-children-content') as HTMLElement;
          }
        }

        if (rightColumn) {
          //console.log(`[HeaderMenuService] ✅ Found right column, updating content for: ${childTitle}`);
          // Get the sub-children data from the data attribute
          const subChildrenData = item.getAttribute('data-sub-children');
          //console.log(`[HeaderMenuService] 🔍 data-sub-children attribute:`, subChildrenData ? 'Found' : 'Missing', subChildrenData?.substring(0, 100));

          if (subChildrenData) {
            try {
              // Clean the data if needed (remove any extra quotes or escaping)
              const cleanedData = subChildrenData.replace(/&quot;/g, '"').replace(/&#39;/g, "'");
              const subChildren = JSON.parse(cleanedData);
              //console.log(`[HeaderMenuService] 📋 Parsed ${subChildren.length} sub-children`);
              // console.log('[HeaderMenuService] 🔍 Sub-children count:', subChildren.length);
              // console.log('[HeaderMenuService] 🔍 Should show View All?', subChildren.length >= 18);

              const subChildrenHtml = subChildren.map((subChild: any) => {
                const urlEN = (subChild.urlEN && subChild.urlEN.trim()) || '#';
                const urlAR = (subChild.urlAR && subChild.urlAR.trim()) || '#';
                return `<div class="header-sub-child-item">
                  <a href="${urlEN}" class="header-sub-child-link hide-ar" data-interception="off">${subChild.titleEN}</a>
                  <a href="${urlAR}" class="header-sub-child-link hide-en" data-interception="off">${subChild.titleAR}</a>
                </div>`;
              }).join('');

              const viewAllButton = subChildren.length >= 18 ? `
                <button class="header-view-all-btn">
                  <span class="hide-ar">View All <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow"></span>
                  <span class="hide-en" dir="rtl">عرض الكل <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow arrow-flipped"></span>
                </button>
              ` : '';
              // console.log('[HeaderMenuService] 🔍 View All button HTML:', viewAllButton);

              rightColumn.innerHTML = `
                <div class="header-sub-children-list">${subChildrenHtml}</div>
                ${viewAllButton}
              `;
              //console.log(`[HeaderMenuService] ✅ Updated right column content with ${subChildren.length} items`);
              //console.log(`[HeaderMenuService] 🔍 Right column HTML length: ${rightColumn.innerHTML.length} characters`);
            } catch (error) {
              // console.error('[HeaderMenuService] ❌ Error parsing sub-children data:', error);
              rightColumn.innerHTML = `<p class="header-sub-children-placeholder">Error loading sub-categories</p>`;
            }
          } else {
            // console.warn(`[HeaderMenuService] ⚠️ No data-sub-children attribute found on item: ${childTitle}`);
            rightColumn.innerHTML = `<p class="header-sub-children-placeholder">No sub-categories available</p>`;
          }
        } else {
          // console.warn(`[HeaderMenuService] ⚠️ Could not find right column in mega dropdown for: ${childTitle}`);
          // Debug: Log the structure of the mega dropdown
          // console.log(`[HeaderMenuService] 🔍 Mega dropdown structure:`, {
          // id: megaDropdown.id,
          // children: Array.from(megaDropdown.children).map(c => c.className),
          // innerHTML: megaDropdown.innerHTML.substring(0, 200)
          // });
        }
      } else {
        // console.warn(`[HeaderMenuService] ⚠️ Could not find mega dropdown for: ${childTitle}`);
      }
    });

    item.addEventListener('mouseleave', () => {
      // console.log('[HeaderMenuService] 🖱️ Leaving:', childTitle);

      // Optional: Clear the right column after a delay
      setTimeout(() => {
        const megaDropdown = item.closest('.header-mega-dropdown') as HTMLElement;
        if (megaDropdown && !megaDropdown.matches(':hover')) {
          const rightColumn = megaDropdown.querySelector('.header-dropdown-right-column .header-sub-children-content') as HTMLElement;
          if (rightColumn) {
            rightColumn.innerHTML = '<p class="header-sub-children-placeholder"><span class="hide-ar">Select a category to view options</span><span class="hide-en" dir="rtl">اختر فئة لعرض الخيارات</span></p>';
          }

          // When leaving the entire dropdown, restore proper active state
          const parentNavItem = item.closest('.nav-item');
          if (parentNavItem && !parentNavItem.matches(':hover')) {
            setTimeout(() => {
              highlightActiveMenuItemUpdated(container);
            }, 100);
          }
        }
      }, 300);
    });
  });

  // Add event listeners for mobile sub-dropdown functionality
  // Mobile items are now inside dropdown menus in header-wrapper
  const headerWrapperForMobile = container.closest('.header-wrapper') || document.querySelector('.header-wrapper') as HTMLElement;
  const mobileSubDropdownItems = headerWrapperForMobile ? headerWrapperForMobile.querySelectorAll('.mobile-dropdown-item-with-sub') : container.querySelectorAll('.mobile-dropdown-item-with-sub');

  //console.log(`[HeaderMenuService] 📱 Setting up mobile click/hover listeners for ${mobileSubDropdownItems.length} mobile-dropdown-item-with-sub elements`);

  mobileSubDropdownItems.forEach(item => {
    const childTitle = item.querySelector('.mobile-dropdown-item-title')?.textContent?.trim();
    //console.log(`[HeaderMenuService] 📱 Setting up mobile interaction for: ${childTitle}`);

    // Helper function to check if we're on mobile
    const isMobile = (): boolean => {
      return window.innerWidth < 992; // Bootstrap's lg breakpoint
    };

    // Add hover functionality for desktop
    item.addEventListener('mouseenter', () => {
      if (isMobile()) return; // Skip hover on mobile, use click instead

      //console.log(`[HeaderMenuService] 🖱️ Hovering over mobile item (desktop): ${childTitle}`);

      // Find the parent mega dropdown
      const megaDropdown = item.closest('.header-mega-dropdown') as HTMLElement;
      if (!megaDropdown) {
        // console.warn('[HeaderMenuService] ⚠️ Could not find parent .header-mega-dropdown for mobile item');
        return;
      }

      // Find the right column in the mega dropdown (same as desktop dropdown-item-with-sub)
      const rightColumn = megaDropdown.querySelector('.header-dropdown-right-column .header-sub-children-content') as HTMLElement;
      if (rightColumn) {
        //console.log(`[HeaderMenuService] ✅ Found right column, updating content for mobile item: ${childTitle}`);
        // Get the sub-children data from the data attribute
        const subChildrenData = item.getAttribute('data-sub-children');
        if (subChildrenData) {
          try {
            const cleanedData = subChildrenData.replace(/&quot;/g, '"').replace(/&#39;/g, "'");
            const subChildren = JSON.parse(cleanedData);
            //console.log(`[HeaderMenuService] 📋 Parsed ${subChildren.length} sub-children for mobile item`);

            const subChildrenHtml = subChildren.map((subChild: any) => {
              const urlEN = (subChild.urlEN && subChild.urlEN.trim()) || '#';
              const urlAR = (subChild.urlAR && subChild.urlAR.trim()) || '#';
              return `<div class="header-sub-child-item">
                <a href="${urlEN}" class="header-sub-child-link hide-ar" data-interception="off">${escapeHtml(subChild.titleEN)}</a>
                <a href="${urlAR}" class="header-sub-child-link hide-en" data-interception="off">${escapeHtml(subChild.titleAR)}</a>
              </div>`;
            }).join('');

            const viewAllButton = subChildren.length >= 18 ? `
              <button class="header-view-all-btn">
                <span class="hide-ar">View All <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow"></span>
                <span class="hide-en" dir="rtl">عرض الكل <img src="${baseSiteUrl()}/Assets/DubaiHealth/images/white-arrow.svg" alt="" class="view-all-arrow arrow-flipped"></span>
              </button>
            ` : '';

            rightColumn.innerHTML = `
              <div class="header-sub-children-list">${subChildrenHtml}</div>
              ${viewAllButton}
            `;
            //console.log(`[HeaderMenuService] ✅ Updated right column content with ${subChildren.length} items from mobile item`);
          } catch (error) {
            // console.error('[HeaderMenuService] ❌ Error parsing mobile sub-children data on hover:', error);
            rightColumn.innerHTML = `<p class="header-sub-children-placeholder">Error loading sub-categories</p>`;
          }
        } else {
          // console.warn(`[HeaderMenuService] ⚠️ No data-sub-children attribute found on mobile item: ${childTitle}`);
          rightColumn.innerHTML = `<p class="header-sub-children-placeholder">No sub-categories available</p>`;
        }
      } else {
        // console.warn(`[HeaderMenuService] ⚠️ Could not find right column in mega dropdown for mobile item: ${childTitle}`);
      }
    });

    // Clear right column on mouse leave (desktop only)
    item.addEventListener('mouseleave', () => {
      if (isMobile()) return; // Skip on mobile

      setTimeout(() => {
        const megaDropdown = item.closest('.header-mega-dropdown') as HTMLElement;
        if (megaDropdown && !megaDropdown.matches(':hover')) {
          const rightColumn = megaDropdown.querySelector('.header-dropdown-right-column .header-sub-children-content') as HTMLElement;
          if (rightColumn) {
            rightColumn.innerHTML = '<p class="header-sub-children-placeholder"><span class="hide-ar">Select a category to view options</span><span class="hide-en" dir="rtl">اختر فئة لعرض الخيارات</span></p>';
          }
        }
      }, 300);
    });

    // Click functionality (for mobile only - desktop uses hover)
    item.addEventListener('click', (e) => {
      // Only handle click on mobile devices
      if (!isMobile()) {
        // On desktop, let links work normally - hover handles the sub-menu display
        return;
      }

      e.preventDefault();
      e.stopPropagation();
      //console.log(`[HeaderMenuService] 📱 Clicked mobile item (mobile device): ${childTitle}`);

      // Find the mega dropdown container - it's the parent of the mobile item
      const megaDropdown = item.closest('.header-mega-dropdown') as HTMLElement;
      if (megaDropdown) {
        //console.log(`[HeaderMenuService] ✅ Found mega dropdown for mobile item: ${childTitle}`);
        const mobileContent = megaDropdown.querySelector('.header-dropdown-mobile-content') as HTMLElement;
        if (mobileContent) {
          //console.log(`[HeaderMenuService] ✅ Found mobile content container`);
          // Get the sub-children data from the data attribute
          const subChildrenData = item.getAttribute('data-sub-children');
          if (subChildrenData) {
            try {
              const subChildren = JSON.parse(subChildrenData);
              //console.log(`[HeaderMenuService] 📱 Mobile sub-children count: ${subChildren.length}`);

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
              //console.log(`[HeaderMenuService] ✅ Created and appended mobile sub-menu overlay`);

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
              // console.error('[HeaderMenuService] ❌ Error parsing mobile sub-children data:', error);
            }
          } else {
            // console.warn(`[HeaderMenuService] ⚠️ No data-sub-children attribute found on mobile item: ${childTitle}`);
          }
        } else {
          // console.warn(`[HeaderMenuService] ⚠️ Could not find mobile content container for: ${childTitle}`);
        }
      } else {
        // console.warn(`[HeaderMenuService] ⚠️ Could not find mega dropdown for mobile item: ${childTitle}`);
      }
    });
  });

  // Add hover listeners to dropdown menus to maintain parent active state
  // Dropdowns are now in header-wrapper, so find them there
  const headerWrapperForDropdownHover = container.closest('.header-wrapper') || document.querySelector('.header-wrapper') as HTMLElement;
  const dropdownMenus = headerWrapperForDropdownHover ? headerWrapperForDropdownHover.querySelectorAll('.header-mega-dropdown') : [];
  //console.log(`[HeaderMenuService] 🖱️ Setting up hover listeners for ${dropdownMenus.length} dropdown menus`);

  dropdownMenus.forEach(dropdown => {
    const dropdownId = (dropdown as HTMLElement).id;
    const parentNavItem = container.querySelector(`.nav-item[data-dropdown-id="${dropdownId}"]`) as HTMLElement;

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
 * Render a SIMPLE header menu (no mega dropdown).
 * Each Parent with children opens a lightweight dropdown rendered as:
 *   <ul class="dh-submenu">
 *     <li class="dh-submenu-item">
 *       <a class="dh-submenu-link hide-ar" dir="ltr" data-interception="off">EN</a>
 *       <a class="dh-submenu-link hide-en" dir="rtl" data-interception="off">AR</a>
 *     </li>
 *   </ul>
 * Only Parent/Child levels are used (SubChild is ignored).
 */
export function renderHeaderMenuSimple(tree: IHeaderMenuNode[], container: HTMLElement): void {
  const buildSubmenuItem = (child: IHeaderMenuNode): string => {
    const enHref = escapeHtml(child.urlEN || '#');
    const arHref = escapeHtml(child.urlAR || '#');
    const ext = child.isExternal ? ' target="_blank" rel="noopener noreferrer"' : '';

    // Simple mode: no second level is rendered, so every item is a plain clickable link
    return `<li class="dh-submenu-item">
      <a href="${enHref}" class="dh-submenu-link hide-ar" dir="ltr" data-interception="off"${ext}>${escapeHtml(child.titleEN)}</a>
      <a href="${arHref}" class="dh-submenu-link hide-en" dir="rtl" data-interception="off"${ext}>${escapeHtml(child.titleAR)}</a>
    </li>`;
  };

  const html = [
    '<ul class="navbar-nav mb-2 mb-lg-0 flex-row">',
    ...tree.map(node => {
      // Parent with no children -> simple link
      if (!node.children || node.children.length === 0) {
        return `<li class="nav-item">
          ${linkTag(node.urlEN, node.titleEN, node.isExternal, 'nav-link hide-ar')}
          ${linkTag(node.urlAR, node.titleAR, node.isExternal, 'nav-link hide-en')}
        </li>`;
      }

      // Parent with children -> simple dropdown
      const sortedChildren = [...node.children].sort((a, b) => a.order - b.order);
      const submenuItems = sortedChildren.map(buildSubmenuItem).join('');

      return `<li class="nav-item position-relative">
        <details class="nojs-dropdown dh-simple-dropdown">
          <summary class="nav-link d-inline-flex align-items-center">
            <span class="hide-ar">${escapeHtml(node.titleEN)}</span>
            <span class="hide-en" dir="rtl">${escapeHtml(node.titleAR)}</span>
            <i class="fa fa-chevron-down" style="margin-inline-start:1rem;"></i>
          </summary>
          <ul class="dh-submenu">${submenuItems}</ul>
        </details>
      </li>`;
    }),
    '</ul>'
  ].join('');

  container.innerHTML = html;

  // Open/close simple dropdowns on hover (desktop)
  container.querySelectorAll('details.dh-simple-dropdown').forEach((details) => {
    const detailsEl = details as HTMLDetailsElement;
    let closeTimer: number | undefined;

    detailsEl.addEventListener('mouseenter', () => {
      if (closeTimer) { clearTimeout(closeTimer); closeTimer = undefined; }
      detailsEl.open = true;
    });

    detailsEl.addEventListener('mouseleave', () => {
      closeTimer = window.setTimeout(() => { detailsEl.open = false; }, 150);
    });
  });

  // Close dropdown when clicking outside
  if (!(window as any).__headerSimpleDropdownClickHandlerAttached) {
    (window as any).__headerSimpleDropdownClickHandlerAttached = true;
    document.addEventListener('click', (e) => {
      const target = e.target as HTMLElement;
      if (!target) return;
      const menuContainer = document.querySelector('#dh-header-menu-root') as HTMLElement;
      if (!menuContainer) return;
      menuContainer.querySelectorAll('details.dh-simple-dropdown[open]').forEach((detailsEl) => {
        if (!detailsEl.contains(target)) {
          (detailsEl as HTMLDetailsElement).open = false;
        }
      });
    }, true);
  }

  // Highlight active item and keep parent active on click
  setTimeout(() => {
    highlightActiveMenuItemUpdated(container);
    addClickHandlers(container);
  }, 100);
}

/**
 * Simple active menu item highlighting - Parent items only (SharePoint optimized)
 */
export function highlightActiveMenuItemUpdated(container: HTMLElement): void {
  const currentUrl = window.location.href;
  const currentPath = window.location.pathname;

  //console.log(`[HeaderMenuService] 🔍 Current URL: ${currentUrl}`);
  //console.log(`[HeaderMenuService] 🔍 Current Path: ${currentPath}`);

  // Remove any existing active classes
  container.querySelectorAll('.nav-item.active').forEach(el => {
    el.classList.remove('active');
  });

  // Find all parent nav items
  const navItems = container.querySelectorAll('.nav-item');
  //console.log(`[HeaderMenuService] 🔍 Found ${navItems.length} nav items`);

  navItems.forEach((navItem, index) => {
    const navLink = navItem.querySelector('.nav-link');
    if (!navLink) return;

    const href = navLink.getAttribute('href');
    // const linkText = navLink.textContent?.trim();

    //console.log(`[HeaderMenuService] 🔍 Menu ${index + 1}: "${linkText}" -> ${href}`);

    // Check if this nav item has dropdown children
    const dropdownItems = navItem.querySelectorAll('.dropdown-item a, .header-sub-child-link');
    let hasActiveChild = false;

    // Check dropdown children for matches
    dropdownItems.forEach(dropdownLink => {
      const dropdownHref = dropdownLink.getAttribute('href');
      if (dropdownHref && (dropdownHref.toLowerCase() === currentUrl.toLowerCase() || dropdownHref.toLowerCase() === currentPath.toLowerCase())) {
        hasActiveChild = true;
        //console.log(`[HeaderMenuService] 🎯 Found active child in dropdown: ${dropdownLink.textContent?.trim()}`);
      }
    });

    // If this nav item has an active child, highlight the parent
    if (hasActiveChild) {
      navItem.classList.add('active');
      //console.log(`[HeaderMenuService] 🎯 Highlighting parent dropdown: ${linkText}`);
      return; // Stop after finding the first match
    }

    // Check direct URL match for this nav item
    if (href && href !== '#' && href !== 'javascript:void(0)') {
      if (href.toLowerCase() === currentUrl.toLowerCase() || href.toLowerCase() === currentPath.toLowerCase()) {
        navItem.classList.add('active');
        //console.log(`[HeaderMenuService] 🎯 MATCH! Active menu: ${linkText} (URL: ${href})`);
        return; // Stop after finding the first match
      }
    }
  });

  //console.log(`[HeaderMenuService] ⚠️ No exact match found`);
}

/**
 * Adds click handlers to menu items for immediate active state changes
 */
function isSameTabNavigation(event: Event, link: Element): boolean {
  if (!(event instanceof MouseEvent)) return false;

  if (event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) {
    return false;
  }

  return link.getAttribute('target')?.toLowerCase() !== '_blank';
}

export function addClickHandlers(container: HTMLElement): void {
  const navItems = container.querySelectorAll('.nav-item');

  navItems.forEach(navItem => {
    const navLink = navItem.querySelector('.nav-link');
    if (!navLink) return;

    // Add click handler to nav link
    navLink.addEventListener('click', (e) => {
      if (!isSameTabNavigation(e, navLink)) return;

      // Remove active class from all nav items
      container.querySelectorAll('.nav-item.active').forEach(el => {
        el.classList.remove('active');
      });

      // Add active class to clicked nav item
      navItem.classList.add('active');

      // const linkText = navLink.textContent?.trim();
      //console.log(`[HeaderMenuService] 🖱️ Clicked menu: ${linkText}`);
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

        // const linkText = navLink.textContent?.trim();
        //console.log(`[HeaderMenuService] 🖱️ Clicked dropdown: ${linkText}`);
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
        if (!isSameTabNavigation(e, dropdownItem)) return;

        // Keep the parent nav item active
        container.querySelectorAll('.nav-item.active').forEach(el => {
          el.classList.remove('active');
        });
        navItem.classList.add('active');

        // const dropdownText = dropdownItem.textContent?.trim();
        // const parentText = navLink.textContent?.trim();
        //console.log(`[HeaderMenuService] 🖱️ Clicked dropdown item: ${dropdownText} in ${parentText}`);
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

    // Simple check: if current path contains the link path or vice versa
    if (currentPath.includes(href) || href.includes(currentPath)) {
      navItem.classList.add('active');
      //console.log(`[HeaderMenuService] �� Active menu: ${navLink.textContent?.trim()}`);
      return; // Stop after finding the first match
    }
  });
}
