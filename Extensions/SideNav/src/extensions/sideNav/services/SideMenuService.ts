import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
// import { Log } from '@microsoft/sp-core-library';
import { isExternalLink, normalizeUrlSlashes } from './LinkUtils';


// const LOG_SOURCE = 'SideMenuService';
const SIDE_MENU_LIST_TITLE = 'Side Menu';

export interface ISideMenuItem {
  Id: number;
  Title: string;
  ArabicTitle: string;
  Link: string;
  ArabicLink: string;
  Order0: number;
  Show: boolean;
  IsExternal?: boolean; // Yes/No field to control if link opens in new tab
  Level?: 'Parent' | 'Child'; // Hierarchy level
  ParentId?: number; // Lookup to parent item
  children?: ISideMenuItem[]; // Child items (for tree structure)
}

export interface ISideMenuConfig {
  spHttpClient: SPHttpClient;
  siteUrl: string; // English site URL
}

export class SideMenuService {
  private spHttpClient: SPHttpClient;
  private siteUrl: string;

  constructor(config: ISideMenuConfig) {
    this.spHttpClient = config.spHttpClient;
    this.siteUrl = (config.siteUrl || '').replace(/\/$/, '');
  }

  /**
   * Fetch side menu items from SharePoint list
   * Filters by Show=true, orders by Order0, then alphabetically
   * Builds tree structure for parent-child relationships
   */
  public async getSideMenuItems(): Promise<ISideMenuItem[]> {
    try {

      // Log.info(LOG_SOURCE, 'Fetching side menu items');

      // // console.log('[SideMenuService] Fetching side menu items...');

      let isManageCareerPage = (this.siteUrl.indexOf("ManageCareer") > 0) ? true : false;
      // console.log(`[SideMenuService] isManageCareerPage: ${isManageCareerPage}`);
      // Server-side filter: Show = true (tolerant to multiple representations)
      const serverFilter = `(Show eq true) or (Show eq 1) or (Show eq 'true') or (Show eq '1')`;
      const apiUrl =
        `${this.siteUrl}/_api/web/lists/getbytitle('${SIDE_MENU_LIST_TITLE}')/items?` +
        `$select=Id,Title,ArabicTitle,Link,ArabicLink,Order0,Show,IsExternal,Level,Parent/Id${isManageCareerPage ? ',PermissionId' : ''}&` +
        `$expand=Parent&` +
        `$filter=${encodeURIComponent(serverFilter)}&` +
        `$orderby=Order0 asc,Id asc`;

      // Log.info(LOG_SOURCE, `API URL: ${apiUrl}`);

      const response: SPHttpClientResponse = await this.spHttpClient.get(
        apiUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        // Check if it's a 404 (list doesn't exist)
        if (response.status === 404) {
          // const errorMsg = `List '${SIDE_MENU_LIST_TITLE}' does not exist. Please create the list in the English site with the required columns: Title, ArabicTitle, Link, ArabicLink, Show (Yes/No), IsExternal (Yes/No), Order0 (Number), Level (Choice: Parent/Child), Parent (Lookup to Side Menu)`;
          // Log.warn(LOG_SOURCE, errorMsg);
          // console.warn(`[SideMenuService] ⚠️ ${errorMsg}`);
          return []; // Return empty array instead of throwing
        }
        // throw new Error(`Failed to fetch side menu items: ${response.status} - ${response.statusText}`);
      }

      const data = await response.json();
      let rawItems: any[] = data?.value ?? [];

      // Log.info(LOG_SOURCE, `Fetched ${rawItems.length} raw items from list`);

      if (isManageCareerPage) {
        const isAdminstrator = await this.isCurrentUserSiteAdmin();
        // console.log(`[SideMenuService] Current user is ${isAdminstrator ? '' : 'not '}a site administrator`);
        // console.log('[SideMenuService] Fetching user groups for permission filtering...');

        if (!isAdminstrator) {

          var allgroups = await this.getAllGroupsOfCurrentUser();
          var isUAT = (this.siteUrl.toLowerCase().indexOf("uat-") > 0) ? true : false;;
          // UAT >> owner group Id 70
          // Dev >> owner group Id 82
          if ((isUAT === false && allgroups.indexOf(82) < 0) || (isUAT === true && allgroups.indexOf(70) < 0)) {
            // console.log(`[SideMenuService] User belongs to groups with IDs:`,allgroups);
            rawItems = rawItems.filter(item => {
              // If no PermissionId is set, show to everyone
              if (!item.PermissionId || item.PermissionId.length === 0) {
                return true;
              }
              // Otherwise, check group membership
              return item.PermissionId.some((num: number) => allgroups.includes(num));
            });
          }
        }

      }
      // Map and filter items
      const mapped = rawItems.map(item => {
        const rawShow = item?.Show;
        const showFlag = rawShow === true || rawShow === 'true' || rawShow === 1 || rawShow === '1' || rawShow === 'True' || rawShow === 'TRUE';

        // Handle IsExternal field - use utility function like HeaderMenuService
        const candidateLinks = [
          this.normalizeLinkValue(item?.Link ?? ''),
          this.normalizeLinkValue(item?.ArabicLink ?? '')
        ].filter(Boolean);
        const isExternalFlag = isExternalLink(item?.IsExternal, candidateLinks, this.siteUrl);

        // Handle Parent lookup field (expanded from SharePoint)
        // SharePoint returns it as Parent: { Id: number, Title: string } or null
        let parentId: number | undefined;
        if (item?.Parent) {
          if (typeof item.Parent === 'object' && item.Parent.Id) {
            parentId = item.Parent.Id;
          }
        }
        // If Parent is null/undefined/empty, parentId stays undefined

        // Handle Level - default to 'Parent' if not provided or invalid
        const level = (item?.Level === 'Parent' || item?.Level === 'Child')
          ? item.Level
          : 'Parent'; // Default to Parent if empty/null/invalid

        return {
          Id: item?.Id ?? 0,
          Title: (item?.Title ?? '').trim(),
          ArabicTitle: (item?.ArabicTitle ?? '').trim(),
          Link: this.normalizeLinkValue(item?.Link ?? ''),
          ArabicLink: this.normalizeLinkValue(item?.ArabicLink ?? ''),
          Order0: item?.Order0 ?? 999999, // Default to high number if missing
          Show: showFlag,
          IsExternal: isExternalFlag,
          Level: level,
          ParentId: parentId, // Will be undefined if not provided
          children: [] as ISideMenuItem[] // Initialize children array
        } as ISideMenuItem;
      }).filter(item => item.Show && item.Title); // Client-side filter for safety

      // Build tree structure
      const tree = this._buildTree(mapped);

      // Log.info(LOG_SOURCE, `Returning ${tree.length} root side menu items`);
      return tree;
    } catch (error) {
      // Log.error(LOG_SOURCE, new Error(`Error fetching side menu items: ${error}`));
      // console.error('[SideMenuService] Error:', error);
      return [];
    }
  }

  /**
   * Normalize link value (handle empty, null, undefined, and SharePoint Hyperlink objects)
   */
  private normalizeLinkValue(value: any): string {
    if (!value) return '';

    // Handle SharePoint Hyperlink field format: { Url: "...", Description: "..." }
    if (typeof value === 'object' && value !== null && value.Url) {
      return normalizeUrlSlashes((value.Url || '').trim());
    }

    // Handle string values
    if (typeof value === 'string') {
      return normalizeUrlSlashes(value.trim());
    }

    // Fallback: convert to string (shouldn't happen, but just in case)
    const str = String(value).trim();
    return normalizeUrlSlashes(str) || '';
  }

  /**
   * Build tree structure from flat list
   * Parents have children array populated
   * Handles missing values gracefully:
   * - No Level or empty Level → treated as Parent
   * - Level = "Child" but no ParentId → treated as Parent (orphan)
   */
  private _buildTree(items: ISideMenuItem[]): ISideMenuItem[] {
    // Create a map for quick lookup
    const byId = new Map<number, ISideMenuItem>();
    items.forEach(item => {
      byId.set(item.Id, item);
    });

    const roots: ISideMenuItem[] = [];

    // Build relationships
    items.forEach(item => {
      // If Level is "Child" AND ParentId exists AND parent exists in map
      if (item.Level === 'Child' && item.ParentId && byId.has(item.ParentId)) {
        // Child items go under Parent
        const parent = byId.get(item.ParentId)!;
        if (!parent.children) {
          parent.children = [];
        }
        parent.children.push(item);
      } else {
        // Everything else is a root item:
        // - Level = "Parent" (or empty/null)
        // - Level = "Child" but no ParentId (orphan)
        // - Level = "Child" but ParentId doesn't exist (broken reference)
        roots.push(item);

        // Log warning for orphan children
        if (item.Level === 'Child' && !item.ParentId) {
          // Log.warn(LOG_SOURCE, `Item [${item.Id}] "${item.Title}" is marked as Child but has no ParentId - treating as Parent`);
          // console.warn(`[SideMenuService] ⚠️ Item [${item.Id}] "${item.Title}" is marked as Child but has no ParentId - treating as Parent`);
        } else if (item.Level === 'Child' && item.ParentId && !byId.has(item.ParentId)) {
          // Log.warn(LOG_SOURCE, `Item [${item.Id}] "${item.Title}" references non-existent ParentId ${item.ParentId} - treating as Parent`);
          // console.warn(`[SideMenuService] ⚠️ Item [${item.Id}] "${item.Title}" references non-existent ParentId ${item.ParentId} - treating as Parent`);
        }
      }
    });

    // Sort all levels
    const sortFn = (a: ISideMenuItem, b: ISideMenuItem) => {
      // Primary sort: Order0
      if (a.Order0 !== b.Order0) {
        return a.Order0 - b.Order0;
      }
      // Secondary sort: Alphabetical by Title
      return a.Title.localeCompare(b.Title);
    };

    roots.sort(sortFn);
    byId.forEach(item => {
      if (item.children && item.children.length > 0) {
        item.children.sort(sortFn);
      }
    });

    return roots;
  }

  /**
   * Clear cache (for future use if caching is added)
   */
  public clearCache(): void {
    // No cache currently, but method available for future use
  }


  public getAllGroupsOfCurrentUser(): Promise<number[]> {
    const apiUrl = `${this.siteUrl}/_api/web/currentuser/groups?$select=Id`;
    return this.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1)
      .then(response => {
        if (!response.ok) {
          throw new Error(`Failed to fetch user groups: ${response.statusText}`);
        }
        return response.json();
      })
      .then(data => {
        return data.value.map((group: any) => group.Id);
      });
  }



  public async isCurrentUserSiteAdmin(): Promise<boolean> {
    const response = await this.spHttpClient.get(
      `${this.siteUrl}/_api/web/currentuser?$select=IsSiteAdmin`,
      SPHttpClient.configurations.v1
    );

    const result = await response.json();
    return result.IsSiteAdmin === true;
  }


  //  public async getAllSiteUsers(): Promise<any[]> {
  //   const response = await this.spHttpClient.get(
  //     `https://dubaihealthae.sharepoint.com/_api/web/siteusers`,
  //     SPHttpClient.configurations.v1
  //   );

  //   const result = await response.json();
  //   return result.value;
  // }

}

