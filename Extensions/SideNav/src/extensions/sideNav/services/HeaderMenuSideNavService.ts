import { SPHttpClient } from '@microsoft/sp-http';
import { Log } from '@microsoft/sp-core-library';
import { isExternalLink, normalizeUrlSlashes } from './LinkUtils';

const LOG_SOURCE = 'HeaderMenuSideNavService';
const HEADER_MENU_LIST_TITLE = 'Header Menu';

export interface IHeaderMenuRow {
  Id: number;
  Title: string;
  Arabic_Title: string;
  Link: string;
  Arabic_Link: string;
  Order: number;
  Show: boolean;
  IsExternal: boolean;
  Level: 'Parent' | 'Child' | 'SubChild';
  ParentId?: number;
  SubParentId?: number;
  Icon?: string;
  Description?: string;
  Arabic_Description?: string;
}

export interface IHeaderMenuNode {
  id: number;
  titleEN: string;
  titleAR: string;
  urlEN: string;
  urlAR: string;
  isExternal: boolean;
  order: number;
  level: 'Parent' | 'Child' | 'SubChild';
  children: IHeaderMenuNode[];
  subChildren?: IHeaderMenuNode[];
  icon?: string;
  descriptionEN?: string;
  descriptionAR?: string;
}

export class HeaderMenuSideNavService {
  constructor(private spHttpClient: SPHttpClient, private siteUrl: string) {
    this.siteUrl = (siteUrl || '').replace(/\/$/, '');
  }

  public async getMenuTree(): Promise<IHeaderMenuNode[]> {
    const list = HEADER_MENU_LIST_TITLE;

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
      'English_Title', 'Arabic_Title',
      'English_Link', 'Arabic_Link',
      'Order0', 'Show', 'IsExternal',
      'Parent/Id',
      'Icon', 'English_Description', 'Arabic_Description'
    ].join(',');

    let url = `${this.siteUrl}/_api/web/lists/getByTitle('${list}')/items` +
      `?$select=${newSelect}&$expand=Parent,SubParentId&$filter=Show eq 1&$orderby=Order0 asc`;

    try {
      const res = await this.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const json = await res.json();

      if (json.error) {
        const fallbackUrl = `${this.siteUrl}/_api/web/lists/getByTitle('${list}')/items` +
          `?$select=${oldSelect}&$expand=Parent&$filter=Show eq 1&$orderby=Order0 asc`;

        const fallbackRes = await this.spHttpClient.get(fallbackUrl, SPHttpClient.configurations.v1);
        const fallbackJson = await fallbackRes.json();

        if (fallbackJson.error) {
          throw new Error(`SharePoint API Error: ${fallbackJson.error.message?.value || fallbackJson.error.message}`);
        }

        return this._buildTreeFromOldData(fallbackJson.value || []);
      }

      const rows: IHeaderMenuRow[] = (json?.value || []).map((r: any) => {
        const candidateLinks = [r.Link, r.Arabic_Link].filter(Boolean);
        const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

        const cleanLink = (link: string | undefined | null): string => {
          const trimmed = (link || '').trim();
          if (!trimmed || trimmed === '#' || trimmed === '/' || /^[#/\s]*$/.test(trimmed)) {
            return '';
          }
          return normalizeUrlSlashes(trimmed);
        };

        return {
          Id: r.Id,
          Title: r.Title || '',
          Arabic_Title: r.Arabic_Title || '',
          Link: cleanLink(r.Link),
          Arabic_Link: cleanLink(r.Arabic_Link),
          Order: Number(r.Order0) || 0,
          Show: !!r.Show,
          IsExternal: isExternalFlag,
          Level: r.Level || 'Parent',
          ParentId: r?.Parent?.Id,
          SubParentId: r?.SubParentId?.Id,
          Icon: r.Icon || '',
          Description: r.Description || '',
          Arabic_Description: r.Arabic_Description || r.ArabicDescription || ''
        };
      });

      return this._buildTree(rows);
    } catch (e) {
      Log.error(LOG_SOURCE, e as any);
      return [];
    }
  }

  private _buildTree(rows: IHeaderMenuRow[]): IHeaderMenuNode[] {
    const byId = new Map<number, IHeaderMenuNode>();
    const roots: IHeaderMenuNode[] = [];

    rows.forEach(r => {
      byId.set(r.Id, {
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
        icon: r.Icon || '',
        descriptionEN: r.Description || '',
        descriptionAR: r.Arabic_Description || ''
      });
    });

    rows.forEach(r => {
      const node = byId.get(r.Id)!;

      if (r.Level === 'Child' && r.ParentId && byId.has(r.ParentId)) {
        byId.get(r.ParentId)!.children.push(node);
        return;
      }

      if (r.Level === 'SubChild' && r.SubParentId && byId.has(r.SubParentId)) {
        byId.get(r.SubParentId)!.subChildren!.push(node);
        return;
      }

      if (r.Level === 'Parent') {
        roots.push(node);
        return;
      }
    });

    const sortFn = (a: IHeaderMenuNode, b: IHeaderMenuNode) =>
      (a.order - b.order) || a.titleEN.localeCompare(b.titleEN);

    roots.sort(sortFn);
    byId.forEach(n => {
      n.children.sort(sortFn);
      n.subChildren?.sort(sortFn);
    });

    return roots;
  }

  private _buildTreeFromOldData(rawItems: any[]): IHeaderMenuNode[] {
    const cleanLink = (link: string | undefined | null): string => {
      const trimmed = (link || '').trim();
      if (!trimmed || trimmed === '#' || trimmed === '/' || /^[#/\s]*$/.test(trimmed)) {
        return '';
      }
      return normalizeUrlSlashes(trimmed);
    };

    const rows: IHeaderMenuRow[] = rawItems.map((r: any) => {
      const candidateLinks = [r.English_Link, r.Arabic_Link].filter(Boolean);
      const isExternalFlag = isExternalLink(r.IsExternal, candidateLinks, this.siteUrl);

      return {
        Id: r.Id,
        Title: r.English_Title || r.Title || '',
        Arabic_Title: r.Arabic_Title || '',
        Link: cleanLink(r.English_Link || r.Link),
        Arabic_Link: cleanLink(r.Arabic_Link),
        Order: Number(r.Order0) || 0,
        Show: !!r.Show,
        IsExternal: isExternalFlag,
        Level: r.IsChild ? 'Child' : 'Parent',
        ParentId: r?.Parent?.Id,
        SubParentId: undefined,
        Icon: r.Icon || '',
        Description: r.English_Description || r.Description || '',
        Arabic_Description: r.Arabic_Description || r.ArabicDescription || ''
      };
    });

    return this._buildTree(rows);
  }
  
}
