import * as React from 'react';
import type { IGetUpdatedProps } from './IGetUpdatedProps';
import { SPHttpClient } from '@microsoft/sp-http';

interface EventItem {
  ID: number;
  Title: string;
  ArabicTitle?: string;
  Description?: string;
  ArabicDescription?: string;
  ImageUrl?: string;
  Date?: string;
  StartTime?: string;
  EndTime?: string;
  Location?: string;
  LocationMapPin?: string;
  Link?: string;
}

interface NewsItem {
  ID: number;
  Title: string;
  ArabicTitle?: string;
  Description?: string;
  ArabicDescription?: string;
  ImageUrl?: string;
  Date?: string;
}

interface AnnouncementItem {
  ID: number;
  Title: string;
  ArabicTitle?: string;
  Description?: string;
  ArabicDescription?: string;
  Date?: string;
  ExpiryDate?: string;
  Location?: string;
}

type TabKey = 'All' | 'Events' | 'News' | 'Announcements';

interface State {
  tabs: { key: TabKey; title: string }[];
  activeTab: TabKey;
  events: EventItem[];
  news: NewsItem[];
  announcements: AnnouncementItem[];
  loading: boolean;
  isArabic: boolean;
  typePriority: Record<ItemType, number>;
  slotConfig: string[];
}

type ItemType = 'event' | 'news' | 'announcement';

interface UnifiedItem {
  id: number;
  type: ItemType;
  title: string;
  arabicTitle?: string;
  description?: string;
  arabicDescription?: string;
  date?: string;          // generic date
  start?: string;         // event start datetime
  end?: string;           // event end datetime
  imageUrl?: string;
  location?: string;
  locationMapPin?: string;
  link?: string;
}

export default class GetUpdated extends React.Component<IGetUpdatedProps, State> {
  private readonly approvedItemsViewName: string = 'NDevelopment Approved Items';

  public state: State = {
    tabs: [
      { key: 'All', title: 'All' },
      { key: 'Events', title: 'Upcoming Events' },
      { key: 'News', title: 'News' },
      { key: 'Announcements', title: 'Announcements' }
    ],
    activeTab: 'All',
    events: [],
    news: [],
    announcements: [],
    loading: true,
    isArabic: false,
    typePriority: {
      'announcement': 999,
      'news': 999,
      'event': 999
    },
    slotConfig: ['announcement', 'news', 'announcement', 'event']
  };

  public async componentDidMount(): Promise<void> {
    const href = (typeof window !== 'undefined' ? window.location.href : '').toLowerCase();
    const isArabic = href.indexOf('/arabic') !== -1 || href.indexOf('/ar/') !== -1;
    console.log('[GetUpdated] 🚀 Init - Current:', this.props.siteUrl, '| Target:', this.parentEnglishUrl, '| Arabic:', isArabic);
    
    this.setState({ isArabic });
    await Promise.all([
      this.loadListTitles(), 
      this.loadPrioritySettings(),
      this.loadAll(isArabic)
    ]);
  }

  private get parentEnglishUrl(): string {
    // Smart routing based on current site depth:
    // - If on /English or /Arabic → read from /English
    // - If on /English/{subsite} or /Arabic/{subsite} → read from /English/{subsite}
    const currentUrl = this.props.siteUrl;
    
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);
      
      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg => 
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );
      
      if (langIndex === -1) {
        // No language segment found, fallback to root + /English
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/English`;
      }
      
      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';
      
      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[GetUpdated] Error parsing URL:', error);
      // Fallback to simple replacement
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }

  private get parentArabicUrl(): string {
    // Get the Arabic site URL based on current site depth
    const currentUrl = this.props.siteUrl;
    
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);
      
      const langIndex = pathSegments.findIndex(seg => 
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );
      
      if (langIndex === -1) {
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/Arabic`;
      }

      const arabicSegments = [...pathSegments];
      arabicSegments[langIndex] = 'Arabic';
      
      return `${url.origin}/${arabicSegments.join('/')}`;
    } catch (error) {
      console.error('[GetUpdated] Error parsing Arabic URL:', error);
      return currentUrl.replace(/\/English(\/|$)/i, '/Arabic$1').replace(/\/english(\/|$)/i, '/Arabic$1');
    }
  }

  private get baseSiteUrl(): string {
    const currentUrl = this.props.context.pageContext.site.absoluteUrl || this.parentEnglishUrl;
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);
      const languageIndex = pathSegments.findIndex(segment =>
        segment.toLowerCase() === 'english' || segment.toLowerCase() === 'arabic'
      );
      const baseSegments = languageIndex < 0 ? pathSegments : pathSegments.slice(0, languageIndex);
      return `${url.origin}${baseSegments.length ? `/${baseSegments.join('/')}` : ''}`;
    } catch (error) {
      console.error('[GetUpdated] Could not determine site root for fallback image:', error);
      return this.parentEnglishUrl.replace(/\/(English|Arabic)(\/.*)?$/i, '');
    }
  }

  private get fallbackImageUrl(): string {
    return `${this.baseSiteUrl}/Assets/DubaiHealth/images/default-thumb.png`;
  }

  private async loadListTitles(): Promise<void> {
    try {
      const [evRes, newsRes, annRes] = await Promise.all([
        this.props.spHttpClient.get(`${this.parentEnglishUrl}/_api/web/lists/getbytitle('Upcoming%20Events')?$select=Title`, SPHttpClient.configurations.v1),
        this.props.spHttpClient.get(`${this.parentEnglishUrl}/_api/web/lists/getbytitle('News')?$select=Title`, SPHttpClient.configurations.v1),
        this.props.spHttpClient.get(`${this.parentEnglishUrl}/_api/web/lists/getbytitle('Announcements')?$select=Title`, SPHttpClient.configurations.v1)
      ]);

      const [ev, nw, an] = await Promise.all([evRes.json(), newsRes.json(), annRes.json()]);

      console.log('[GetUpdated] 📋 List titles loaded:', {
        Events: ev?.Title || 'Upcoming Events',
        News: nw?.Title || 'News',
        Announcements: an?.Title || 'Announcements'
      });

      // Use actual list names from SharePoint for tab titles (except "All" which stays static)
      const tabs: { key: TabKey; title: string }[] = [
        { key: 'All', title: 'All' },
        { key: 'Events', title: ev?.Title || 'Upcoming Events' },
        { key: 'News', title: nw?.Title || 'News' },
        { key: 'Announcements', title: an?.Title || 'Announcements' }
      ];

      this.setState({ tabs });
    } catch (error) {
      console.error('[GetUpdated] ❌ Error loading list titles:', error);
      // Keep default titles on error - these will be used as fallbacks
      const fallbackTabs: { key: TabKey; title: string }[] = [
        { key: 'All', title: 'All' },
        { key: 'Events', title: 'Upcoming Events' },
        { key: 'News', title: 'News' },
        { key: 'Announcements', title: 'Announcements' }
      ];
      this.setState({ tabs: fallbackTabs });
    }
  }

  private async loadPrioritySettings(): Promise<void> {
    try {
      const response = await this.props.spHttpClient.get(
        `${this.parentEnglishUrl}/_api/web/lists/getbytitle('Site Settings')/items?$filter=Key eq 'GetUpdatedSlotConfig'&$select=Value`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        const slotConfigValue = data.value[0].Value;
        
        // Parse the slot configuration (e.g., "announcement,news,announcement,event")
        if (slotConfigValue && slotConfigValue.trim()) {
          const slotTypes = slotConfigValue.split(',').map((item: string) => item.trim().toLowerCase());
          this.setState({ slotConfig: slotTypes });
          console.log('[GetUpdated] ⚙️ Slot config:', slotTypes);
        }
      } else {
        const defaultSlots = ['announcement', 'news', 'announcement', 'event'];
        this.setState({ slotConfig: defaultSlots });
      }
    } catch (error) {
      console.error('[GetUpdated] ❌ Error loading slot config:', error);
      const defaultSlots = ['announcement', 'news', 'announcement', 'event'];
      this.setState({ slotConfig: defaultSlots });
    }
  }

  private buildCamlFilter(filterConditions: string): string {
    if (!filterConditions || !filterConditions.trim()) {
      return '';
    }

    const escapeXml = (value: string): string => value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
    const lines = filterConditions.split('\n').map(line => line.trim()).filter(Boolean);
    const filters = lines.map(line => {
      let field = '';
      let value = '';
      let op = '';

      if (line.toLowerCase().includes(' not contains ')) {
        [field, value] = line.split(/ not contains /i);
        op = 'not contains';
      } else if (line.includes('!=')) {
        [field, value] = line.split('!=');
        op = '!=';
      } else if (line.includes('>=')) {
        [field, value] = line.split('>=');
        op = '>=';
      } else if (line.includes('<=')) {
        [field, value] = line.split('<=');
        op = '<=';
      } else if (line.includes('>')) {
        [field, value] = line.split('>');
        op = '>';
      } else if (line.includes('<')) {
        [field, value] = line.split('<');
        op = '<';
      } else if (line.toLowerCase().includes(' contains ')) {
        [field, value] = line.split(/ contains /i);
        op = 'contains';
      } else if (line.toLowerCase().includes(' between ')) {
        [field, value] = line.split(/ between /i);
        op = 'between';
      } else if (line.includes('=')) {
        [field, value] = line.split('=');
        op = '=';
      }

      field = field.trim();
      value = value.trim();
      if (!field || !op) return '';

      const fieldRef = `<FieldRef Name="${escapeXml(field)}" />`;
      const valueXml = (rawValue: string): string => {
        const valueType = /^(true|false)$/i.test(rawValue)
          ? 'Boolean'
          : !isNaN(Number(rawValue)) && rawValue !== ''
            ? 'Number'
            : /^\d{4}-\d{2}-\d{2}/.test(rawValue)
              ? 'DateTime'
              : 'Text';
        const includeTime = valueType === 'DateTime' ? ' IncludeTimeValue="TRUE"' : '';
        return `<Value Type="${valueType}"${includeTime}>${escapeXml(rawValue)}</Value>`;
      };
      switch (op) {
        case '=':
          return `<Eq>${fieldRef}${valueXml(value)}</Eq>`;
        case '!=':
          return `<Neq>${fieldRef}${valueXml(value)}</Neq>`;
        case 'contains':
          return `<Contains>${fieldRef}${valueXml(value)}</Contains>`;
        case 'not contains':
          return `<Not><Contains>${fieldRef}${valueXml(value)}</Contains></Not>`;
        case '>':
          return `<Gt>${fieldRef}${valueXml(value)}</Gt>`;
        case '>=':
          return `<Geq>${fieldRef}${valueXml(value)}</Geq>`;
        case '<':
          return `<Lt>${fieldRef}${valueXml(value)}</Lt>`;
        case '<=':
          return `<Leq>${fieldRef}${valueXml(value)}</Leq>`;
        case 'between': {
          const [min, max] = value.split(',').map(v => v.trim());
          if (min === undefined || max === undefined) return '';
          return `<And><Geq>${fieldRef}${valueXml(min)}</Geq><Leq>${fieldRef}${valueXml(max)}</Leq></And>`;
        }
        default:
          return '';
      }
    }).filter(Boolean);

    return filters.reduce((combined, filter) => combined
      ? `<And>${combined}${filter}</And>`
      : filter, '');
  }

  private combineCamlFilters(viewQuery: string, extraFilter: string): string {
    if (!extraFilter) return viewQuery;

    const whereMatch = viewQuery.match(/<Where>([\s\S]*?)<\/Where>/i);
    if (whereMatch) {
      return viewQuery.replace(whereMatch[0], `<Where><And>${whereMatch[1]}${extraFilter}</And></Where>`);
    }

    if (/<OrderBy\b/i.test(viewQuery)) {
      return viewQuery.replace(/<OrderBy\b/i, `<Where>${extraFilter}</Where><OrderBy`);
    }

    if (/<\/Query>/i.test(viewQuery)) {
      return viewQuery.replace(/<\/Query>/i, `<Where>${extraFilter}</Where></Query>`);
    }
    return `<Where>${extraFilter}</Where>${viewQuery}`;
  }

  private async getApprovedItemsFromView(
    listName: string,
    filterConditions: string,
    fieldNames: string[]
  ): Promise<Record<string, unknown>[]> {
    const encodedListName = encodeURIComponent(listName);
    const encodedViewName = encodeURIComponent(this.approvedItemsViewName);
    const listUrl = `${this.parentEnglishUrl}/_api/web/lists/getbytitle('${encodedListName}')`;
    const [viewResponse, fieldsResponse] = await Promise.all([
      this.props.spHttpClient.get(`${listUrl}/views/getbytitle('${encodedViewName}')?$select=ViewQuery`, SPHttpClient.configurations.v1),
      this.props.spHttpClient.get(`${listUrl}/fields?$select=InternalName,Title,StaticName,TypeAsString`, SPHttpClient.configurations.v1)
    ]);
    if (!viewResponse.ok) {
      const errorText = await viewResponse.text();
      throw new Error(`Could not load view "${this.approvedItemsViewName}" from "${listName}" (${viewResponse.status}): ${errorText}`);
    }
    if (!fieldsResponse.ok) {
      const errorText = await fieldsResponse.text();
      throw new Error(`Could not load field metadata for "${listName}" (${fieldsResponse.status}): ${errorText}`);
    }

    const viewData = await viewResponse.json() as { ViewQuery?: string };
    const fieldsData = await fieldsResponse.json() as {
      value?: { InternalName?: string; Title?: string; StaticName?: string; TypeAsString?: string }[]
    };
    const fields = fieldsData.value || [];
    const availableFields = new Set(fields
      .map(field => field.InternalName)
      .filter((name): name is string => !!name));
    const viewQuery = this.combineCamlFilters(
      viewData.ViewQuery || '',
      this.buildCamlFilter(filterConditions)
    );
    const requestedFieldNames = new Set(fieldNames.map(name => name.toLowerCase()));
    const selectedInternalNames = fields
      .filter(field => field.TypeAsString === 'URL' || [field.InternalName, field.Title, field.StaticName]
        .some(name => name && requestedFieldNames.has(name.toLowerCase())))
      .map(field => field.InternalName)
      .filter((name): name is string => !!name && availableFields.has(name));
    const viewFields = Array.from(new Set(['ID', ...selectedInternalNames]))
      .map(fieldName => `<FieldRef Name="${fieldName}" />`)
      .join('');
    const response = await this.props.spHttpClient.post(
      `${listUrl}/RenderListDataAsStream`,
      SPHttpClient.configurations.v1,
      {
        headers: { 'Content-Type': 'application/json;odata=verbose' },
        body: JSON.stringify({
          parameters: { ViewXml: `<View><Query>${viewQuery}</Query><ViewFields>${viewFields}</ViewFields></View>` }
        })
      }
    );
    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Could not load items from "${listName}" (${response.status}): ${errorText}`);
    }

    const data = await response.json() as { Row?: Record<string, unknown>[] };
    return (data.Row || []).map(row => {
      const normalizedRow = { ...row };
      fields.forEach(field => {
        if (!field.InternalName) return;
        const aliases = [field.InternalName, field.StaticName, field.Title]
          .filter((alias): alias is string => !!alias);
        const value = this.getRowValue(row, ...aliases.flatMap(alias => [
          alias,
          `${alias}.`,
          `${alias}0`,
          `${alias}OWSDATE`
        ]));
        if (value !== undefined) {
          normalizedRow[field.InternalName] = value;
          if (field.StaticName) normalizedRow[field.StaticName] = value;
        }
      });
      return normalizedRow;
    });
  }

  private getRowValue(row: Record<string, unknown>, ...fieldNames: string[]): unknown {
    for (const fieldName of fieldNames) {
      const value = row[fieldName];
      if (value !== undefined && value !== null && String(value).trim() !== '') {
        return value;
      }
    }
    return undefined;
  }

  private getRowText(row: Record<string, unknown>, ...fieldNames: string[]): string {
    let value = this.getRowValue(row, ...fieldNames);
    if (value instanceof Date) {
      return isNaN(value.getTime()) ? '' : value.toISOString();
    }
    if (value && typeof value === 'object') {
      const dateValue = value as { Value?: unknown; value?: unknown; DateTime?: unknown; dateTime?: unknown };
      value = dateValue.Value ?? dateValue.value ?? dateValue.DateTime ?? dateValue.dateTime;
    }
    if (typeof value === 'string' || typeof value === 'number') return String(value);
    return '';
  }

  private getRowLink(row: Record<string, unknown>, ...fieldNames: string[]): string {
    const value = this.getRowValue(row, ...fieldNames);
    if (typeof value === 'string') return value.trim();
    if (value && typeof value === 'object') {
      const link = value as { Url?: unknown; url?: unknown };
      return String(link.Url || link.url || '').trim();
    }
    return '';
  }

  private resolvePhotoUrl(row: Record<string, unknown>, listName: string): string {
    const resolveImageField = (fieldName: string): string => {
      let imageValue = this.getRowValue(row, fieldName);
      if (typeof imageValue === 'string') {
        const text = imageValue.trim();
        if (!text) return '';
        if (text.startsWith('{') || text.startsWith('[')) {
          try {
            imageValue = JSON.parse(text) as unknown;
          } catch (error) {
            console.warn(`[GetUpdated] Could not parse ${fieldName} image field:`, error);
            return text;
          }
        } else {
          return text;
        }
      }

      const image = Array.isArray(imageValue) ? imageValue[0] : imageValue;
      if (image && typeof image === 'object') {
        const imageData = image as { Url?: unknown; serverUrl?: unknown; serverRelativeUrl?: unknown; fileName?: unknown };
        if (imageData.Url) return String(imageData.Url);
        if (imageData.serverUrl && imageData.serverRelativeUrl) {
          return `${imageData.serverUrl}${imageData.serverRelativeUrl}`;
        }
        if (imageData.serverRelativeUrl) return String(imageData.serverRelativeUrl);
        if (imageData.fileName) {
          const id = this.getRowValue(row, 'ID', 'Id');
          const fileRef = this.getRowText(row, 'FileRef');
          const attachmentList = fileRef ? fileRef.split('/').slice(-2, -1)[0] : listName;
          return `${this.parentEnglishUrl}/Lists/${encodeURIComponent(attachmentList)}/Attachments/${id}/${encodeURIComponent(String(imageData.fileName))}`;
        }
      }

      const serverUrl = this.getRowText(row, `${fieldName}.serverUrl`);
      const serverRelativeUrl = this.getRowText(row, `${fieldName}.serverRelativeUrl`);
      if (serverUrl && serverRelativeUrl) return `${serverUrl}${serverRelativeUrl}`;
      if (serverRelativeUrl) return serverRelativeUrl;

      const fileName = this.getRowText(row, `${fieldName}.fileName`);
      if (fileName) {
        const id = this.getRowValue(row, 'ID', 'Id');
        const fileRef = this.getRowText(row, 'FileRef');
        const attachmentList = fileRef ? fileRef.split('/').slice(-2, -1)[0] : listName;
        return `${this.parentEnglishUrl}/Lists/${encodeURIComponent(attachmentList)}/Attachments/${id}/${encodeURIComponent(fileName)}`;
      }
      return '';
    };

    for (const fieldName of ['Thumbnail', 'Photos', 'ImageUrl']) {
      const imageUrl = resolveImageField(fieldName);
      if (imageUrl) return imageUrl;
    }

    for (const [fieldName, value] of Object.entries(row)) {
      if (!/thumbnail|photo|image|picture|cover/i.test(fieldName) &&
          !/\.(png|jpe?g|gif|webp)(?:[?#]|$)/i.test(String(
            value && typeof value === 'object' ? (value as { Url?: unknown }).Url || '' : value || ''
          ))) {
        continue;
      }
      if (value && typeof value === 'object' && !Array.isArray(value)) {
        const url = (value as { Url?: unknown }).Url;
        if (url) return String(url);
      }
    }
    return '';
  }

  private getRowDisplayText(row: Record<string, unknown>, ...fieldNames: string[]): string {
    const value = this.getRowValue(row, ...fieldNames);
    if (typeof value === 'string' || typeof value === 'number') return String(value);
    if (value && typeof value === 'object') {
      const link = value as { Description?: unknown; description?: unknown; Value?: unknown; value?: unknown; Title?: unknown; title?: unknown };
      const displayText = link.Description ?? link.description ?? link.Value ?? link.value ?? link.Title ?? link.title;
      return typeof displayText === 'string' || typeof displayText === 'number' ? String(displayText) : '';
    }
    return '';
  }

  private async enrichRowsWithAttachmentPhotos(
    listName: string,
    rows: Record<string, unknown>[]
  ): Promise<Record<string, unknown>[]> {
    const rowsMissingPhotos = rows.filter(row => !this.resolvePhotoUrl(row, listName));
    if (rowsMissingPhotos.length === 0) return rows;

    const ids = rowsMissingPhotos
      .map(row => Number(this.getRowValue(row, 'ID', 'Id')))
      .filter(id => Number.isInteger(id) && id > 0);
    if (ids.length === 0) return rows;

    try {
      const encodedListName = encodeURIComponent(listName);
      const attachmentRows: { Id?: number; AttachmentFiles?: { FileName?: string; ServerRelativeUrl?: string }[] }[] = [];
      const batchSize = 20;
      for (let start = 0; start < ids.length; start += batchSize) {
        const batchIds = ids.slice(start, start + batchSize);
        const filter = batchIds.map(id => `Id eq ${id}`).join(' or ');
        const url = `${this.parentEnglishUrl}/_api/web/lists/getbytitle('${encodedListName}')/items` +
          `?$select=Id,AttachmentFiles/FileName,AttachmentFiles/ServerRelativeUrl` +
          `&$expand=AttachmentFiles&$filter=${encodeURIComponent(filter)}`;
        const response = await this.props.spHttpClient.get(url, SPHttpClient.configurations.v1);
        if (!response.ok) {
          const errorText = await response.text();
          throw new Error(`Could not load attachments from "${listName}" (${response.status}): ${errorText}`);
        }
        const data = await response.json() as { value?: typeof attachmentRows };
        attachmentRows.push(...(data.value || []));
      }

      const attachmentsById = new Map<number, string>();
      attachmentRows.forEach(item => {
        const imageAttachment = (item.AttachmentFiles || []).find(attachment =>
          /\.(png|jpe?g|gif|webp)$/i.test(attachment.FileName || '')
        );
        if (item.Id && imageAttachment?.ServerRelativeUrl) {
          attachmentsById.set(item.Id, imageAttachment.ServerRelativeUrl);
        }
      });

      return rows.map(row => {
        if (this.resolvePhotoUrl(row, listName)) return row;
        const id = Number(this.getRowValue(row, 'ID', 'Id'));
        const attachmentUrl = attachmentsById.get(id);
        return attachmentUrl ? { ...row, Photos: attachmentUrl } : row;
      });
    } catch (error) {
      console.warn(`[GetUpdated] Could not resolve image attachments for "${listName}":`, error);
      return rows;
    }
  }

  private async loadAll(isArabic?: boolean): Promise<void> {
    console.log('[GetUpdated] 📊 Loading all data (isArabic:', isArabic, ')');
    this.setState({ loading: true });
    await Promise.all([
      this.fetchEvents(isArabic),
      this.fetchNews(isArabic),
      this.fetchAnnouncements(isArabic)
    ]);
    this.setState({ loading: false });
    console.log('[GetUpdated] 📊 All data fetch complete. State:', {
      eventsCount: this.state.events.length,
      newsCount: this.state.news.length,
      announcementsCount: this.state.announcements.length
    });
  }

  private async fetchEvents(isArabic?: boolean): Promise<void> {
    try {
      const rows = await this.enrichRowsWithAttachmentPhotos(
        'Upcoming Events',
        await this.getApprovedItemsFromView('Upcoming Events', this.props.eventsFilterConditions, [
          'ID', 'Title', 'ArabicTitle', 'Arabic_Title', 'Description', 'ArabicDescription', 'Arabic_Description',
          'StartDate', 'EndDate', 'Location', 'ArabicLocation', 'Arabic_Location', 'LocationMapPin', 'Thumbnail', 'Photos', 'ImageUrl', 'FileRef', 'Link'
        ])
      );
      const items: EventItem[] = rows.map(row => {
        const title = this.getRowText(row, 'Title');
        const arabicTitle = this.getRowText(row, 'ArabicTitle', 'Arabic_Title', 'Arabic_x005f_Title');
        const description = this.getRowText(row, 'Description');
        const arabicDescription = this.getRowText(row, 'ArabicDescription', 'Arabic_Description', 'Arabic_x005f_Description');
        const startDate = this.getRowText(row, 'StartDate', 'StartDate0', 'StartDate_x0020_Date');
        return {
          ID: Number(this.getRowValue(row, 'ID', 'Id')),
          Title: isArabic && arabicTitle ? arabicTitle : title,
          ArabicTitle: arabicTitle,
          Description: isArabic && arabicDescription ? arabicDescription : description,
          ArabicDescription: arabicDescription,
          ImageUrl: this.resolvePhotoUrl(row, 'Upcoming Events') || this.fallbackImageUrl,
          Date: startDate,
          StartTime: startDate,
          EndTime: this.getRowText(row, 'EndDate'),
          Location: isArabic
            ? this.getRowDisplayText(row, 'ArabicLocation', 'Arabic_Location', 'Arabic_x005f_Location', 'Location')
            : this.getRowDisplayText(row, 'Location'),
          LocationMapPin: this.getRowLink(row, 'LocationMapPin', 'LocationMapPin.', 'LocationMapPin0', 'Location_x0020_Map_x0020_Pin', 'Location_x0020_Map_x0020_Pin.', 'LocationMap'),
          Link: this.getRowLink(row, 'Link')
        };
      });

      console.log('[GetUpdated] 📅 Upcoming Events: count =', items.length);
      this.setState({ events: items });
    } catch (error) {
      console.error('[GetUpdated] ❌ Upcoming Events fetch failed:', error);
      this.setState({ events: [] });
    }
  }

  private async fetchNews(isArabic?: boolean): Promise<void> {
    try {
      const rows = await this.enrichRowsWithAttachmentPhotos(
        'News',
        await this.getApprovedItemsFromView('News', this.props.newsFilterConditions, [
          'ID', 'Title', 'ArabicTitle', 'Arabic_Title', 'Summary', 'ArabicSummary', 'Arabic_Summary',
          'Date', 'Thumbnail', 'Photos', 'ImageUrl', 'FileRef'
        ])
      );
      const items: NewsItem[] = rows.map(row => {
        const title = this.getRowText(row, 'Title');
        const arabicTitle = this.getRowText(row, 'ArabicTitle', 'Arabic_Title', 'Arabic_x005f_Title');
        const summary = this.getRowText(row, 'Summary');
        const arabicSummary = this.getRowText(row, 'ArabicSummary', 'Arabic_Summary', 'Arabic_x005f_Summary');
        return {
          ID: Number(this.getRowValue(row, 'ID', 'Id')),
          Title: isArabic && arabicTitle ? arabicTitle : title,
          ArabicTitle: arabicTitle,
          Description: isArabic && arabicSummary ? arabicSummary : summary,
          ArabicDescription: arabicSummary,
          ImageUrl: this.resolvePhotoUrl(row, 'News') || this.fallbackImageUrl,
          Date: this.getRowText(row, 'Date', 'date', 'Date0')
        };
      });

      console.log('[GetUpdated] 📰 News: count =', items.length);
      this.setState({ news: items });
    } catch (error) {
      console.error('[GetUpdated] ❌ News fetch failed:', error);
      this.setState({ news: [] });
    }
  }

  private async fetchAnnouncements(isArabic?: boolean): Promise<void> {
    try {
      const rows = await this.getApprovedItemsFromView('Announcements', this.props.announcementsFilterConditions, [
        'ID', 'Title', 'ArabicTitle', 'Arabic_Title', 'Summary', 'ArabicSummary', 'Arabic_Summary',
        'Date', 'ExpiryDate', 'Location', 'ArabicLocation', 'Arabic_Location'
      ]);
      const items: AnnouncementItem[] = rows.map(row => {
        const title = this.getRowText(row, 'Title');
        const arabicTitle = this.getRowText(row, 'ArabicTitle', 'Arabic_Title', 'Arabic_x005f_Title');
        const summary = this.getRowText(row, 'Summary');
        const arabicSummary = this.getRowText(row, 'ArabicSummary', 'Arabic_Summary', 'Arabic_x005f_Summary');
        return {
          ID: Number(this.getRowValue(row, 'ID', 'Id')),
          Title: isArabic && arabicTitle ? arabicTitle : title,
          ArabicTitle: arabicTitle,
          Description: isArabic && arabicSummary ? arabicSummary : summary,
          ArabicDescription: arabicSummary,
          Date: this.getRowText(row, 'Date', 'date', 'Date0', 'DateOWSDATE'),
          ExpiryDate: this.getRowText(row, 'ExpiryDate', 'ExpiryDate0'),
          Location: isArabic
            ? this.getRowDisplayText(row, 'ArabicLocation', 'Arabic_Location', 'Arabic_x005f_Location', 'Location')
            : this.getRowDisplayText(row, 'Location')
        };
      });

      console.log('[GetUpdated] 📢 Announcements: count =', items.length);
      this.setState({ announcements: items });
    } catch (error) {
      console.error('[GetUpdated] ❌ Announcements fetch failed:', error);
      this.setState({ announcements: [] });
    }
  }

  private setActiveTab = (key: TabKey): void => {
    this.setState({ activeTab: key });
  };

  private renderTabs(): React.ReactNode {
    const { tabs, activeTab } = this.state;
    
    // Ensure "All" tab is first in Arabic
    let orderedTabs = tabs;
    if (this.state.isArabic) {
      // Find the "All" tab and put it first
      const allTab = tabs.find(tab => tab.key === 'All');
      const otherTabs = tabs.filter(tab => tab.key !== 'All');
      orderedTabs = allTab ? [allTab, ...otherTabs] : tabs;
    }

    // Get the appropriate View All URL based on active tab
    const getViewAllUrl = (): string => {
      switch (activeTab) {
        case 'Events':
          return this.props.eventsViewAllUrl || '#';
        case 'News':
          return this.props.newsViewAllUrl || '#';
        case 'Announcements':
          return this.props.announcementsViewAllUrl || '#';
        default:
          return '#';
      }
    };

    // Hide View All button when on "All" tab
    const showViewAllButton = activeTab !== 'All';
    
    return (
      <div className="gu-tabs-container">
        <div className="gu-tabs">
          {orderedTabs.map(t => (
            <button
              key={t.key}
              className={`gu-tab ${activeTab === t.key ? 'gu-tab--active' : ''}`}
              onClick={() => this.setActiveTab(t.key)}
            >
              {this.getTabTitle(t.key, t.title)}
            </button>
          ))}
        </div>
        {showViewAllButton && (
          <a className="gu-view-all" href={getViewAllUrl()} data-interception="off">{this.getViewAllText()}</a>
        )}
      </div>
    );
  }

  private formatTimeRange(start?: string, end?: string): string {
    if (!start || !end) return '';
    try {
      const s = new Date(start);
      const e = new Date(end);
      const fmt = (d: Date): string => {
        const hours = d.getHours();
        const hh = hours % 12 || 12;
        const mm = d.getMinutes();
        const h2 = hh < 10 ? `0${hh}` : String(hh);
        const m2 = mm < 10 ? `0${mm}` : String(mm);
        return `${h2}:${m2} ${hours >= 12 ? 'PM' : 'AM'}`;
      };
      return `${fmt(s)} - ${fmt(e)}`;
    } catch {
      return '';
    }
  }

  private mapToUnifiedForActiveTab(): UnifiedItem[] {
    const isArabic = this.state.isArabic;
    let items: UnifiedItem[] = [];
    if (this.state.activeTab === 'All') {
      // Aggregate items from all three lists
      const eventItems: UnifiedItem[] = (this.state.events || []).map(e => ({
        id: e.ID,
        type: 'event',
        title: isArabic ? (e.ArabicTitle || e.Title) : e.Title,
        arabicTitle: e.ArabicTitle,
        description: isArabic ? (e.ArabicDescription || e.Description) : e.Description,
        arabicDescription: e.ArabicDescription,
        date: e.Date,
        start: e.StartTime,
        end: e.EndTime,
        imageUrl: e.ImageUrl,
        location: e.Location,
        locationMapPin: e.LocationMapPin,
        link: e.Link
      }));
      const newsItems: UnifiedItem[] = (this.state.news || []).map(n => ({
        id: n.ID,
        type: 'news',
        title: isArabic ? (n.ArabicTitle || n.Title) : n.Title,
        arabicTitle: n.ArabicTitle,
        description: isArabic ? (n.ArabicDescription || n.Description) : n.Description,
        arabicDescription: n.ArabicDescription,
        date: n.Date,
        imageUrl: n.ImageUrl
      }));
      const announcementItems: UnifiedItem[] = (this.state.announcements || []).map(a => ({
        id: a.ID,
        type: 'announcement',
        title: isArabic ? (a.ArabicTitle || a.Title) : a.Title,
        arabicTitle: a.ArabicTitle,
        description: isArabic ? (a.ArabicDescription || a.Description) : a.Description,
        arabicDescription: a.ArabicDescription,
        date: a.Date,
        location: a.Location
      }));

      // Implement slot-based configuration: each slot (0,1,2,3) has a specific type
      
      // Sort each type by date first (newest first)
      const sortedAnnouncements = announcementItems.sort((a, b) => {
        const dateA = a.date ? new Date(a.date).getTime() : 0;
        const dateB = b.date ? new Date(b.date).getTime() : 0;
        return dateB - dateA;
      });
      
      const sortedNews = newsItems.sort((a, b) => {
        const dateA = a.date ? new Date(a.date).getTime() : 0;
        const dateB = b.date ? new Date(b.date).getTime() : 0;
        return dateB - dateA;
      });
      
      const sortedEvents = eventItems.sort((a, b) => {
        const dateA = a.date ? new Date(a.date).getTime() : 0;
        const dateB = b.date ? new Date(b.date).getTime() : 0;
        return dateB - dateA;
      });
      
      // Create type collections for easy access
      const typeCollections = {
        'announcement': sortedAnnouncements,
        'news': sortedNews,
        'event': sortedEvents
      };
      
      // Build items based on slot configuration
      const slotItems: UnifiedItem[] = [];
      const slotConfig = this.state.slotConfig || ['announcement', 'news', 'announcement', 'event'];
      
      for (let slotIndex = 0; slotIndex < 4; slotIndex++) {
        const requiredType = slotConfig[slotIndex];
        const availableItems = typeCollections[requiredType as ItemType] || [];
        
        if (availableItems.length > 0) {
          // Take the next available item of this type (already sorted by date)
          const itemToUse = availableItems[slotItems.filter(item => item.type === requiredType).length];
          if (itemToUse) {
            slotItems.push(itemToUse);
            console.log(`Slot ${slotIndex}: ${requiredType} - ${itemToUse.title}`);
          } else {
            // No more items of this type available, try to fill with any available type
            const fallbackItems = [...sortedAnnouncements, ...sortedNews, ...sortedEvents]
              .filter(item => !slotItems.some(slotItem => slotItem.id === item.id && slotItem.type === item.type))
              .sort((a, b) => {
                const dateA = a.date ? new Date(a.date).getTime() : 0;
                const dateB = b.date ? new Date(b.date).getTime() : 0;
                return dateB - dateA;
              });
            
            if (fallbackItems.length > 0) {
              slotItems.push(fallbackItems[0]);
              console.log(`Slot ${slotIndex}: fallback to ${fallbackItems[0].type} - ${fallbackItems[0].title}`);
            }
          }
        } else {
          // No items of required type, try to fill with any available type
          const fallbackItems = [...sortedAnnouncements, ...sortedNews, ...sortedEvents]
            .filter(item => !slotItems.some(slotItem => slotItem.id === item.id && slotItem.type === item.type))
            .sort((a, b) => {
              const dateA = a.date ? new Date(a.date).getTime() : 0;
              const dateB = b.date ? new Date(b.date).getTime() : 0;
              return dateB - dateA;
            });
          
          if (fallbackItems.length > 0) {
            slotItems.push(fallbackItems[0]);
            console.log(`Slot ${slotIndex}: fallback to ${fallbackItems[0].type} - ${fallbackItems[0].title}`);
          }
        }
      }
      
      items = slotItems;
    } else if (this.state.activeTab === 'Events') {
      items = (this.state.events || []).map(e => ({
        id: e.ID,
        type: 'event',
        title: isArabic ? (e.ArabicTitle || e.Title) : e.Title,
        arabicTitle: e.ArabicTitle,
        description: isArabic ? (e.ArabicDescription || e.Description) : e.Description,
        arabicDescription: e.ArabicDescription,
        date: e.Date,
        start: e.StartTime,
        end: e.EndTime,
        imageUrl: e.ImageUrl,
        location: e.Location,
        locationMapPin: e.LocationMapPin,
        link: e.Link
      }));
    } else if (this.state.activeTab === 'News') {
      items = (this.state.news || []).map(n => ({
        id: n.ID,
        type: 'news',
        title: isArabic ? (n.ArabicTitle || n.Title) : n.Title,
        arabicTitle: n.ArabicTitle,
        description: isArabic ? (n.ArabicDescription || n.Description) : n.Description,
        arabicDescription: n.ArabicDescription,
        date: n.Date,
        imageUrl: n.ImageUrl
      }));
    } else {
      items = (this.state.announcements || []).map(a => ({
        id: a.ID,
        type: 'announcement',
        title: isArabic ? (a.ArabicTitle || a.Title) : a.Title,
        arabicTitle: a.ArabicTitle,
        description: isArabic ? (a.ArabicDescription || a.Description) : a.Description,
        arabicDescription: a.ArabicDescription,
        date: a.Date,
        location: a.Location
      }));
    }
    
    console.log('[GetUpdated] 🎯 Rendering', items.length, 'items for tab:', this.state.activeTab);
    return items;
  }

  // private renderUnifiedList(): React.ReactNode {
  //   const items = this.mapToUnifiedForActiveTab();
  //   const first = items[0];
  //   const rest = items.slice(1, 4);
  //   const hasHeroImage = first && !!first.imageUrl && first.type !== 'announcement';
  //   const isAllTab = this.state.activeTab === 'All';
  //   return (
  //     <div className={`gu-section gu-section--${isAllTab ? 'unified' : this.state.activeTab.toLowerCase()}`}>
  //       {first && (
  //         <div className={`gu-hero-card ${hasHeroImage ? '' : 'gu-card--no-image'}`}>
  //           {hasHeroImage && (
  //             <div className="gu-hero-image" style={{ backgroundImage: `url(${first.imageUrl || ''})` }} />
  //           )}
  //           <div className="gu-hero-content">
  //             <div className="gu-hero-title">{first.title}</div>
  //             <div className="gu-hero-desc">{this.stripHtmlTags(first.description || '')}</div>
  //             <div className="gu-hero-meta">
  //               {isAllTab && (
  //                 <span className={`gu-chip gu-chip--${first.type}`}>{first.type}</span>
  //               )}
  //               {(first.type === 'event') && (
  //                 <>
  //                   <span className="gu-icon-time" />
  //                   <span>{this.formatTimeRange(first.start, first.end)}</span>
  //                 </>
  //               )}
  //               {(first.type === 'announcement') && first.date && (
  //                 <>
  //                   <span className="gu-icon-time" />
  //                   <span>{this.formatTimeOnly(first.date)}</span>
  //                 </>
  //               )}
  //               <span className="gu-icon-date" />
  //               <span>{first.date ? this.formatDate(first.date) : ''}</span>
  //             </div>
  //             <a className="gu-hero-link" href={first.link || '#'}>{this.getLearnMoreText()}</a>
  //           </div>
  //         </div>
  //       )}
  //       <div className="gu-list">
  //         {rest.map(item => {
  //           const hasThumb = !!item.imageUrl && item.type !== 'announcement';
  //           return (
  //             <div className="gu-list-item" key={`${item.type}-${item.id}`}>
  //               {hasThumb && <div className="gu-thumb" style={{ backgroundImage: `url(${item.imageUrl || ''})` }} />}
  //               <div className="gu-list-content">
  //                 <div className="gu-list-title">{item.title}</div>
  //                 <div className="gu-list-desc">{item.description || ''}</div>
  //                 <div className="gu-list-meta">
  //                   {isAllTab && (
  //                     <span className={`gu-chip gu-chip--${item.type}`}>{item.type}</span>
  //                   )}
  //                   {item.type === 'event' && (
  //                     <>
  //                       <span className="gu-icon-time" />
  //                       <span>{this.formatTimeRange(item.start, item.end)}</span>
  //                     </>
  //                   )}
  //                   {item.type === 'announcement' && item.date && (
  //                     <>
  //                       <span className="gu-icon-time" />
  //                       <span>{this.formatTimeOnly(item.date)}</span>
  //                     </>
  //                   )}
  //                   <span className="gu-icon-date" />
  //                   <span>{item.date ? this.formatDate(item.date) : ''}</span>
  //                 </div>
  //                 <a className="gu-list-link" href={item.link || '#'}>{this.getLearnMoreText()}</a>
  //               </div>
  //             </div>
  //           );
  //         })}
  //       </div>
  //     </div>
  //   );
  // }

  public render(): React.ReactElement<IGetUpdatedProps> {
    const { isArabic } = this.state;
    const items = this.mapToUnifiedForActiveTab();
    const hasItems = items && items.length > 0;
    const noItemsHtml = this.getNoItemsHtml();

    return (
      <section className={`gu-get-updated ${isArabic ? 'rtl' : ''}`}>
        <div className="gu-header">
          <div className="gu-title-container">
            <div className="gu-title">{this.getMainTitle()}</div>
            <div className="gu-title-line">
              <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C"/>
              </svg>
            </div>
          </div>
          <div className="gu-subtitle" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getMainSubtitle()}</div>
          {this.renderTabs()}
        </div>
        {hasItems ? (
          <div className="gu-content">
            <div className="gu-hero-section">
              {this.renderHeroCard()}
            </div>
            <div className="gu-list-section">
              {this.renderList()}
            </div>
          </div>
        ) : (
          <div dangerouslySetInnerHTML={{ __html: noItemsHtml }} />
        )}
      </section>
    );
  }


  private renderHeroCard(): React.ReactNode {
    const items = this.mapToUnifiedForActiveTab();
    const first = items[0];
    const hasHeroImage = first && !!first.imageUrl && first.type !== 'announcement';
    const isAllTab = this.state.activeTab === 'All';

    if (!first) {
      console.log('[GetUpdated] ⚠️ No items to display');
      return null;
    }

    return (
      <div className={`gu-hero-card ${hasHeroImage ? '' : 'gu-card--no-image'}`} data-type={first.type}>
        {hasHeroImage && (
          <div className="gu-hero-image" style={{ backgroundImage: `url(${first.imageUrl || ''})` }} />
        )}
         {isAllTab && (
           <div className={`gu-hero-tag gu-hero-tag--${first.type}`}>{this.capitalizeType(first.type)}</div>
         )}
        <div className="gu-hero-content">
          <div className="gu-hero-title">{this.getDisplayText(first.title)}</div>
          <div className="gu-hero-desc" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getDisplayText(this.stripHtmlTags(first.description || ''))}</div>
          {this.renderLocation(first)}
          <div className="gu-hero-meta">
            <div className="gu-hero-datetime">
              {(first.type === 'event' || first.type === 'announcement') && first.date && (
                <div className="gu-time-group">
                  <span className="gu-icon-time" />
                  <span className="gu-time-text">{first.type === 'event'
                    ? this.formatTimeRange(first.start, first.end)
                    : this.formatTimeOnly(first.date)}</span>
                </div>
              )}
              <div className="gu-date-group">
                <span className="gu-icon-date" />
                <span>{this.formatDate(first.date || '')}</span>
              </div>
            </div>
            <a className="gu-hero-link" href={this.getItemDetailUrl(first)} data-interception="off">{this.getLearnMoreText()}</a>
          </div>
        </div>
      </div>
    );
  }

  private renderLocation(item: UnifiedItem): React.ReactNode {
    if (!item.location) return null;

    const location = <span className="gu-location-text">{item.location}</span>;
    return (
      <div className="gu-date-group gu-location-group">
        <span
          className="gu-icon-location"
          style={{
            backgroundImage: 'url(https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/Assets/DubaiHealth/images/location.svg)',
            backgroundRepeat: 'no-repeat',
            backgroundPosition: 'center',
            backgroundSize: 'contain',
            display: 'inline-block',
            width: '18px',
            height: '18px',
            flexShrink: 0
          }}
        />
        {item.locationMapPin
          ? <a href={item.locationMapPin} target="_blank" rel="noopener noreferrer">{location}</a>
          : location}
      </div>
    );
  }

  private getNotListedText(): string {
    return this.state.isArabic ? 'غير مذكور' : 'Not Listed';
  }

  private getDisplayText(value: string): string {
    return value && value.trim() ? value : this.getNotListedText();
  }

  private renderList(): React.ReactNode {
    const items = this.mapToUnifiedForActiveTab();
    const rest = items.slice(1, 4);
    const isAllTab = this.state.activeTab === 'All';

    return (
      <div className="gu-list">
        {rest.map(item => {
          if (item.type === 'news') {
            return (
              <div className="gu-list-item" key={`${item.type}-${item.id}`} data-type={item.type}>
                <div className="gu-thumb" style={{ backgroundImage: `url(${item.imageUrl || ''})` }}>
                  <div className="gu-news-title">{this.getDisplayText(item.title)}</div>
                </div>
                <div className="gu-list-content">
                   {isAllTab && (
                     <div className={`gu-list-tag gu-list-tag--${item.type}`}>{this.capitalizeType(item.type)}</div>
                   )}
                  <div className="gu-list-desc" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getDisplayText(this.stripHtmlTags(item.description || ''))}</div>
                  <div className="gu-list-meta">
                    <div className="gu-datetime-group">
                      <div className="gu-date-group">
                        <span className="gu-icon-date" />
                        <span>{this.formatDate(item.date || '')}</span>
                      </div>
                    </div>
                    <a className="gu-list-link" href={this.getItemDetailUrl(item)} data-interception="off">{this.getLearnMoreText()}</a>
                  </div>
                </div>
              </div>
            );
          } else if (item.type === 'announcement') {
            return (
              <div className="gu-list-item" key={`${item.type}-${item.id}`} data-type={item.type}>
                <div className="gu-list-content">
                  <div className="gu-announcement-header">
                    <div className="gu-announcement-title">{this.getDisplayText(item.title)}</div>

                   {isAllTab && (
                     <div className={`gu-list-tag gu-list-tag--${item.type}`}>{this.capitalizeType(item.type)}</div>
                   )}
                  </div>
                  <div className="gu-list-desc" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getDisplayText(this.stripHtmlTags(item.description || ''))}</div>
                  <div className="gu-list-meta">
                    <div className="gu-datetime-group">
                      {item.date && (
                        <div className="gu-time-group">
                          <span className="gu-icon-time" />
                          <span className="gu-time-text">{this.formatTimeOnly(item.date)}</span>
                        </div>
                      )}
                      <div className="gu-date-group">
                        <span className="gu-icon-date" />
                        <span>{this.formatDate(item.date || '')}</span>
                      </div>
                      {this.renderLocation(item)}
                    </div>
                    <a className="gu-list-link" href={this.getItemDetailUrl(item)} data-interception="off">{this.getLearnMoreText()}</a>
                  </div>
                </div>
              </div>
            );
          } else if (item.type === 'event') {
            return (
              <div className="gu-list-item" key={`${item.type}-${item.id}`} data-type={item.type}>
                <div className="gu-thumb" style={{ backgroundImage: `url(${item.imageUrl || ''})` }}>
                  <div className="gu-event-title">{this.getDisplayText(item.title)}</div>
                </div>
                <div className="gu-list-content">
                   {isAllTab && (
                     <div className={`gu-list-tag gu-list-tag--${item.type}`}>{this.capitalizeType(item.type)}</div>
                   )}
                  <div className="gu-list-desc" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getDisplayText(this.stripHtmlTags(item.description || ''))}</div>
                   <div className="gu-list-meta">
                    <div className="gu-datetime-group">
                      <div className="gu-time-group">
                        <span className="gu-icon-time" />
                        <span className="gu-time-text">{this.formatTimeRange(item.start, item.end)}</span>
                      </div>
                      <div className="gu-date-group">
                        <span className="gu-icon-date" />
                        <span>{this.formatDate(item.date || '')}</span>
                      </div>
                      {this.renderLocation(item)}
                    </div>
                    <a className="gu-list-link" href={this.getItemDetailUrl(item)} data-interception="off">{this.getLearnMoreText()}</a>
                  </div>
                </div>
              </div>
            );
          } else {
            // Other types - keep original layout
            const hasThumb = !!item.imageUrl && (item.type === 'event' || item.type === 'news');
            return (
              <div className="gu-list-item" key={`${item.type}-${item.id}`} data-type={item.type}>
                {hasThumb && <div className="gu-thumb" style={{ backgroundImage: `url(${item.imageUrl || ''})` }} />}
                <div className="gu-list-content">
                   {isAllTab && (
                     <div className={`gu-list-tag gu-list-tag--${item.type}`}>{this.capitalizeType(item.type)}</div>
                   )}
                  <div className="gu-list-title">{this.getDisplayText(item.title)}</div>
                  <div className="gu-list-desc" style={{ textAlign: this.state.isArabic ? 'right' : 'left' }}>{this.getDisplayText(this.stripHtmlTags(item.description || ''))}</div>
                  <div className="gu-list-meta">
                    <div className="gu-datetime-group">
                      <div className="gu-date-group">
                        <span className="gu-icon-date" />
                        <span>{this.formatDate(item.date || '')}</span>
                      </div>
                    </div>
                    <a className="gu-list-link" href={this.getItemDetailUrl(item)} data-interception="off">{this.getLearnMoreText()}</a>
                  </div>
                </div>
              </div>
            );
          }
        })}
      </div>
    );
  }

  private stripHtmlTags(html: string): string {
    if (!html) return '';
    // Create a temporary div element to parse HTML
    const temp = document.createElement('div');
    temp.innerHTML = html;
    return temp.textContent || temp.innerText || '';
  }

  private formatTimeOnly(dateStr: string): string {
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return '';
    const hours = date.getHours();
    const hour12 = hours % 12 || 12;
    const hour = hour12 < 10 ? `0${hour12}` : String(hour12);
    const minutes = date.getMinutes() < 10 ? `0${date.getMinutes()}` : String(date.getMinutes());
    return `${hour}:${minutes} ${hours >= 12 ? 'PM' : 'AM'}`;
  }

  private formatDate(dateStr: string): string {
    const dateOnly = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
    const sharePointDate = /^\/Date\((-?\d+)(?:[+-]\d+)?\)\/$/.exec(dateStr);
    const d = dateOnly
      ? new Date(Number(dateOnly[1]), Number(dateOnly[2]) - 1, Number(dateOnly[3]))
      : sharePointDate
        ? new Date(Number(sharePointDate[1]))
        : new Date(dateStr);
    if (isNaN(d.getTime())) return this.getNotListedText();
    const day = d.getDate() < 10 ? `0${d.getDate()}` : String(d.getDate());
    const year = String(d.getFullYear());
    const englishMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const arabicMonths = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
    const month = this.state.isArabic ? arabicMonths[d.getMonth()] : englishMonths[d.getMonth()];
    return `${day} ${month} ${year}`;
  }

  private capitalizeType(type: string): string {
    const { isArabic } = this.state;
    switch (type.toLowerCase()) {
      case 'news':
        return isArabic ? 'أخبار' : 'News';
      case 'announcement':
        return isArabic ? 'إعلان' : 'Announcement';
      case 'event':
        return isArabic ? 'فعالية' : 'Event';
      default:
        return isArabic ? type : type.charAt(0).toUpperCase() + type.slice(1);
    }
  }

  private getTabTitle(key: TabKey, englishTitle: string): string {
    const { isArabic } = this.state;
    
    // If not Arabic, return the English title (which could be dynamic from SharePoint)
    if (!isArabic) return englishTitle;
    
    // For Arabic, use predefined translations for known list types
    // The "All" tab always stays as "الكل"
    switch (key) {
      case 'All':
        return 'الكل';
      case 'Events':
        // For Events tab, we could use a more generic translation since the list name might vary
        // But for now, keep the specific "Upcoming Events" translation
        return 'الفعاليات القادمة';
      case 'News':
        return 'الأخبار';
      case 'Announcements':
        return 'الإعلانات';
      default:
        // For any unexpected tab types, return the English title as fallback
        return englishTitle;
    }
  }

  private getMainTitle(): string {
    return this.state.isArabic ? 'تحديثات' : 'Get Updated';
  }

  private getMainSubtitle(): string {
    return this.state.isArabic ? 'شاهد جميع التحديثات من الأخبار إلى الإعلانات إلى الفعاليات' : 'View all the updates from News to Announcements to Events';
  }

  private getLearnMoreText(): string {
    return this.state.isArabic ? 'اعرف المزيد' : 'Learn More';
  }

  private getViewAllText(): string {
    return this.state.isArabic ? 'عرض الكل' : 'View All';
  }

  private getNoItemsHtml(): string {
    switch (this.state.activeTab) {
      case 'Events':
        return this.props.noEventsFoundHtml || '';
      case 'News':
        return this.props.noNewsFoundHtml || '';
      case 'Announcements':
        return this.props.noAnnouncementsFoundHtml || '';
      default:
        return this.props.noUpdatesFoundHtml || '';
    }
  }

  /**
   * Build detail page URL for an item with only CustomID parameter
   */
  private getItemDetailUrl(item: UnifiedItem): string {
    const englishWebUrl = this.parentEnglishUrl;
    const arabicWebUrl = this.parentArabicUrl;
    const isArabic = this.state.isArabic;

    // Build detail page URL based on item type
    switch (item.type) {
      case 'news':
        return isArabic
          ? `${arabicWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.id}`
          : `${englishWebUrl}/SitePages/NewsDetails.aspx?CustomID=${item.id}`;

      case 'event':
        return isArabic
          ? `${arabicWebUrl}/SitePages/EventDetails.aspx?CustomID=${item.id}`
          : `${englishWebUrl}/SitePages/EventDetails.aspx?CustomID=${item.id}`;

      case 'announcement':
        return isArabic
          ? `${arabicWebUrl}/SitePages/AnnouncementDetails.aspx?CustomID=${item.id}`
          : `${englishWebUrl}/SitePages/AnnouncementDetails.aspx?CustomID=${item.id}`;

      default:
        return '#';
    }
  }
}
