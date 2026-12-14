import * as React from 'react';
import { SPFI } from '@pnp/sp';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
// Update the path below if your pnpjsConfig.ts is located elsewhere
import { getSPForEnglishSite } from './pnpjsConfig';
// If the file does not exist, create src/pnpjsConfig.ts and export getSPForEnglishSite
import type { INewsDetailsProps } from './INewsDetailsProps';
import SocialComponent from './SocialComponent';

interface IItem {
  ID: number;
  Title: string;
  Arabic_Title?: string;
  Description?: string;
  Arabic_Description?: string;
  Date?: string;
  ImageUrl?: string | null;
}

const NewsDetails: React.FC<INewsDetailsProps> = ({ context, language = 'en', spHttpClient, siteUrl }) => {
  const sp: SPFI = React.useMemo(() => getSPForEnglishSite(context), [context]);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState<string | null>(null);
  const [item, setItem] = React.useState<IItem | null>(null);

  // Disable navigationPreload to avoid HTML fallbacks from the service worker
  React.useEffect(() => {
    try {
      if ('serviceWorker' in navigator) {
        navigator.serviceWorker.ready
          .then(reg => (reg as any).navigationPreload?.disable?.())
          .catch(() => {});
      }
    } catch {}
  }, []);

  // Resolve id or title from URL/hash/sessionStorage
  // Prefer `CustomID` query/hash parameter; fall back to legacy keys for compatibility.
  const getIdentifier = React.useCallback((): { id?: number; title?: string } => {
    try {
      const url = new URL(window.location.href);

      // 1) Prefer CustomID in query string
      const custom = url.searchParams.get('CustomID');
      if (custom && Number.isFinite(Number(custom))) return { id: Number(custom) };

      // 2) Then support a set of legacy query keys
      for (const k of ['id', 'ID', 'itemId', 'newsId', 'ItemID']) {
        const v = url.searchParams.get(k);
        if (v && Number.isFinite(Number(v))) return { id: Number(v) };
      }

      // 3) Look in hash (#CustomID=2 or #?CustomID=2) and then legacy keys
      const rawHash = url.hash?.startsWith('#') ? url.hash.slice(1) : url.hash;
      if (rawHash) {
        const q = rawHash.includes('?') ? rawHash.split('?')[1] : rawHash;
        const sp = new URLSearchParams(q);
        const customHash = sp.get('CustomID');
        if (customHash && Number.isFinite(Number(customHash))) return { id: Number(customHash) };
        for (const k of ['id', 'ID', 'itemId', 'newsId', 'ItemID']) {
          const v = sp.get(k);
          if (v && Number.isFinite(Number(v))) return { id: Number(v) };
        }
        const t = sp.get('title') || sp.get('Title');
        if (t) return { title: decodeURIComponent(t) };
      }

      // 4) Fallback: sessionStorage (saved by the listing page)
      const raw = sessionStorage.getItem('news:last');
      if (raw) {
        const s = JSON.parse(raw);
        if (s?.id && Number.isFinite(Number(s.id))) return { id: Number(s.id), title: s.title };
        if (s?.title) return { title: String(s.title) };
      }
    } catch {}
    return {};
  }, []);

  const mapItem = (d: any): IItem => ({
    ID: d?.ID,
    Title: d?.English_Title || d?.Title,
    Arabic_Title: d?.Arabic_Title,
    Description: d?.English_Description,
    Arabic_Description: d?.Arabic_Description,
    Date: d?.date,
    ImageUrl: typeof d?.Image === 'string' ? d.Image : d?.Image?.Url || null,
  });

  // Basic in-file sanitizer: removes dangerous tags and removes inline styles, classes
  // and event handlers. It's intentionally conservative to avoid adding dependencies.
  const sanitizeHtml = (raw: string | undefined): string => {
    if (!raw) return '';
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(raw, 'text/html');

      // Remove potentially dangerous elements entirely
      const forbidden = ['script', 'iframe', 'object', 'embed', 'link', 'style'];
      forbidden.forEach(tag => {
        doc.querySelectorAll(tag).forEach(n => n.remove());
      });

      // Strip attributes that could carry styles or JS
      doc.body.querySelectorAll('*').forEach((el: Element) => {
        el.removeAttribute('style');
        el.removeAttribute('class');
        // remove inline event handlers like onclick
        Array.from(el.attributes).forEach(attr => {
          if (/^on/i.test(attr.name)) el.removeAttribute(attr.name);
          // also remove javascript: URLs from href/src
          if ((attr.name === 'href' || attr.name === 'src') && /javascript:/i.test(attr.value || '')) {
            el.removeAttribute(attr.name);
          }
        });
      });

      // Some HTML coming from email clients includes wrappers like ExternalClass... keep inner HTML
      return doc.body.innerHTML || '';
    } catch (e) {
      return raw;
    }
  };

  const fetchById = React.useCallback(async (id: number) => {
    setLoading(true); setError(null);
    try {
      // Prefer PnPJS if it's available and initialized. Be defensive: some PnP objects
      // may be missing depending on how SPFI was created, so guard property access
      // and fall back to REST via SPHttpClient.
      let handled = false;
      if (sp?.web && sp.web.lists && typeof (sp.web.lists.getByTitle as any) === 'function') {
        try {
          const list = (sp as any).web.lists.getByTitle('News');
          const items = list && list.items;
          // If items.getById exists (common), use it. Otherwise query by filter.
          if (items && typeof items.getById === 'function') {
            const d = await items.getById(id)
              .select('ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Image')();
            setItem(mapItem(d));
            handled = true;
          } else {
            // Fallback PnP query using filter/top
            const res = await list.items
              .select('ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Image')
              .filter(`ID eq ${id}`)
              .top(1)();
            if (!res?.length) throw new Error('Item not found');
            setItem(mapItem(res[0]));
            handled = true;
          }
        } catch (pnpe) {
          // swallow and allow REST fallback below
          // console.warn('PnPJS fetch failed, will try REST fallback', pnpe);
        }
      }

      if (!handled && spHttpClient && siteUrl) {
        // Fallback to REST via SPHttpClient
        const parentSiteUrl = siteUrl.split('/').slice(0, 5).join('/');
        const englishWebUrl = `${parentSiteUrl}/English`;
        const url = `${englishWebUrl}/_api/web/lists/getbytitle('News')/items(${id})?$select=ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Image`;
        const resp: SPHttpClientResponse = await spHttpClient.get(url, SPHttpClient.configurations.v1);
        const d = await resp.json();
        setItem(mapItem(d));
      } else if (!handled) {
        throw new Error('SP client not available');
      }
    } catch (e: any) {
      setError(e?.message || String(e));
      setItem(null);
    } finally {
      setLoading(false);
    }
  }, [sp]);

  const fetchByTitle = React.useCallback(async (title: string) => {
    setLoading(true); setError(null);
    try {
      const safe = title.replace(/'/g, "''");
      let handled = false;
      if (sp?.web && sp.web.lists && typeof (sp.web.lists.getByTitle as any) === 'function') {
        try {
          const list = (sp as any).web.lists.getByTitle('News');
          const items = list && list.items;
          if (items && typeof items.filter === 'function') {
            const res = await list.items
              .select('ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Image')
              .filter(`Title eq '${safe}'`)
              .top(1)();
            if (!res?.length) throw new Error('Item not found by title.');
            await fetchById(res[0].ID);
            handled = true;
          }
        } catch (pnpe) {
          // swallow and allow REST fallback below
        }
      }

      if (!handled && spHttpClient && siteUrl) {
        const parentSiteUrl = siteUrl.split('/').slice(0, 5).join('/');
        const englishWebUrl = `${parentSiteUrl}/English`;
        const url = `${englishWebUrl}/_api/web/lists/getbytitle('News')/items?$select=ID,Title&$filter=Title eq '${encodeURIComponent(title)}'&$top=1`;
        const resp: SPHttpClientResponse = await spHttpClient.get(url, SPHttpClient.configurations.v1);
        const data = await resp.json();
        if (!data?.value?.length) throw new Error('Item not found by title.');
        await fetchById(data.value[0].ID);
        handled = true;
      }

      if (!handled) {
        throw new Error('SP client not available');
      }
    } catch (e: any) {
      setError(e?.message || String(e));
      setItem(null);
      setLoading(false);
    }
  }, [sp, fetchById]);

  React.useEffect(() => {
    const ident = getIdentifier();
    if (ident.id) {
      void fetchById(ident.id);
    } else if (ident.title) {
      void fetchByTitle(ident.title);
    } else {
      setError('No news identifier (id or title) provided in URL');
      setLoading(false);
    }
  }, [getIdentifier, fetchById, fetchByTitle]);

  if (loading) return <div className="nd-loading" aria-busy>Loading…</div>;
  if (error) {
    return (
      <div className="nd-error" role="alert">
        <div style={{color:'#b00020', marginBottom:8}}>Error: {error}</div>
        <button onClick={() => window.location.reload()}>Retry</button>
      </div>
    );
  }
  if (!item) return <div className="nd-empty">No item found.</div>;

  const translateDigits = (input: string): string => {
    const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    return input.replace(/\d/g, d => arabicDigits[parseInt(d, 10)]);
  };

  const formatDate = (dateStr: string): string => {
    const date = new Date(dateStr);
    
    const options: Intl.DateTimeFormatOptions = {
      day: 'numeric',
      month: isArabic ? 'long' : 'short',   // Full month for Arabic, short for English
      year: 'numeric',
      timeZone: 'Asia/Beirut'
    };

    let formatted = date.toLocaleDateString(isArabic ? 'ar-EG' : 'en-GB', options);

    // Ensure it looks like "20 Aug 2025" without commas or slashes
    formatted = formatted.replace(/[\u200f,\s]+/g, ' ').trim();

    return isArabic ? translateDigits(formatted) : formatted;
  };

  const isArabic = language === 'ar';

  // Compute English web URL (used by SocialComponent when interacting with the English news list)
  const parentSiteUrl = siteUrl?.split('/').slice(0, 5).join('/');
  const englishWebUrl = parentSiteUrl ? `${parentSiteUrl}/English` : undefined;

  return (
    <article className="news-details">
      {/* Title above the media */}
      <header className={isArabic ? 'ar-nd-title-container' : 'nd-title-container'}>
        <h1 className={isArabic ? 'ar-nd-title' : 'nd-title'}>{isArabic && item.Arabic_Title ? item.Arabic_Title : item.Title}</h1>
      </header>

      {item.ImageUrl && (
        <div className="nd-media">
          <img src={item.ImageUrl} alt={item.Title || ''} />
        </div>
      )}
      {/* Date and Social actions row */}
      <div className="nd-header-row">
  <div className={isArabic ? 'ar-nd-date-container' : 'nd-date-container'}>
          {item.Date && <div className="nd-date">{formatDate(item.Date)}</div>}
        </div>
        <div className="news-details-social">
          <SocialComponent
            context={context}
            listName="News"
            itemId={item.ID}
            enableLikes={true}
            enableComments={true}
            newsWebUrl={englishWebUrl}
            onCommentsOpen={() => { /* optional: pause other UI like carousels */ }}
            onCommentsClose={() => { /* optional: resume other UI */ }}
          />
        </div>
      </div>
      <section className="nd-body">
        {/* Render sanitized HTML so content returned from SharePoint (emails/ExternalClass wrappers)
            keeps its markup but unsafe tags/attributes are removed. */}
        <div
          dangerouslySetInnerHTML={{
            __html: sanitizeHtml(isArabic && item.Arabic_Description ? item.Arabic_Description : item.Description),
          }}
        />
      </section>
    </article>
  );
};

export default NewsDetails;
