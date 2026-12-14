import { Log } from '@microsoft/sp-core-library';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';

const LOG_SOURCE: string = 'RedirectToSiteApplicationCustomizer';

export interface IRedirectToSiteApplicationCustomizerProperties {
}

export default class RedirectToSiteApplicationCustomizer
  extends BaseApplicationCustomizer<IRedirectToSiteApplicationCustomizerProperties> {

  public onInit(): Promise<void> {
    try {
      // Get current URL path without trailing slash
      const currentPath = window.location.pathname.replace(/\/$/, '');
      const currentPathLower = currentPath.toLowerCase();
      
      // Skip redirect if user is already on valid pages (SitePages/Sitepages, Lists, or admin layouts)
      // Also skip if path already ends with .aspx (already on a page)
      if (currentPathLower.includes('/sitepages/') || 
          currentPathLower.includes('/lists/') || 
          currentPathLower.includes('/_layouts/') ||
          currentPath.toLowerCase().endsWith('.aspx')) {
        return Promise.resolve();
      }

      // Get SharePoint site URLs for comparison
      const siteBase = this.context.pageContext.site.absoluteUrl;
      const siteUrl = new URL(siteBase);
      const webBase = this.context.pageContext.web.absoluteUrl;
      const webUrl = new URL(webBase);
      const current = new URL(window.location.href);
      const sitePath = siteUrl.pathname.replace(/\/$/, '');
      const webPath = webUrl.pathname.replace(/\/$/, '');
      const sitePathLower = sitePath.toLowerCase();
      const webPathLower = webPath.toLowerCase();

      // Scenario 0: User is at current web root (subsite root) → redirect to /SitePages/Home.aspx within that web
      if (webPathLower !== sitePathLower && current.origin === webUrl.origin && (currentPathLower === webPathLower || currentPathLower === webPathLower + '/')) {
        const target = `${webBase.replace(/\/$/, '')}/SitePages/Home.aspx`;
        Log.info(LOG_SOURCE, `Redirecting from web root to: ${target}`);
        window.location.replace(target);
        return Promise.resolve();
      }

      // Scenario 1: User is at site root → redirect to /Arabic/SitePages/Home.aspx or /English/SitePages/Home.aspx
      if (current.origin === siteUrl.origin && (currentPathLower === sitePathLower || currentPathLower === sitePathLower + '/')) {
        const isArabic = siteBase.toLowerCase().includes('arabic');
        const language = isArabic ? 'Arabic' : 'English';
        const target = `${siteBase}/${language}/SitePages/Home.aspx`;
        Log.info(LOG_SOURCE, `Redirecting from root to: ${target}`);
        window.location.replace(target);
        return Promise.resolve();
      }

      // Scenario 2: User is at language folder (/english or /arabic) → redirect to Home.aspx in that folder
      if (current.pathname.toLowerCase().endsWith('/english') || 
          current.pathname.toLowerCase().endsWith('/english/') ||
          current.pathname.toLowerCase().endsWith('/arabic') || 
          current.pathname.toLowerCase().endsWith('/arabic/')) {
        const cleanPath = current.pathname.replace(/\/$/, '');
        const target = `${current.origin}${cleanPath}/SitePages/Home.aspx`;
        Log.info(LOG_SOURCE, `Redirecting from language folder to: ${target}`);
        window.location.replace(target);
        return Promise.resolve();
      }

      // Scenario 3: User is at a workspace subfolder or nested path (/english/{path} or /arabic/{path})
      // → redirect to Home.aspx in that folder (handles any depth: /english/admin, /english/admin/Cases, etc.)
      // BUT skip if path already contains a page file (like .aspx) or SitePages folder
      const hasEnglishPath = currentPathLower.includes('/english/');
      const hasArabicPath = currentPathLower.includes('/arabic/');
      
      if ((hasEnglishPath || hasArabicPath) && !currentPathLower.includes('/sitepages/')) {
        const cleanPath = current.pathname.replace(/\/$/, '');
        const target = `${current.origin}${cleanPath}/SitePages/Home.aspx`;
        Log.info(LOG_SOURCE, `Redirecting from workspace/nested folder to: ${target}`);
        window.location.replace(target);
        return Promise.resolve();
      }

      Log.info(LOG_SOURCE, 'No redirect needed for current path');
    } catch (e) {
      console.error(`${LOG_SOURCE}: error in onInit`, e);
    }

    return Promise.resolve();
  }
}
