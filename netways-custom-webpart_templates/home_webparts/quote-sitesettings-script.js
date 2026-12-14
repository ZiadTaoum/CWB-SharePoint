// Quote Title from SiteSettings - Custom Script for DAHCNetwaysDynamicListing
// This script fetches quote titles from SiteSettings list and replaces {{Title}} and {{Arabic_Title}} placeholders
//
// SiteSettings List Structure (located at: root/English):
// The list has two columns: Key (Text) and Value (Text)
//
// Required entries in SiteSettings:
// Row 1: Key = "QuoteTitle", Value = "Quote of the Day" (or your English title)
// Row 2: Key = "QuoteArabicTitle", Value = "اقتباس اليوم" (or your Arabic title)

(function() {
  'use strict';
  
  // Function to get root/English site URL
  function getEnglishSiteUrl() {
    const currentUrl = window.location.href;
    const url = new URL(currentUrl);
    const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);
    
    // Get root site (first two segments: /sites/SiteName or similar)
    // For example: /sites/DubaiHealth -> root is /sites/DubaiHealth
    let rootPath = '';
    if (pathSegments.length >= 2) {
      // Typical SharePoint structure: /sites/SiteName/...
      rootPath = '/' + pathSegments[0] + '/' + pathSegments[1];
    } else if (pathSegments.length === 1) {
      rootPath = '/' + pathSegments[0];
    } else {
      // Fallback: try to extract from current URL
      rootPath = url.pathname.split('/').slice(0, 3).join('/');
    }
    
    // Always append /English
    return url.origin + rootPath + '/English';
  }
  
  // Function to fetch value from SiteSettings
  async function fetchSiteSettingsValue(key) {
    try {
      const englishUrl = getEnglishSiteUrl();
      const url = englishUrl + "/_api/web/lists/getByTitle('Site Settings')/items?$select=Value&$filter=Key eq '" + encodeURIComponent(key) + "'";
      
      const response = await fetch(url, {
        headers: { 
          'Accept': 'application/json;odata=nometadata'
        },
        credentials: 'include'
      });
      
      if (!response.ok) {
        console.warn('Failed to fetch SiteSettings for key:', key, response.status);
        return null;
      }
      
      const data = await response.json();
      if (data && data.value && data.value.length > 0) {
        return data.value[0].Value;
      }
      
      return null;
    } catch (error) {
      console.error('Error fetching SiteSettings for key:', key, error);
      return null;
    }
  }
  
  // Function to replace quote titles
  async function replaceQuoteTitles() {
    // Wait for the quote header to be rendered
    const quoteHeader = document.querySelector('.quote-header');
    if (!quoteHeader) {
      // Retry after a short delay if not found
      setTimeout(replaceQuoteTitles, 500);
      return;
    }
    
    // Fetch titles from SiteSettings
    // You can customize these keys if needed (e.g., 'QuoteTitle', 'QuoteArabicTitle')
    const titleKey = 'QuoteTitle'; // Change this if your SiteSettings key is different
    const arabicTitleKey = 'QuoteArabicTitle'; // Change this if your SiteSettings key is different
    
    const [title, arabicTitle] = await Promise.all([
      fetchSiteSettingsValue(titleKey),
      fetchSiteSettingsValue(arabicTitleKey)
    ]);
    
    // Replace placeholders in the quote header
    const titleElements = quoteHeader.querySelectorAll('.quote-title.hide-ar');
    const arabicTitleElements = quoteHeader.querySelectorAll('.quote-title.hide-en');
    
    titleElements.forEach(function(el) {
      if (el.textContent && el.textContent.trim() === '{{Title}}') {
        el.textContent = title || el.textContent;
      } else if (el.innerHTML && el.innerHTML.includes('{{Title}}')) {
        el.innerHTML = el.innerHTML.replace(/\{\{Title\}\}/g, title || '{{Title}}');
      }
    });
    
    arabicTitleElements.forEach(function(el) {
      if (el.textContent && el.textContent.trim() === '{{Arabic_Title}}') {
        el.textContent = arabicTitle || el.textContent;
      } else if (el.innerHTML && el.innerHTML.includes('{{Arabic_Title}}')) {
        el.innerHTML = el.innerHTML.replace(/\{\{Arabic_Title\}\}/g, arabicTitle || '{{Arabic_Title}}');
      }
    });
    
    console.log('Quote titles updated from SiteSettings:', { title: title, arabicTitle: arabicTitle });
  }
  
  // Run when DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function() {
      setTimeout(replaceQuoteTitles, 1000); // Wait a bit for dynamic content to render
    });
  } else {
    setTimeout(replaceQuoteTitles, 1000);
  }
  
  // Also run after a delay to catch dynamically loaded content
  setTimeout(replaceQuoteTitles, 2000);
  
})();

