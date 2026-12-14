export function openNewsDetails(webUrl: string, item: { ID: number; Title?: string }) {
  try {
    sessionStorage.setItem('news:last', JSON.stringify({ id: item.ID, title: item.Title || '' }));
  } catch {}
  const url = `${webUrl.replace(/\/+$/, '')}/SitePages/NewsDetails.aspx?id=${encodeURIComponent(String(item.ID))}`;
  // Force full navigation (avoid SW/SPA interception)
  window.location.assign(url);
}