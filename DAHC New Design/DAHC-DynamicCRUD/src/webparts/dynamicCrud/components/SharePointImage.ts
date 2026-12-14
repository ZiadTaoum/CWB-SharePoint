import { SPFI } from '@pnp/sp';

export function parseImageValue(value: unknown): any {
  if (typeof value === 'string' && value.trim().startsWith('{')) {
    try {
      return JSON.parse(value);
    } catch {
      return undefined;
    }
  }
  return value;
}

function attachmentFileName(image: any): string {
  return typeof image?.fileName === 'string' && image.fileName !== '.' && image.fileName !== '..'
    ? image.fileName
    : '';
}

export async function getImageAttachmentRoot(sp: SPFI, listName: string, items: any[]): Promise<string> {
  const hasAttachmentImage = items.some(item => Object.keys(item).some(key => {
    const image = parseImageValue(item[key]);
    return attachmentFileName(image) && !resolveImageUrl(image);
  }));
  if (!hasAttachmentImage) return '';

  try {
    const list = await sp.web.lists.getByTitle(listName)
      .select('RootFolder/ServerRelativeUrl').expand('RootFolder')();
    return String(list.RootFolder.ServerRelativeUrl).replace(/\/$/, '');
  } catch (error) {
    console.warn('[DynamicCRUD] Could not resolve image attachment location:', error);
    return '';
  }
}

export function resolveImageUrl(value: unknown, attachmentRoot = '', itemId?: number): string {
  const image = parseImageValue(value);
  let url = '';
  if (typeof image === 'string') {
    url = image.trim();
  } else if (image && typeof image === 'object') {
    const explicit = String(image.absoluteUrl || image.Url || image.url || '').trim();
    const path = String(image.serverRelativeUrl || '').trim();
    const origin = String(image.serverUrl || '').trim();
    const fileName = attachmentFileName(image);
    if (explicit) {
      url = explicit;
    } else if (path) {
      url = path;
      if (origin && /^\/(?!\/)/.test(path)) {
        try {
          url = new URL(origin).origin + path;
        } catch {
          // The server-relative path still works on the current tenant.
        }
      }
    } else if (attachmentRoot && Number.isInteger(Number(itemId)) && Number(itemId) > 0 && fileName) {
      url = `${attachmentRoot}/Attachments/${Number(itemId)}/${encodeURIComponent(fileName)}`;
    }
  }
  return /^(https?:\/\/|\/(?!\/))/i.test(url) ? url : '';
}

export function imageUrlAttribute(url: string): string {
  return url.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/'/g, '&#39;')
    .replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
