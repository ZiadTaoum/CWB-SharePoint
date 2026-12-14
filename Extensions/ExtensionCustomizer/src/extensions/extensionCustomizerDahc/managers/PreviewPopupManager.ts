import { Log } from '@microsoft/sp-core-library';

export class PreviewPopupManager {
  private initialized = false;

  constructor(
    private readonly logSource: string,
    private readonly webAbsoluteUrl: string
  ) {}

  public initialize(): void {
    if (this.initialized) {
      Log.info(this.logSource, 'Preview popup already initialized');
      return;
    }

    document.addEventListener('click', this.handleDocumentClick);
    this.initialized = true;
    Log.info(this.logSource, '✅ Preview popup functionality initialized');
  }

  private handleDocumentClick = (event: MouseEvent): void => {
    const target = event.target as HTMLElement;

    // Find cf-column element (SharePoint modern list structure)
    const cfColumn = target.closest('cf-column[row-key]') as HTMLElement;
    if (!cfColumn) return;

    // Check if clicked element contains "Preview" text
    const containsPreview =
      target.textContent?.includes('Preview') ||
      target.closest('.sp-field-customFormatter')?.textContent?.includes('Preview');
    if (!containsPreview) return;

    // Prevent default navigation
    event.preventDefault();
    event.stopPropagation();

    // Extract item ID (SharePoint stores list item id in row-key)
    const itemId = cfColumn.getAttribute('row-key');
    if (!itemId) return;

    const formattedDiv = target.closest('.sp-field-customFormatter') as HTMLElement;

    // Determine target page name from formatting (default OfferDetails.aspx)
    let pagePath =
      formattedDiv?.getAttribute('title') ||
      formattedDiv?.getAttribute('data-preview-page') ||
      cfColumn.getAttribute('data-preview-page') ||
      cfColumn.getAttribute('title') ||
      'OfferDetails.aspx';

    if (!pagePath) {
      pagePath = 'OfferDetails.aspx';
    }

    // Normalize page path
    pagePath = pagePath.trim();
    pagePath = pagePath.replace(/^['"]+|['"]+$/g, '');
    if (!pagePath.endsWith('.aspx') && !pagePath.includes('?')) {
      pagePath += '.aspx';
    }

    let previewUrl: string | null = null;

    const webAbsoluteUrl = this.webAbsoluteUrl.replace(/\/$/, '');
    if (pagePath.startsWith('http://') || pagePath.startsWith('https://')) {
      previewUrl = pagePath;
    } else if (pagePath.startsWith('/')) {
      previewUrl = `${pagePath}`;
    } else {
      // Build relative to current web (always include /SitePages)
      previewUrl = `${webAbsoluteUrl}/SitePages/${pagePath.replace(/^\/+/, '')}`;
    }

    if (!previewUrl) {
      return;
    }

    const separator = previewUrl.includes('?') ? '&' : '?';
    previewUrl = `${previewUrl}${separator}CustomID=${encodeURIComponent(itemId)}&inIframe=true`;

    this.showPreviewPopup(previewUrl, itemId);
  };

  private showPreviewPopup(previewUrl: string, itemId: string): void {
    try {
      // Remove existing popup if any
      const existingPopup = document.getElementById('preview-popup-overlay');
      if (existingPopup) {
        existingPopup.remove();
      }

      // Create overlay
      const overlay = document.createElement('div');
      overlay.id = 'preview-popup-overlay';
      overlay.className = 'preview-popup-overlay';

      // Create modal container
      const modal = document.createElement('div');
      modal.className = 'preview-popup-modal';

      // Create close button
      const closeButton = document.createElement('button');
      closeButton.innerHTML = '×';
      closeButton.className = 'preview-popup-close';
      closeButton.onclick = () => overlay.remove();

      // Create iframe with dynamic URL
      const iframe = document.createElement('iframe');
      iframe.src = previewUrl;
      iframe.title = 'Preview';
      iframe.className = 'preview-popup-iframe';

      // Assemble modal
      modal.appendChild(closeButton);
      modal.appendChild(iframe);
      overlay.appendChild(modal);

      // Close on overlay click
      overlay.onclick = (e) => {
        if (e.target === overlay) {
          overlay.remove();
        }
      };

      // Close on Escape key
      const escapeHandler = (e: KeyboardEvent): void => {
        if (e.key === 'Escape') {
          overlay.remove();
          document.removeEventListener('keydown', escapeHandler);
        }
      };
      document.addEventListener('keydown', escapeHandler);

      // Add to body
      document.body.appendChild(overlay);

      Log.info(this.logSource, `✅ Preview popup opened for item ID: ${itemId}`);
    } catch (error) {
      Log.error(this.logSource, new Error(`Failed to show preview popup: ${error}`));
    }
  }
}

