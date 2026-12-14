import { ApplicationCustomizerContext } from '@microsoft/sp-application-base';
import { Log } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';

export interface IImagePickerConfig {
  libraryServerRelativeUrl: string;
  pageSize: number;
  displayFieldSuffix?: string;
}

interface IImagePickerItem {
  id: number;
  name: string;
  serverRelativeUrl: string;
  absoluteUrl: string;
  thumbnailUrl: string;
  uniqueId: string;
  modified: string;
}

export class ImagePickerManager {
  private initialized = false;

  constructor(
    private readonly context: ApplicationCustomizerContext,
    private readonly logSource: string,
    private readonly config: IImagePickerConfig
  ) {}

  public initialize(): void {
    if (this.initialized) {
      Log.info(this.logSource, 'Image picker already initialized');
      return;
    }

    this.injectImagePickerStyles();

    document.addEventListener('click', this.handleDocumentClick, true);

    this.initialized = true;
    Log.info(this.logSource, '✅ Image picker initialized');
  }

  private handleDocumentClick = (event: MouseEvent): void => {
    const target = event.target as HTMLElement;
    const cfColumn = target.closest('cf-column[row-key]') as HTMLElement | null;
    if (!cfColumn) {
      return;
    }

    const fieldName = cfColumn.getAttribute('field-name');
    if (!fieldName || !fieldName.toLowerCase().includes('galleryimage')) {
      return;
    }

    const button = target.tagName === 'BUTTON' ? target : target.closest('button');
    if (!button) {
      return;
    }

    const buttonText = button.textContent?.trim().toLowerCase();
    if (!buttonText || (!buttonText.includes('select image') && !buttonText.includes('change image'))) {
      return;
    }

    event.preventDefault();
    event.stopPropagation();

    const itemId = cfColumn.getAttribute('row-key');
    let finalFieldName = fieldName;
    const titleAttr = button.getAttribute('title');
    if (titleAttr && titleAttr.includes('|')) {
      const parts = titleAttr.split('|');
      if (parts.length >= 1) {
        finalFieldName = parts[0].trim();
      }
    }

    if (!itemId || !finalFieldName) {
      Log.warn(this.logSource, '⚠️ [ImagePicker] Missing item id or field name');
      return;
    }

    void this.openImagePickerModal(itemId, finalFieldName);
  };

  private async openImagePickerModal(itemId: string, fieldName: string): Promise<void> {
    try {
      this.closeImagePicker();

      const overlay = document.createElement('div');
      overlay.id = 'image-picker-overlay';
      overlay.className = 'image-picker-overlay';

      const modal = document.createElement('div');
      modal.className = 'image-picker-modal';

      const header = document.createElement('div');
      header.className = 'image-picker-header';
      header.innerHTML = `
        <div>
          <h2>Select image</h2>
          <p>Images are loaded from <strong>English / Image Library</strong>.</p>
        </div>
        <button class="image-picker-close" aria-label="Close image picker">&times;</button>
      `;

      const body = document.createElement('div');
      body.className = 'image-picker-body';
      body.innerHTML = `
        <div class="image-picker-toolbar">
          <input type="text" class="image-picker-search" placeholder="Search file name..." />
          <button class="image-picker-refresh">
            <i class="fa fa-rotate"></i>
            Refresh
          </button>
        </div>
        <div class="image-picker-grid loading">
          <div class="image-picker-spinner">
            <span class="loader"></span>
            Loading Image Library...
          </div>
        </div>
      `;

      const footer = document.createElement('div');
      footer.className = 'image-picker-footer';
      footer.innerHTML = `
        <span class="image-picker-feedback">Choose an image then press "Use image".</span>
        <div class="image-picker-selected" style="display:none;">
          <strong>Selected:</strong> <span class="image-picker-selected-name"></span>
        </div>
        <div class="image-picker-actions">
          <button class="image-picker-cancel">Cancel</button>
          <button class="image-picker-confirm" disabled>Use image</button>
        </div>
      `;

      modal.appendChild(header);
      modal.appendChild(body);
      modal.appendChild(footer);
      overlay.appendChild(modal);
      document.body.appendChild(overlay);

      const closeButton = header.querySelector('.image-picker-close') as HTMLButtonElement;
      closeButton.addEventListener('click', () => this.closeImagePicker());
      overlay.addEventListener('click', (evt) => {
        if (evt.target === overlay) {
          this.closeImagePicker();
        }
      });

      const cancelButton = footer.querySelector('.image-picker-cancel') as HTMLButtonElement;
      cancelButton.addEventListener('click', () => this.closeImagePicker());

      const confirmButton = footer.querySelector('.image-picker-confirm') as HTMLButtonElement;
      const searchInput = body.querySelector('.image-picker-search') as HTMLInputElement;
      const refreshButton = body.querySelector('.image-picker-refresh') as HTMLButtonElement;
      const gridElement = body.querySelector('.image-picker-grid') as HTMLDivElement | null;

      if (!searchInput || !refreshButton || !gridElement) {
        throw new Error('Image picker DOM structure is incomplete.');
      }
      const grid = gridElement;

      let currentImages: IImagePickerItem[] = [];
      let selectedImage: IImagePickerItem | null = null;
      let searchTimer: number | undefined;

      const renderStatus = (message: string, variant: 'loading' | 'empty' | 'error', iconClass?: string): void => {
        if (!grid.isConnected) {
          return;
        }
        const wrapper = document.createElement('div');
        wrapper.className =
          variant === 'loading'
            ? 'image-picker-spinner'
            : variant === 'error'
              ? 'image-picker-error'
              : 'image-picker-empty';

        if (iconClass) {
          const icon = document.createElement('i');
          icon.className = iconClass;
          wrapper.appendChild(icon);
        }

        if (variant === 'loading') {
          const loader = document.createElement('span');
          loader.className = 'loader';
          wrapper.appendChild(loader);
        }

        const text = document.createElement('p');
        text.textContent = message;
        wrapper.appendChild(text);

        grid.replaceChildren(wrapper);
      };

      const renderImages = (items: IImagePickerItem[]): void => {
        if (!grid.isConnected) {
          return;
        }
        selectedImage = null;
        confirmButton.disabled = true;

        const selectedDiv = overlay.querySelector('.image-picker-selected') as HTMLElement;
        if (selectedDiv) {
          selectedDiv.style.display = 'none';
        }

        if (!items.length) {
          renderStatus('No images found in Image Library.', 'empty', 'fa-regular fa-image');
          return;
        }

        grid.replaceChildren();
        const fragment = document.createDocumentFragment();

        items.forEach(item => {
          const card = document.createElement('button');
          card.type = 'button';
          card.className = 'image-picker-card';
          card.setAttribute('data-image-id', item.uniqueId);
          card.innerHTML = `
            <div class="image-picker-thumb" style="background-image:url('${item.absoluteUrl}'); background-size: cover; background-position: center;"></div>
            <div class="image-picker-meta">
              <span class="image-picker-name" title="${item.name}">${item.name}</span>
              <span class="image-picker-date">${new Date(item.modified).toLocaleString()}</span>
            </div>
          `;

          card.addEventListener('click', () => {
            grid.querySelectorAll('.image-picker-card.selected').forEach(el => el.classList.remove('selected'));
            card.classList.add('selected');
            selectedImage = item;
            confirmButton.disabled = false;

            const selectedNameSpan = overlay.querySelector('.image-picker-selected-name') as HTMLElement;
            const indicatorDiv = overlay.querySelector('.image-picker-selected') as HTMLElement;
            if (selectedNameSpan && indicatorDiv) {
              selectedNameSpan.textContent = item.name;
              indicatorDiv.style.display = 'block';
            }
          });

          fragment.appendChild(card);
        });

        grid.appendChild(fragment);
      };

      const loadImages = async (searchText = ''): Promise<void> => {
        Log.info(this.logSource, `🔍 [ImagePicker] loadImages called with searchText: ${searchText}`);
        grid.classList.add('loading');
        renderStatus('Loading Images1 library...', 'loading');

        try {
          currentImages = await this.fetchLibraryImages(searchText);
          Log.info(this.logSource, `✅ [ImagePicker] Fetched images count: ${currentImages.length}`);
          renderImages(currentImages);
        } catch (error) {
          console.error('❌ [ImagePicker] Failed to load images', error);
          renderStatus('Failed to load images. Please try again.', 'error');
        } finally {
          grid.classList.remove('loading');
        }
      };

      confirmButton.addEventListener('click', async () => {
        if (!selectedImage) {
          return;
        }

        confirmButton.disabled = true;
        confirmButton.textContent = 'Saving...';
        try {
          await this.saveImageSelection(itemId, fieldName, selectedImage);
          this.showImagePickerToast('Image saved successfully.');
          this.closeImagePicker();
        } catch (error) {
          console.error('❌ [ImagePicker] Failed to save selection', error);
          this.showImagePickerToast('Failed to save selection. Please try again.', 'error');
        } finally {
          confirmButton.textContent = 'Use image';
          confirmButton.disabled = false;
        }
      });

      searchInput.addEventListener('input', () => {
        window.clearTimeout(searchTimer);
        searchTimer = window.setTimeout(() => {
          void loadImages(searchInput.value.trim());
        }, 400);
      });

      refreshButton.addEventListener('click', () => {
        searchInput.value = '';
        selectedImage = null;
        confirmButton.disabled = true;
        void loadImages();
      });

      await loadImages();
    } catch (error) {
      Log.error(this.logSource, new Error(`Failed to open image picker: ${error}`));
      this.showImagePickerToast('Unable to open image picker.', 'error');
    }
  }

  private closeImagePicker(): void {
    const overlay = document.getElementById('image-picker-overlay');
    if (overlay) {
      overlay.remove();
    }
  }

  private async fetchLibraryImages(searchText: string): Promise<IImagePickerItem[]> {
    const siteAbsoluteUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
    const englishWebUrl = `${siteAbsoluteUrl}/English`;
    const libraryName = 'Image Library';

    Log.info(this.logSource, `🔍 [ImagePicker] Site absolute URL: ${siteAbsoluteUrl}`);
    Log.info(this.logSource, `🔍 [ImagePicker] English web URL: ${englishWebUrl}`);
    Log.info(this.logSource, `🔍 [ImagePicker] Library name: ${libraryName}`);

    const folderUrl = this.config.libraryServerRelativeUrl;
    const safeFolderUrl = folderUrl.replace(/'/g, "''");
    const searchFilter = searchText ? `&$filter=substringof('${this.escapeODataValue(searchText)}',FileLeafRef)` : '';

    const listByUrlRequest = `${englishWebUrl}/_api/web/GetList('${safeFolderUrl}')/Items?$select=Id,FileLeafRef,FileRef,File/TimeLastModified,File/UniqueId,File/ServerRelativeUrl&$expand=File&$orderby=File/TimeLastModified desc&$top=${this.config.pageSize}${searchFilter}`;
    Log.info(this.logSource, `🔍 [ImagePicker] Trying GetList by URL: ${listByUrlRequest}`);

    let response = await this.context.spHttpClient.get(listByUrlRequest, SPHttpClient.configurations.v1);
    Log.info(this.logSource, `🔍 [ImagePicker] GetList by URL response status: ${response.status} ${response.statusText}`);

    if (!response.ok) {
      Log.info(this.logSource, '⚠️ [ImagePicker] GetList by URL failed, checking list info...');
      const safeLibraryName = libraryName.replace(/'/g, "''");
      const listInfoUrl = `${englishWebUrl}/_api/web/lists/GetByTitle('${safeLibraryName}')?$select=Id,Title,ItemCount`;
      const listInfoResponse = await this.context.spHttpClient.get(listInfoUrl, SPHttpClient.configurations.v1);
      Log.info(this.logSource, `🔍 [ImagePicker] List info response status: ${listInfoResponse.status} ${listInfoResponse.statusText}`);

      if (listInfoResponse.ok) {
        const requestUrlSimple = `${englishWebUrl}/_api/web/lists/GetByTitle('${safeLibraryName}')/Items?$select=Id,FileLeafRef,FileRef&$orderby=Modified desc&$top=${this.config.pageSize}${searchFilter}`;
        response = await this.context.spHttpClient.get(requestUrlSimple, SPHttpClient.configurations.v1);
        Log.info(this.logSource, `🔍 [ImagePicker] GetByTitle simple response status: ${response.status} ${response.statusText}`);

        if (!response.ok) {
          const requestUrl = `${englishWebUrl}/_api/web/lists/GetByTitle('${safeLibraryName}')/Items?$select=Id,FileLeafRef,FileRef,File/TimeLastModified,File/UniqueId,File/ServerRelativeUrl&$expand=File&$orderby=File/TimeLastModified desc&$top=${this.config.pageSize}${searchFilter}`;
          response = await this.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);
          Log.info(this.logSource, `🔍 [ImagePicker] GetByTitle with File expand response status: ${response.status} ${response.statusText}`);
        }
      } else {
        const allLibrariesUrl = `${englishWebUrl}/_api/web/lists?$filter=BaseTemplate eq 101&$select=Title,Id,ItemCount,RootFolder/ServerRelativeUrl&$expand=RootFolder`;
        const librariesResponse = await this.context.spHttpClient.get(allLibrariesUrl, SPHttpClient.configurations.v1);
        if (librariesResponse.ok) {
          const librariesData = await librariesResponse.json();
          const matchingLib = librariesData.value?.find((lib: { RootFolder: { ServerRelativeUrl: string } }) =>
            lib.RootFolder?.ServerRelativeUrl?.toLowerCase().includes('imagelibrary')
          );
          if (matchingLib) {
            const actualTitle = matchingLib.Title.replace(/'/g, "''");
            const requestUrl = `${englishWebUrl}/_api/web/lists/GetByTitle('${actualTitle}')/Items?$select=Id,FileLeafRef,FileRef,File/TimeLastModified,File/UniqueId,File/ServerRelativeUrl&$expand=File&$orderby=File/TimeLastModified desc&$top=${this.config.pageSize}${searchFilter}`;
            response = await this.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);
            Log.info(this.logSource, `🔍 [ImagePicker] Actual title response status: ${response.status} ${response.statusText}`);
          }
        }
      }
    }

    if (!response.ok) {
      Log.info(this.logSource, '⚠️ [ImagePicker] List queries failed, trying folder approach...');
      const folderFilter = searchText ? `&$filter=substringof('${this.escapeODataValue(searchText)}',Name)` : '';
      const folderRequestUrl = `${siteAbsoluteUrl}/_api/web/GetFolderByServerRelativeUrl('${safeFolderUrl}')/Files?$select=Name,ServerRelativeUrl,TimeLastModified,UniqueId,ListItemAllFields/Id&$expand=ListItemAllFields&$orderby=TimeLastModified desc&$top=${this.config.pageSize}${folderFilter}`;
      response = await this.context.spHttpClient.get(folderRequestUrl, SPHttpClient.configurations.v1);
      Log.info(this.logSource, `🔍 [ImagePicker] Fallback response status: ${response.status} ${response.statusText}`);
    }

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(`Failed to fetch Image Library files: ${errorText}`);
    }

    const data = await response.json() as { value: Array<{
      Id?: number;
      FileLeafRef?: string;
      FileRef?: string;
      File?: {
        TimeLastModified: string;
        UniqueId: string;
        ServerRelativeUrl: string;
      };
      Name?: string;
      ServerRelativeUrl?: string;
      TimeLastModified?: string;
      UniqueId?: string;
      ListItemAllFields?: { Id: number };
    }>};

    if (!data?.value?.length) {
      Log.warn(this.logSource, '⚠️ [ImagePicker] No files returned from API');
      return [];
    }

    return data.value.map(item => {
      const fileName = item.FileLeafRef || item.Name || '';
      let serverRelativeUrl = item.File?.ServerRelativeUrl || item.ServerRelativeUrl || item.FileRef || '';

      if (serverRelativeUrl.includes('://')) {
        const urlMatch = serverRelativeUrl.match(/https?:\/\/[^\/]+(\/.*)/);
        if (urlMatch) {
          serverRelativeUrl = urlMatch[1];
        }
      }

      const timeLastModified = item.File?.TimeLastModified || item.TimeLastModified || '';
      const uniqueId = item.File?.UniqueId || item.UniqueId || '';
      const itemId = item.Id || item.ListItemAllFields?.Id || 0;

      if (!serverRelativeUrl || !fileName) {
        Log.warn(this.logSource, '⚠️ [ImagePicker] Item missing required fields');
        return null;
      }

      const absoluteUrl = this.buildAbsoluteUrl(serverRelativeUrl);

      return {
        id: itemId,
        name: fileName,
        serverRelativeUrl,
        absoluteUrl,
        thumbnailUrl: this.buildThumbnailUrl(absoluteUrl),
        uniqueId: uniqueId || '',
        modified: timeLastModified || new Date().toISOString()
      };
    }).filter((item): item is IImagePickerItem => item !== null);
  }

  private async saveImageSelection(itemId: string, fieldName: string, image: IImagePickerItem): Promise<void> {
    const listId = this.context.pageContext.list?.id?.toString();
    if (!listId) {
      throw new Error('List ID is unavailable in this context.');
    }

    const payload = {
      id: image.id,
      name: image.name,
      fileRef: image.serverRelativeUrl,
      absoluteUrl: image.absoluteUrl,
      thumbnailUrl: image.thumbnailUrl,
      selectedOn: new Date().toISOString(),
      fileExtension: this.getFileExtension(image.name)
    };

    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items(${itemId})/ValidateUpdateListItem`;
    Log.info(this.logSource, `🔍 [ImagePicker] Saving to endpoint: ${endpoint}`);

    const formValues: Array<{ FieldName: string; FieldValue: string }> = [{
      FieldName: fieldName,
      FieldValue: JSON.stringify(payload)
    }];

    const displayFieldName = this.getDisplayFieldName(fieldName);
    if (displayFieldName) {
      formValues.push({
        FieldName: displayFieldName,
        FieldValue: image.absoluteUrl
      });
    }

    const response = await this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, {
      body: JSON.stringify({
        bNewDocumentUpdate: false,
        formValues
      })
    });

    Log.info(this.logSource, `🔍 [ImagePicker] Save response status: ${response.status} ${response.statusText}`);

    const result = await response.json();
    if (!response.ok) {
      const message = result?.error?.message || 'Unknown error';
      throw new Error(message);
    }

    const exceptionEntry = Array.isArray(result?.value)
      ? result.value.find((entry: { HasException: boolean }) => entry.HasException)
      : undefined;

    if (exceptionEntry) {
      throw new Error(exceptionEntry.ErrorMessage || 'SharePoint rejected the update.');
    }
  }

  private getDisplayFieldName(fieldName: string): string | undefined {
    if (!this.config.displayFieldSuffix) {
      return undefined;
    }
    return `${fieldName}${this.config.displayFieldSuffix}`;
  }

  private getFileExtension(fileName: string): string {
    const parts = fileName.split('.');
    if (parts.length < 2) {
      return '';
    }
    return parts.pop()?.toLowerCase() || '';
  }

  private injectImagePickerStyles(): void {
    if (document.getElementById('image-picker-styles')) {
      return;
    }

    const style = document.createElement('style');
    style.id = 'image-picker-styles';
    style.textContent = `
      .image-picker-overlay {
        position: fixed;
        inset: 0;
        background: rgba(0,0,0,0.5);
        display: flex;
        align-items: center;
        justify-content: center;
        z-index: 99999;
        backdrop-filter: blur(4px);
      }
      .image-picker-modal {
        width: min(1100px, 95vw);
        max-height: 90vh;
        background: #fff;
        border-radius: 16px;
        box-shadow: 0 30px 80px rgba(0,0,0,0.2);
        display: flex;
        flex-direction: column;
      }
      .image-picker-header {
        padding: 24px 32px 16px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 16px;
        border-bottom: 1px solid #f3f2f1;
      }
      .image-picker-header h2 {
        margin: 0;
        font-size: 20px;
        font-weight: 600;
      }
      .image-picker-close {
        border: none;
        background: transparent;
        font-size: 28px;
        cursor: pointer;
        line-height: 1;
        color: #323130;
      }
      .image-picker-body {
        padding: 16px 32px;
        overflow: hidden;
        display: flex;
        flex-direction: column;
        gap: 12px;
      }
      .image-picker-toolbar {
        display: flex;
        gap: 12px;
      }
      .image-picker-search {
        flex: 1;
        padding: 10px 14px;
        border-radius: 8px;
        border: 1px solid #c8c6c4;
        font-size: 14px;
      }
      .image-picker-refresh {
        border: none;
        background: #f3f2f1;
        padding: 0 18px;
        border-radius: 8px;
        font-weight: 600;
        cursor: pointer;
      }
      .image-picker-grid {
        display: grid;
        grid-template-columns: repeat(auto-fill, minmax(160px, 1fr));
        gap: 16px;
        padding-bottom: 8px;
        overflow: auto;
        min-height: 220px;
      }
      .image-picker-card {
        border: 1px solid transparent;
        border-radius: 12px;
        padding: 0;
        background: #fff;
        display: flex;
        flex-direction: column;
        cursor: pointer;
        transition: border-color 0.2s, box-shadow 0.2s;
      }
      .image-picker-card:hover {
        border-color: #605e5c;
        box-shadow: 0 4px 16px rgba(0,0,0,0.08);
      }
      .image-picker-card.selected {
        border-color: #0067b8;
        box-shadow: 0 0 0 2px rgba(0,103,184,0.2);
      }
      .image-picker-thumb {
        width: 100%;
        padding-top: 70%;
        background-size: cover;
        background-position: center;
        border-radius: 12px 12px 0 0;
      }
      .image-picker-meta {
        padding: 10px 12px 12px;
        display: flex;
        flex-direction: column;
        gap: 2px;
        text-align: left;
      }
      .image-picker-name {
        font-weight: 600;
        font-size: 13px;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }
      .image-picker-date {
        font-size: 11px;
        color: #605e5c;
      }
      .image-picker-footer {
        padding: 16px 32px 24px;
        border-top: 1px solid #f3f2f1;
        display: flex;
        flex-direction: column;
        gap: 12px;
      }
      .image-picker-feedback {
        font-size: 13px;
        color: #605e5c;
      }
      .image-picker-selected {
        padding: 8px 12px;
        background: #e8f4f8;
        border-left: 3px solid #0067b8;
        border-radius: 4px;
        font-size: 13px;
        color: #323130;
      }
      .image-picker-selected strong {
        color: #0067b8;
        margin-right: 6px;
      }
      .image-picker-selected-name {
        font-weight: 600;
        color: #0067b8;
      }
      .image-picker-footer > div:last-child {
        display: flex;
        align-items: center;
        justify-content: flex-end;
        gap: 12px;
      }
      .image-picker-actions {
        display: flex;
        gap: 12px;
      }
      .image-picker-actions button {
        min-width: 120px;
        border-radius: 8px;
        padding: 10px 18px;
        font-weight: 600;
        cursor: pointer;
      }
      .image-picker-cancel {
        border: 1px solid #c8c6c4;
        background: transparent;
      }
      .image-picker-confirm {
        border: none;
        background: #0067b8;
        color: #fff;
      }
    `;
    document.head.appendChild(style);
  }

  private showImagePickerToast(message: string, type: 'success' | 'error' = 'success'): void {
    const existing = document.querySelector('.image-picker-toast');
    if (existing) {
      existing.remove();
    }

    const toast = document.createElement('div');
    toast.className = `image-picker-toast ${type === 'error' ? 'error' : ''}`;
    toast.textContent = message;
    document.body.appendChild(toast);

    requestAnimationFrame(() => toast.classList.add('visible'));

    setTimeout(() => {
      toast.classList.remove('visible');
      setTimeout(() => toast.remove(), 300);
    }, 4000);
  }

  private buildAbsoluteUrl(serverRelativeUrl: string): string {
    if (serverRelativeUrl.startsWith('http://') || serverRelativeUrl.startsWith('https://')) {
      return serverRelativeUrl;
    }

    const siteUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
    const webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    const sitePath = new URL(siteUrl).pathname;

    if (serverRelativeUrl.startsWith(sitePath)) {
      const domain = new URL(siteUrl).origin;
      return `${domain}${serverRelativeUrl}`;
    }

    const cleanUrl = serverRelativeUrl.startsWith('/') ? serverRelativeUrl : `/${serverRelativeUrl}`;
    return `${webUrl}${cleanUrl}`;
  }

  private buildThumbnailUrl(absoluteUrl: string): string {
    return `${this.context.pageContext.web.absoluteUrl}/_layouts/15/getpreview.ashx?resolution=3&path=${encodeURIComponent(absoluteUrl)}`;
  }

  private escapeODataValue(value: string): string {
    return value.replace(/'/g, "''");
  }
}

