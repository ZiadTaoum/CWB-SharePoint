import { SPHttpClient } from '@microsoft/sp-http';

export class ImageUploadService {

    constructor(
        private spHttpClient: SPHttpClient,
        private siteUrl: string
    ) { }
    // private async getRequestDigest() {
    //     const res = await fetch(
    //         "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/_api/contextinfo",
    //         {
    //             method: "POST",
    //             headers: {
    //                 Accept: "application/json;odata=verbose",
    //             },
    //         }
    //     );

    //     const data = await res.json();
    //     return data.d.GetContextWebInformation.FormDigestValue;
    // }
    public async uploadImage(
        file: Blob,
        fileName: string,
        libraryRelativePath: string
    ): Promise<string> {
        // 1. Escape single quotes in fileName for the OData URL
        const escapedFileName = fileName.replace(/'/g, "''");

        const uploadUrl =
            `${this.siteUrl}/_api/web/GetFolderByServerRelativeUrl('${libraryRelativePath}')` +
            `/Files/add(url='${escapedFileName}',overwrite=true)`;

        const response = await this.spHttpClient.post(
            uploadUrl,
            SPHttpClient.configurations.v1,
            {
                body: file,
                headers: {
                    // Using standard JSON (OData V4)
                    'Accept': 'application/json',
                }
            }
        );

        if (!response.ok) {
            const text = await response.text();
            throw new Error(`Upload failed: ${response.status} - ${text}`);
        }

        const data = await response.json();

        // 2. Fix: Access ServerRelativeUrl directly (no .d) 
        // We check both just in case your environment settings vary
        const serverRelativeUrl = data.ServerRelativeUrl || (data.d && data.d.ServerRelativeUrl);

        // Get just the origin (https://tenant.sharepoint.com)
        const url = new URL(this.siteUrl);
        const origin = url.origin;

        return `${origin}${serverRelativeUrl}`;
    }

    /**
     * Upload a file to a document library identified by its display title.
     * Uses /_api/web/lists/getByTitle('<title>')/RootFolder/Files/add(...) which
     * resolves permissions through the list object rather than the folder path,
     * avoiding 403 errors that can occur with GetFolderByServerRelativeUrl.
     */
    public async uploadImageByListTitle(
        file: Blob,
        fileName: string,
        listTitle: string
    ): Promise<string> {
        const escapedFileName = fileName.replace(/'/g, "''");
        const escapedTitle = listTitle.replace(/'/g, "''");

        const uploadUrl =
            `${this.siteUrl}/_api/web/lists/getByTitle('${escapedTitle}')/RootFolder/Files/add(url='${escapedFileName}',overwrite=true)`;

        const response = await this.spHttpClient.post(
            uploadUrl,
            SPHttpClient.configurations.v1,
            {
                body: file,
                headers: { 'Accept': 'application/json' }
            }
        );

        if (!response.ok) {
            const text = await response.text();
            throw new Error(`Upload failed: ${response.status} - ${text}`);
        }

        const data = await response.json();
        const serverRelativeUrl = data.ServerRelativeUrl || (data.d && data.d.ServerRelativeUrl);
        const url = new URL(this.siteUrl);
        const origin = url.origin;
        return `${origin}${serverRelativeUrl}`;
    }

}
