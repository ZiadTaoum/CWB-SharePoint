import { SPFI } from "@pnp/sp";

/**
 * Helper method to process base64 images in HTML content and convert them to SharePoint URLs
 * This should be called before saving form data to SharePoint
 */
export class Base64ImageProcessor {
  private sp: SPFI;
  // Default max dimensions and quality for image compression
  private maxWidth: number = 1200;
  private maxHeight: number = 1200;
  private jpegQuality: number = 0.8;
  private maxFileSizeKB: number = 500;
  
  // private context: any;  
  constructor(sp: SPFI, context?: any, options?: { maxWidth?: number; maxHeight?: number; jpegQuality?: number; maxFileSizeKB?: number }) {
    this.sp = sp;
    if (options) {
      this.maxWidth = options.maxWidth || this.maxWidth;
      this.maxHeight = options.maxHeight || this.maxHeight;
      this.jpegQuality = options.jpegQuality || this.jpegQuality;
      this.maxFileSizeKB = options.maxFileSizeKB || this.maxFileSizeKB;
    }
    // this.context = context;
    // 
  }

  /**
   * Compress/resize a base64 image to reduce file size
   * Returns the compressed base64 string
   */
  private async compressBase64Image(base64Data: string, mimeType: string): Promise<string> {
    try {
      // Get the actual MIME type from the base64 data
      const mimeMatch = base64Data.match(/data:image\/([^;]+);base64,/);
      if (mimeMatch) {
        mimeType = mimeMatch[1];
      }

      // Convert base64 to Image object
      const img = await this.loadImage(base64Data);
      
      // Calculate new dimensions while maintaining aspect ratio
      let { width, height } = this.calculateDimensions(img.width, img.height);
      
      // Create canvas with new dimensions
      const canvas = document.createElement('canvas');
      canvas.width = width;
      canvas.height = height;
      
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        console.warn('[Base64ImageProcessor] Could not get canvas context, returning original');
        return base64Data;
      }
      
      // Use high-quality image scaling
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      
      // Draw the resized image
      ctx.drawImage(img, 0, 0, width, height);
      
      // Convert to the appropriate format (use JPEG for photos, PNG for others with transparency)
      let outputMimeType = `image/${mimeType}`;
      if (mimeType === 'png') {
        // Keep PNG for images that need transparency
      } else {
        // Convert to JPEG for better compression
        outputMimeType = 'image/jpeg';
      }
      
      // Try to get the image as base64 with compression
      let compressedBase64 = await this.canvasToBase64(canvas, outputMimeType, this.jpegQuality);
      
      // If still too large, reduce quality and try again
      let quality = this.jpegQuality;
      while (this.getBase64SizeKB(compressedBase64) > this.maxFileSizeKB && quality > 0.3) {
        quality -= 0.1;
        compressedBase64 = await this.canvasToBase64(canvas, outputMimeType, quality);
      }
      
      // If still too large after quality reduction, reduce dimensions further
      let finalBase64 = compressedBase64;
      let currentWidth = width;
      let currentHeight = height;
      
      while (this.getBase64SizeKB(finalBase64) > this.maxFileSizeKB && currentWidth > 300) {
        currentWidth = Math.round(currentWidth * 0.8);
        currentHeight = Math.round(currentHeight * 0.8);
        
        // Recreate canvas with smaller dimensions
        canvas.width = currentWidth;
        canvas.height = currentHeight;
        ctx.drawImage(img, 0, 0, currentWidth, currentHeight);
        
        finalBase64 = await this.canvasToBase64(canvas, outputMimeType, quality);
      }
      
      console.log('[Base64ImageProcessor] Image compressed:', {
        originalSize: this.getBase64SizeKB(base64Data),
        compressedSize: this.getBase64SizeKB(finalBase64),
        originalDimensions: `${img.width}x${img.height}`,
        newDimensions: `${currentWidth}x${currentHeight}`,
        reduction: `${Math.round((1 - this.getBase64SizeKB(finalBase64) / this.getBase64SizeKB(base64Data)) * 100)}%`
      });
      
      return finalBase64;
      
    } catch (error) {
      console.error('[Base64ImageProcessor] Error compressing image:', error);
      return base64Data; // Return original if compression fails
    }
  }

  /**
   * Load an image from base64 data
   */
  private loadImage(base64Data: string): Promise<HTMLImageElement> {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('Failed to load image'));
      img.src = base64Data;
    });
  }

  /**
   * Calculate new dimensions maintaining aspect ratio
   */
  private calculateDimensions(width: number, height: number): { width: number; height: number } {
    let newWidth = width;
    let newHeight = height;
    
    // If image is smaller than max, don't upscale
    if (width <= this.maxWidth && height <= this.maxHeight) {
      return { width, height };
    }
    
    // Calculate aspect ratio
    const ratio = Math.min(this.maxWidth / width, this.maxHeight / height);
    
    newWidth = Math.round(width * ratio);
    newHeight = Math.round(height * ratio);
    
    return { width: newWidth, height: newHeight };
  }

  /**
   * Convert canvas to base64
   */
  private canvasToBase64(canvas: HTMLCanvasElement, mimeType: string, quality: number): Promise<string> {
    return new Promise((resolve) => {
      const dataUrl = canvas.toDataURL(mimeType, quality);
      resolve(dataUrl);
    });
  }

  /**
   * Get approximate file size in KB from base64 string
   */
  private getBase64SizeKB(base64Data: string): number {
    // Base64 encoding uses 4 characters for every 3 bytes
    // Remove the data URL prefix to get just the encoded data
    const base64String = base64Data.split(',')[1] || base64Data;
    const bytes = (base64String.length * 3) / 4;
    return Math.round(bytes / 1024);
  }

  /**
   * Upload a base64 image to SharePoint using PnPjs files API
   */
  private async uploadBase64ImageToSharePoint(
    base64Data: string,
    fileName: string,
    documentLibraryName: string = 'SiteAssets'
  ): Promise<string> {
    try {
      // Get web URL
      // const web = await this.sp.web.select('Url')();
      
      // Extract MIME type from base64
      const mimeMatch = base64Data.match(/data:image\/([^;]+);base64,/);
      let mimeType = mimeMatch ? mimeMatch[1] : 'png';
      
      // Compress the image before uploading to reduce file size
      
      const compressedBase64 = await this.compressBase64Image(base64Data, mimeType);
      
      // Convert base64 to array buffer using fetch
      const response = await fetch(compressedBase64);
      const blob = await response.blob();
      
      
      
      // Use PnPjs to upload - using files.addUsingPath which is the correct method
      const serverRelativeUrl = `/${documentLibraryName}/${fileName}`;
      
      await this.sp.web.getFolderByServerRelativePath(`/${documentLibraryName}`).files.addUsingPath(fileName, blob);
      
      return serverRelativeUrl;
    } catch (error) {
      console.error('[Base64ImageProcessor] Error uploading file:', error);
      throw error;
    }
  }

  public async processBase64ImagesInHtml(
    htmlContent: string,
    documentLibraryName: string = 'SiteAssets'
  ): Promise<string> {
    if (!htmlContent || typeof htmlContent !== 'string') {
      return htmlContent;
    }

    // Check if there are any base64 images in the HTML
    const base64ImageRegex = /<img[^>]+src=["'](data:image\/[^;]+;base64,[^"']+)["']/gi;
    const matches = htmlContent.match(base64ImageRegex);
    
    if (!matches || matches.length === 0) {
      
      return htmlContent;
    }

    

    let processedHtml = htmlContent;
    const web = await this.sp.web.select('Url')();
    const webUrl = web.Url;
    const webUrlObj = new URL(webUrl);
    const baseUrl = webUrlObj.origin;

    // Process each base64 image
    for (const match of matches) {
      try {
        // Extract the base64 data
        const srcMatch = match.match(/src=["'](data:image\/[^;]+;base64,[^"']+)["']/i);
        if (!srcMatch || !srcMatch[1]) {
          continue;
        }

        const base64Data = srcMatch[1];
        const mimeTypeMatch = base64Data.match(/data:image\/([^;]+);base64,/);
        const mimeType = mimeTypeMatch ? mimeTypeMatch[1] : 'png';
        
        // Generate a unique filename for the SharePoint upload.
        const timestamp = Date.now();
        const fileName = `image_${timestamp}_${crypto.randomUUID()}.${mimeType}`;

        
        
        // Upload to SharePoint
        const serverRelativeUrl = await this.uploadBase64ImageToSharePoint(base64Data, fileName, documentLibraryName);

        // Construct the SharePoint URL
        const sharePointUrl = `${baseUrl}${serverRelativeUrl}`;
        

        // Replace the base64 src with the SharePoint URL in the HTML
        const escapedBase64 = base64Data.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const replaceRegex = new RegExp(`src=["']${escapedBase64}["']`, 'gi');
        processedHtml = processedHtml.replace(replaceRegex, `src="${sharePointUrl}"`);
        
        

      } catch (error) {
        console.error('[Base64ImageProcessor] Error processing base64 image:', error);
        // Keep the original base64 image if upload fails
      }
    }

    return processedHtml;
  }

  /**
   * Process form data to convert base64 images in Body and other rich text fields
   */
  public async processFormDataImages(
    formData: Record<string, unknown>,
    documentLibraryName?: string
  ): Promise<Record<string, unknown>> {
    const processedData = { ...formData };
    
    // List of field names that might contain HTML with images
    const richTextFields = ['Body', 'Description', 'Content', 'Details', 'ArabicBody', 'EnglishBody'];
    
    for (const fieldName of richTextFields) {
      const fieldValue = processedData[fieldName];
      
      if (fieldValue && typeof fieldValue === 'string' && fieldValue.includes('data:image/')) {
        
        
        try {
          const libraryName = documentLibraryName || 'SiteAssets';
          processedData[fieldName] = await this.processBase64ImagesInHtml(
            fieldValue,
            libraryName
          );
          
        } catch (error) {
          console.error('[Base64ImageProcessor] Error processing field:', fieldName, error);
          // Keep original value if processing fails
        }
      }
    }
    
    return processedData;
  }
}
