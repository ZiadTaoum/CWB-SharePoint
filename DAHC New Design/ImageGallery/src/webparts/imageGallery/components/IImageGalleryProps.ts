import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IImageGalleryProps {
  libUrl: string;
  spContext: WebPartContext; // SPA-safe: always pass context
}
