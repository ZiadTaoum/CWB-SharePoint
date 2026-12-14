import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI } from "@pnp/sp";

export interface IQuickLinksProps {
  siteUrl: string; // https://neweratechnology.sharepoint.com/sites/DubaiHealth/English
  listName: string; // Quick Links
  context: WebPartContext;
  disablePagination?: boolean;  // default false
  useSecondDesign?: boolean;    // default false (when true, render the exact second design)
  pageSize?: number;            // used only when pagination is enabled
  viewAllUrl?: string;          // link for the "View All / عرض الكل" button in second design
  showFavorites?: boolean;      // default true (when false, show arrow instead of heart)
  enableShowFilter?: boolean;   // default true (when false, show all items regardless of Show field)
  enableCarousel?: boolean;     // default false (when true, show dot navigation instead of numbered pagination)
  carouselItemsPerPage?: number; // items per carousel slide (default 8)
  carouselTotalItems?: number;   // maximum total items to show in carousel (default 0 = all items)
  carouselAutoRotate?: boolean; // default false (when true, auto-rotate carousel)
  carouselInterval?: number;    // seconds between auto-rotation (default 3)
  viewName?: string;            // The SharePoint view name to use when fetching items
  noItemsHtml?: string;         // HTML to display when no items are found

  sp: SPFI;
  currentUserDisplayName?: string;
}

export interface IQuickLinkItem {
  ID: number;
  Title: string;
  ArabicTitle?: string;
  ToolTip?: string;
  ArabicToolTip?: string;
  // Link can be stored as a plain string or SharePoint URL object { Url, Description }
  Link?: string | { Url?: string; Description?: string };
  ArabicLink?: string | { Url?: string; Description?: string };
  SVG?: string;
  UsersLiked?: string;
  Order0?: number; // Order field (internal name: Order0)
  Show?: boolean; // Show/Hide field
  IsExternal?: boolean; // External link field
  LastLikedDate?: string; // Tracks when item was last liked (for sorting)
}

export interface IQuickLinksState {
  userEmail: string;
  items: IQuickLinkItem[];
  searchQuery: string;
  loading: boolean;
}