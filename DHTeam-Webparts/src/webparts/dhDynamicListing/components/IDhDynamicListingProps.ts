import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI } from "@pnp/sp";

export interface IDhDynamicListingProps {
  context: WebPartContext;
  sp: SPFI;
  enableSingleList: string,
  lists: string,
  enableGallery?: string;
  viewAllUrl?: string;
  viewAllUrlSiteSettingsKey?: string; // Site Settings key to read View All URL from (e.g., "ViewAllUrl")
  defaultViewAllText?: string;
  filterInUrl?: string;
  otherConditonTemplate?: string;
  // Tabs
  tabsList?: string;
  tabsField?: string;
  htmlTemplateTabs?: string;
  webPartSubTitle?: string;
  defaultFieldText?: string;
  customHeader?: boolean;
  headerTemplate?: string;
  viewName?: string; // The SharePoint view name to use when fetching items

  // Items
  itemsList?: string;
  lookupField?: string;
  enableExpandLookup?: string; // Toggle to enable expanding lookup fields
  expandLookupFields?: string[]; // Array of lookup field names to expand
  enableBlankTarget?: string; // Toggle to enable expanding lookup fields
  blankTargetField?: string;
  htmlTemplate?: string;
  rowTemplate?: string;
  itemsPerPage?: string;
  isDocumentLibrary:string;
  enablePagination?: string;
  itemsToDisplay?: number;
  scrollMode?: string; // "true" or "false"

  // Sorting / Filtering
  filterField?: string;
  filterValue?: string;
  orderByField?: string;
  orderByAsc?: string;

  // Dates
  dateFields?: string;
  dateFormat?: string;
  EnableDateFilter?: string;
  dateField?: string;
  MultiDateFilter?: string[];
  dateFilterTargetDiv?: string; // Optional div ID to render the date filter externally
  renderDateFilterWithItems?: string; // Toggle to control inline rendering inside items container
  // Web part UI
  webPartTitle?: string;
  isArabic?: boolean;
  customCss?: string;
  customScript?: string;
  arabicFieldAliasesJson?: string; // JSON map: { "JobTitle": "Job_x0020_Title_x003a__x0020_Ara" }
  manyDropDownInOne?: string;
  // Root site for SP requests
  siteRoot?: string

  // Rich text support
  enableRichText?: string; // Enable/disable rich text rendering for all fields
  richTextFields?: string[]; // Array of field names that should preserve HTML formatting (optional, if empty, applies to all fields);
  filterConditions?: string;
  filterOperator?: "AND" | "OR";

  // ✅ NEW: No items message
  noItemsHtml?: string;
  // ✅ Social features
  enableLikes?: boolean;
  enableComments?: boolean;
  // Carousel (optional - backward compatible)
  enableCarousel?: string; // "true" | "false"
  carouselAutoPlay?: string; // "true" | "false"
  carouselInterval?: string; // milliseconds (e.g., "3000")
  carouselItemsToShow?: string; // (e.g., "1")
  carouselResponsive?: string; // JSON string: {"0":{"items":1},"600":{"items":2}}
  carouselItemsToScroll?: string; // (e.g., "1")
  carouselShowArrows?: string; // "true" | "false"
  carouselShowDots?: string; // "true" | "false"
  carouselDotsTargetSelector?: string; // CSS selector to move dots into (e.g., ".news-dots-host")
  carouselArrowsTargetSelector?: string; // CSS selector to move arrows into (e.g., ".news-arrows-host")
  carouselInfiniteLoop?: string; // "true" | "false"
  carouselPauseOnHover?: string; // "true" | "false"
  carouselTransitionSpeed?: string; // milliseconds (e.g., "500")
  carouselFillEmptySlots?: string; // "true" | "false"
  AllowSearch?: string;
  searchTargetDiv?: string; // ID of div where search should be rendered (e.g., "search-container")
  searchVariant?: 'default' | 'compact' | 'large'; // Style variant for search
  enableFilterLookup?: string;
  useFiltersSidebarLayout?: boolean;
  lookupFieldFilters?: string[]; // ✅ multiple lookup fields
  lookupSourceLists?: string[];  // ✅ corresponding source lists
  excludeFromArabicNumeralTranslation?: string[]; // ✅ Fields to exclude from Arabic numeral translation (e.g., ID, CustomID)

  // Image field names (dynamic, in priority order)
  imageFieldNames?: string[]; // Array of field names to check for images (e.g., ["Photos", "ImageUrl", "Thumbnail"])

  // Server-side date filtering
  enableServerDateFilter?: string; // "true" | "false"
  periodDaysManual?: number; // Manual override in days
  siteSettingsKey?: string; // Defaults to 'NewJoinerPeriod'
  serverDateField?: string; // Field to compare with period (DateTime)
}
