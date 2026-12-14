// src/webparts/GenericItemsDetails/components/GenericItemsDetails.tsx
import * as React from "react";
const JSZip = require("jszip");
import { SPFI } from "@pnp/sp";
import { getSPForEnglishSite, getSP } from "../../../pnpjsConfig";
import { SPHttpClient } from "@microsoft/sp-http";
import { createRoot, Root } from "react-dom/client";
import SocialComponent from "./SocialComponent";
// @ts-expect-error - fslightbox-react doesn't have TypeScript definitions
import FsLightbox from "fslightbox-react";
import { ERROR_MAP } from "./errors";

// Invisible marker injected in place of an empty field value. A post-render DOM pass
// (applyEmptyFieldStatus) finds each marker, tags its wrapping element with
// data-status="Empty", then removes the marker. The whole feature is scoped to URLs
// under ".../English/it/..." or ".../Arabic/it/..." (case-insensitive).
const EMPTY_FIELD_SENTINEL = '<span data-dl-empty-field="1" style="display:none"></span>';

// Special marker for empty Location / ArabicLocation values. Unlike the generic
// sentinel above (which only tags its immediate wrapper), this one instructs the
// post-render pass (applyEmptyFieldStatus) to fully HIDE the containing block that
// holds the location (e.g. <div class="info-item">), including its icon/img, instead
// of rendering the "Not Listed" fallback text. Only the block that contains this
// token is hidden, so other locations elsewhere are unaffected.
const EMPTY_LOCATION_FIELD_SENTINEL = '<span data-dl-empty-location="1" style="display:none"></span>';

const isEmptyFieldStatusEnabledForUrl = (): boolean => {
  try {
    const href = String(window.location.href || "").toLowerCase();
    return /\/(english|arabic)\/it\//.test(href);
  } catch {
    return false;
  }
};

// Appends the empty-field sentinel after default text, but only when the current URL
// is in an allowed section. Elsewhere the text is returned untouched.
const appendEmptyFieldSentinel = (text: string): string => {
  return isEmptyFieldStatusEnabledForUrl() ? `${text}${EMPTY_FIELD_SENTINEL}` : text;
};

// Given an empty-location marker, resolve the block element that should be hidden.
// The location token typically lives deep inside a structured block, e.g.:
//   <div class="info-item">
//     <span class="icon-wrap"><svg/img .../></span>
//     <div class="info-title"><h3>Location</h3><p>{{Location}}</p></div>
//   </div>
// We want to hide the whole "info-item" block so the icon/img disappears too.
// Strategy: walk up from the marker and prefer the nearest ancestor <div> that ALSO
// contains an icon/image element (svg, img, or a .icon-wrap). If none is found, fall
// back to the nearest ancestor <div>, then to the immediate parent. The walk stops at
// the fragment root so an entire card is never hidden.
const resolveEmptyLocationContainer = (marker: HTMLElement, root: HTMLElement): HTMLElement | null => {
  const immediateParent = marker.parentElement;
  if (!immediateParent || immediateParent === root) return null;

  const hasIcon = (el: HTMLElement): boolean => {
    try {
      return !!el.querySelector("svg, img, .icon-wrap, [class*='icon']");
    } catch {
      return false;
    }
  };

  let nearestDiv: HTMLElement | null = null;
  let current: HTMLElement | null = immediateParent;
  while (current && current !== root) {
    if (current.tagName && current.tagName.toLowerCase() === "div") {
      if (!nearestDiv) nearestDiv = current;
      // Prefer the first block that groups both the location text and its icon/img.
      if (hasIcon(current)) return current;
    }
    const next: HTMLElement | null = current.parentElement;
    if (!next || next === root) break;
    current = next;
  }

  // No block with an icon found: hide the nearest wrapping <div>, else the parent.
  return nearestDiv || immediateParent;
};

// Finds every empty-field sentinel in the rendered HTML, tags the element that directly
// wraps it with data-status="Empty", then removes the sentinel. Outside allowed URLs the
// markers are stripped without tagging anything. Empty-location markers additionally hide
// their whole containing block (icon + text) and always apply regardless of URL scope.
const applyEmptyFieldStatus = (html: string): string => {
  const hasEmptyFieldMarker = html && html.indexOf("data-dl-empty-field") !== -1;
  const hasEmptyLocationMarker = html && html.indexOf("data-dl-empty-location") !== -1;
  if (!hasEmptyFieldMarker && !hasEmptyLocationMarker) return html;

  const emptyFieldStatusEnabled = isEmptyFieldStatusEnabledForUrl();

  // Nothing to do via the DOM: generic tagging is URL-scoped, but location hiding always applies.
  if (!emptyFieldStatusEnabled && !hasEmptyLocationMarker) {
    return html.replace(/<span data-dl-empty-field="1"[^>]*><\/span>/g, "");
  }

  try {
    const root = document.createElement("div");
    root.innerHTML = html;

    // Empty Location / ArabicLocation: hide the containing block (incl. its icon/img).
    const locationMarkers = Array.from(root.querySelectorAll("[data-dl-empty-location]"));
    locationMarkers.forEach((marker) => {
      const containerToHide = resolveEmptyLocationContainer(marker as HTMLElement, root);
      if (containerToHide && containerToHide !== root) {
        containerToHide.setAttribute("data-status", "Empty");
        (containerToHide as HTMLElement).style.display = "none";
      }
      marker.parentNode?.removeChild(marker);
    });

    // Generic empty-field markers only tag their immediate wrapper, and only when the
    // feature is enabled for the current URL. Otherwise strip them silently.
    const markers = Array.from(root.querySelectorAll("[data-dl-empty-field]"));
    markers.forEach((marker) => {
      if (emptyFieldStatusEnabled) {
        const parent = marker.parentElement;
        if (parent && parent !== root) {
          parent.setAttribute("data-status", "Empty");
        }
      }
      marker.parentNode?.removeChild(marker);
    });

    return root.innerHTML;
  } catch {
    return html
      .replace(/<span data-dl-empty-field="1"[^>]*><\/span>/g, "")
      .replace(/<span data-dl-empty-location="1"[^>]*><\/span>/g, "");
  }
};

const hideEmptyLinkControls = (html: string): string => {
  if (!html || !/<a\b/i.test(html)) return html;

  try {
    const root = document.createElement("div");
    root.innerHTML = html;
    const defaultTexts = new Set(["not listed", "غير مذكور"]);

    root.querySelectorAll("a").forEach((anchor) => {
      const href = String(anchor.getAttribute("href") || "").trim();
      const isMissing = !href || href.includes("{{") ||
        defaultTexts.has(href.toLowerCase()) ||
        href.toLowerCase() === "[object object]" ||
        href.toLowerCase() === "undefined" ||
        href.toLowerCase() === "null";
      if (!isMissing) return;

      const control = anchor.closest("button") || anchor;
      (control as HTMLElement).style.display = "none";
    });

    return root.innerHTML;
  } catch {
    return html;
  }
};

export interface IGenericItemsDetailsProps {
  context: any;

  // Site & Data Source
  siteRoot?: string; // Root site URL override
  englishSegment: string; // Usually "English"
  webUrlOverride?: string; // Optional full web URL override
  listTitle: string; // e.g., "News", "Announcements", "Offers"

  // ID Resolution
  idParamName: string; // e.g., "CustomID"
  fallbackParamNames: string[]; // e.g., "ID,id,ItemID,itemId"

  // Data Fetching
  listSelect: string; // e.g., "ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Date,Image"
  listExpand: string; // e.g., "Image"

  // Templates & Styling
  detailsTemplate: string; // HTML template
  customCss?: string; // Custom CSS
  customScript?: string; // Custom JavaScript

  // Date Formatting
  dateFormat?: string; // Date format preference

  // Security & Behavior
  allowRawInTemplates: boolean; // Allow {{Field|raw}} bypassing sanitizer
  disableSWNavPreload: boolean; // Disable service worker navigationPreload

  // UI Settings
  webPartTitle?: string; // Section title
  isArabic?: boolean; // Language detection override
  defaultFieldText?: string; // Default text for empty fields (English)
  defaultFieldTextArabic?: string; // Default text for empty fields (Arabic)

  // Social Features
  enableLikes?: boolean; // Enable likes functionality
  enableComments?: boolean; // Enable comments functionality

  // Folder Files Mode
  fetchFolderFiles?: boolean; // Enable folder files mode (fetch all files from folder)
  enableImageDownload?: boolean; // Enable image download button in folder gallery
  enableOrderBy?: string;
  orderByField?: string;
  orderByDirection?: string;
  enableMultiImageDownload?: boolean;
  filterConditions?: string;
  filterOperator?: "AND" | "OR";

  // Error Page Mode
  enableErrorPageMode?: boolean;
  errorIdParamName?: string; // default: "ErrorID"

}

type AnyItem = Record<string, any>;

const getFilterFieldValue = (item: AnyItem, fieldPath: string): any => {
  const getKey = (value: any, name: string): string | undefined => {
    if (value == null || typeof value !== "object") return undefined;
    return Object.keys(value).find((key) => key.toLowerCase() === name.toLowerCase());
  };

  const directKey = getKey(item, fieldPath);
  if (directKey) return item[directKey];

  let value: any = item;
  for (const part of fieldPath.split(".").filter(Boolean)) {
    if (value == null || typeof value !== "object") return undefined;
    const key = getKey(value, part);
    if (!key) return undefined;
    value = value[key];
  }
  return value;
};

const getFilterToday = (): Date => {
  try {
    const today = new Date().toLocaleDateString("en-CA", { timeZone: "Asia/Dubai" });
    const [year, month, day] = today.split("-").map(Number);
    return new Date(year, month - 1, day);
  } catch {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    return today;
  }
};

const parseFilterDate = (rawValue: any, preserveTime = false): Date | null => {
  let value = rawValue;
  if (value && typeof value === "object" && !(value instanceof Date)) {
    value = value.dateTime ?? value.value ?? value.LookupValue ?? value.Title;
  }
  if (value instanceof Date) {
    if (isNaN(value.getTime())) return null;
    if (preserveTime) return value;
    try {
      const localDate = value.toLocaleDateString("en-CA", { timeZone: "Asia/Dubai" });
      const [year, month, day] = localDate.split("-").map(Number);
      return new Date(year, month - 1, day);
    } catch {
      return new Date(value.getFullYear(), value.getMonth(), value.getDate());
    }
  }
  if (typeof value !== "string") return null;

  const text = value.trim().split(";#").pop() || "";
  const dateOnly = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (dateOnly) {
    const [year, month, day] = dateOnly.slice(1).map(Number);
    return preserveTime
      ? new Date(year, month - 1, day, 23, 59, 59, 999)
      : new Date(year, month - 1, day);
  }

  const slashDate = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})(?:[T\s].*)?$/);
  if (slashDate) {
    const a = Number(slashDate[1]);
    const b = Number(slashDate[2]);
    const year = Number(slashDate[3]);
    const day = a <= 12 && b > 12 ? b : a;
    const month = a <= 12 && b > 12 ? a : b;
    const time = text.match(/[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?/);
    return new Date(
      year,
      month - 1,
      day,
      time ? Number(time[1]) : preserveTime ? 23 : 0,
      time ? Number(time[2]) : preserveTime ? 59 : 0,
      time ? Number(time[3] || 0) : preserveTime ? 59 : 0,
      preserveTime && !time ? 999 : 0
    );
  }

  const dashDateTime = text.match(/^(\d{4})-(\d{2})-(\d{2})[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (dashDateTime && !/^\d{4}-\d{2}-\d{2}T.*(?:Z|[+-]\d{2}:?\d{2})$/i.test(text)) {
    const [, year, month, day, hours, minutes, seconds] = dashDateTime;
    const parsed = new Date(
      Number(year),
      Number(month) - 1,
      Number(day),
      Number(hours),
      Number(minutes),
      Number(seconds || 0)
    );
    if (preserveTime) return parsed;
    return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  }

  if (!/^\d{4}-\d{2}-\d{2}T/.test(text)) return null;
  const parsed = new Date(text);
  if (isNaN(parsed.getTime())) return null;
  if (preserveTime) return parsed;
  try {
    const localDate = parsed.toLocaleDateString("en-CA", { timeZone: "Asia/Dubai" });
    const [year, month, day] = localDate.split("-").map(Number);
    return new Date(year, month - 1, day);
  } catch {
    return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  }
};

const parseFilterLine = (line: string): { field: string; value: string; op: string } => {
  const operators = [
    { regex: />=/, op: ">=" },
    { regex: /<=/, op: "<=" },
    { regex: /!=/, op: "!=" },
    { regex: /\bnot contains\b/i, op: "not contains" },
    { regex: /\bcontains\b/i, op: "contains" },
    { regex: /\bbetween\b/i, op: "between" },
    { regex: />/, op: ">" },
    { regex: /</, op: "<" },
    { regex: /=/, op: "=" }
  ];
  for (const operator of operators) {
    const match = operator.regex.exec(line);
    if (match && match.index !== undefined) {
      return {
        field: line.slice(0, match.index).trim(),
        value: line.slice(match.index + match[0].length).trim(),
        op: operator.op
      };
    }
  }
  throw new Error(`Invalid filter condition: ${line}`);
};

const getConfiguredFilterFields = (conditions: string): string[] =>
  conditions.split(/\r?\n/).map((line) => line.trim()).filter(Boolean)
    .map((line) => parseFilterLine(line).field);

const addFilterFieldsToSelect = (
  selectFields: string[],
  availableFields: string[],
  conditions: string
): void => {
  const hasWildcard = selectFields.includes("*");
  getConfiguredFilterFields(conditions).forEach((field) => {
    const availableField = availableFields.find(
      (candidate) => candidate.toLowerCase() === field.toLowerCase()
    );
    if (availableField) {
      if (!hasWildcard && !selectFields.some((selected) => selected.toLowerCase() === availableField.toLowerCase())) {
        selectFields.push(availableField);
      }
      return;
    }

    const lookupProjection = field.replace(/\./g, "/");
    if (
      field.includes(".") &&
      !selectFields.some((selected) => selected.toLowerCase() === lookupProjection.toLowerCase())
    ) {
      selectFields.push(lookupProjection);
    } else if (
      !field.includes(".") &&
      !hasWildcard &&
      !selectFields.some((selected) => selected.toLowerCase() === field.toLowerCase())
    ) {
      selectFields.push(field);
    }
  });
};

const matchesFilterConditions = (
  item: AnyItem,
  conditions: string,
  filterOperator: "AND" | "OR" = "AND"
): boolean => {
  const lines = conditions.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  if (!lines.length) return true;

  const toDateOperand = (rawValue: string): Date | null => {
    const value = rawValue.trim().replace(/^['"]|['"]$/g, "");
    const relativeToday = value.match(/^(?:today|\[today\])(?:\s*([+-]\d+))?$/i);
    if (relativeToday) {
      const date = getFilterToday();
      date.setDate(date.getDate() + Number(relativeToday[1] || 0));
      return date;
    }
    if (!/^\d{4}-\d{2}-\d{2}(?:T.*)?$|^\d{1,2}[/-]\d{1,2}[/-]\d{4}(?:\s.*)?$/.test(value)) {
      return null;
    }
    return parseFilterDate(value);
  };

  const isNowOperand = (rawValue: string): boolean =>
    /^(?:now|\[now\])(?:\s*[+-]\d+)?$/i.test(rawValue.trim().replace(/^['"]|['"]$/g, ""));

  const toNowTimestamp = (rawValue: string): number => {
    const value = rawValue.trim().replace(/^['"]|['"]$/g, "");
    const offset = value.match(/^(?:now|\[now\])\s*([+-]\d+)$/i);
    return Date.now() + (offset ? Number(offset[1]) * 24 * 60 * 60 * 1000 : 0);
  };

  const normalize = (rawValue: any): any => {
    if (rawValue == null || rawValue === "") return null;
    if (typeof rawValue === "object") {
      if (rawValue.dateTime != null || rawValue.value != null) {
        rawValue = rawValue.dateTime ?? rawValue.value;
      } else if (rawValue.Id != null) {
        rawValue = rawValue.Id;
      } else if (rawValue.Title != null) {
        rawValue = rawValue.Title;
      }
    }
    if (typeof rawValue === "string") {
      const numericValue = Number(rawValue.trim());
      if (rawValue.trim() !== "" && Number.isFinite(numericValue)) return numericValue;
      return rawValue.trim().toLowerCase();
    }
    return rawValue;
  };

  const compare = (left: any, right: any, op: string): boolean => {
    switch (op) {
      case "=": return left == right;
      case "!=": return left != right;
      case ">": return left > right;
      case "<": return left < right;
      case ">=": return left >= right;
      case "<=": return left <= right;
      case "contains": return left != null && String(left).includes(String(right));
      case "not contains": return left == null || !String(left).includes(String(right));
      default: return false;
    }
  };

  const results = lines.map((line) => {
    const parsed = parseFilterLine(line);
    if (!parsed.field) throw new Error(`Filter condition is missing a field: ${line}`);
    const rawItemValue = getFilterFieldValue(item, parsed.field);

    if (parsed.op === "between") {
      const parts = parsed.value.split(",").map((part) => part.trim());
      if (parts.length !== 2) throw new Error(`Invalid between condition: ${line}`);
      if (parts.some(isNowOperand)) {
        const itemDate = parseFilterDate(rawItemValue, true);
        if (!itemDate) return false;
        const bounds = parts.map((part) =>
          isNowOperand(part) ? toNowTimestamp(part) : (parseFilterDate(part, true)?.getTime() ?? NaN)
        );
        return itemDate.getTime() >= bounds[0] && itemDate.getTime() <= bounds[1];
      }
      const itemDate = parseFilterDate(rawItemValue);
      const dateBounds = parts.map(toDateOperand);
      if (itemDate && dateBounds.every((bound): bound is Date => bound !== null)) {
        return itemDate >= dateBounds[0] && itemDate <= dateBounds[1];
      }
      const value = normalize(rawItemValue);
      const bounds = parts.map(normalize);
      return value >= bounds[0] && value <= bounds[1];
    }

    if (isNowOperand(parsed.value)) {
      const itemDate = parseFilterDate(rawItemValue, true);
      if (!itemDate) return parsed.op === "!=";
      const itemTime = itemDate.getTime();
      const targetTime = toNowTimestamp(parsed.value);
      if (parsed.op === "=") return Math.floor(itemTime / 1000) === Math.floor(targetTime / 1000);
      if (parsed.op === "!=") return Math.floor(itemTime / 1000) !== Math.floor(targetTime / 1000);
      return compare(itemTime, targetTime, parsed.op);
    }

    const itemDate = parseFilterDate(rawItemValue);
    const filterDate = toDateOperand(parsed.value);
    if (itemDate && filterDate) return compare(itemDate.getTime(), filterDate.getTime(), parsed.op);

    const itemValue = normalize(rawItemValue);
    const filterValue = normalize(parsed.value);
    return compare(itemValue, filterValue, parsed.op);
  });

  return filterOperator === "OR" ? results.some(Boolean) : results.every(Boolean);
};

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

const GenericItemsDetails: React.FC<IGenericItemsDetailsProps> = (props) => {
  const {
    context,
    siteRoot,
    englishSegment,
    webUrlOverride,
    listTitle,
    idParamName,
    fallbackParamNames,
    listSelect,
    listExpand,
    allowRawInTemplates,
    disableSWNavPreload,
    detailsTemplate,
    customCss,
    customScript,
    dateFormat,
    webPartTitle,
    isArabic: isArabicProp,
    defaultFieldText,
    defaultFieldTextArabic,
    enableLikes,
    enableComments,
    enableOrderBy,
    orderByField,
    orderByDirection,
    filterConditions,
    filterOperator,
    fetchFolderFiles,
    enableImageDownload,
    enableMultiImageDownload,
    enableErrorPageMode,
    errorIdParamName,
  } = props;

  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState<string | null>(null);
  const [item, setItem] = React.useState<AnyItem | null>(null);
  const [items, setItems] = React.useState<AnyItem[]>([]); // For folder files mode
  const [folderItem, setFolderItem] = React.useState<AnyItem | null>(null); // Store folder item for breadcrumb
  const [isArabicBase, setIsArabic] = React.useState(false);
  // Derive isArabic: URL/prop detection OR the fetched item's IsArabic field (for per-item Arabic jobs)
  const isArabic = isArabicBase || (item !== null && (item as any).IsArabic === true);
  const fetchingRef = React.useRef(false); // Prevent multiple simultaneous fetches
  // const lookupArabicTitleCacheRef = React.useRef<Map<string, boolean>>(new Map());
  const lastBreadcrumbTitleRef = React.useRef<string | null>(null); // Track last dispatched breadcrumb title to avoid duplicate events
  const [lightboxToggler, setLightboxToggler] = React.useState(false);
  const [lightboxSlideIndex, setLightboxSlideIndex] = React.useState(1);
  const [lightboxSources, setLightboxSources] = React.useState<string[]>([]);
  const [selectedDownloadIndexes, setSelectedDownloadIndexes] = React.useState<number[]>([]);
  const socialRoots = React.useRef<Map<HTMLElement, Root>>(new Map());

  React.useEffect(() => {
    return () => {
      socialRoots.current.forEach((root) => root.unmount());
      socialRoots.current.clear();
    };
  }, []);
  const detailsWrapRef = React.useRef<HTMLDivElement | null>(null);
  let urlCheckInterval: any = null;
  let initialUrl = window.location.href;

  // Language detection
  React.useEffect(() => {
    if (isArabicProp !== undefined) {
      setIsArabic(isArabicProp);
    } else {
      let detectedArabic = false;
      try {
        const href = window.location.href;
        const u = new URL(href);
        const segs = u.pathname
          .split("/")
          .filter(Boolean)
          .map((s) => String(s).toLowerCase());
        detectedArabic = segs.includes("arabic") || segs.includes("ar");
      } catch {
        const pageUrl =
          (context.pageContext?.site?.absoluteUrl || "") +
          (context.pageContext?.site?.serverRelativeUrl || "");
        const urlLower = String(pageUrl || "").toLowerCase();
        detectedArabic = /\/(arabic|ar)(\/|$)/i.test(urlLower);
      }
      setIsArabic(detectedArabic);
    }
  }, [isArabicProp, context]);

  // Helper to check if a URL has a video file extension
  const isVideoFileExtension = React.useCallback((url: string): boolean => {
    const videoExtensions = [".mp4", ".webm", ".ogg", ".mov", ".avi", ".mkv"];
    const lowerUrl = String(url || '').toLowerCase();
    return videoExtensions.some(ext => lowerUrl.endsWith(ext));
  }, []);

  const sp: SPFI = React.useMemo(() => {
    // Use webUrlOverride if provided, otherwise use siteRoot
    const targetUrl =
      webUrlOverride ||
      (siteRoot ? siteRoot : context.pageContext.web.absoluteUrl);

    // Normalize the URL - if it's a relative path, make it absolute
    let normalizedUrl = targetUrl.trim();
    if (
      normalizedUrl.startsWith("/sites/") &&
      !normalizedUrl.startsWith("http")
    ) {
      // Convert relative path to absolute URL
      const tenantUrl = context.pageContext.site.absoluteUrl;
      normalizedUrl = tenantUrl + normalizedUrl;
    }

    console.log("Component using normalized URL:", normalizedUrl);
    console.log("Current page URL:", context.pageContext.web.absoluteUrl);
    return getSPForEnglishSite(context, englishSegment, normalizedUrl);
  }, [context, siteRoot, englishSegment, webUrlOverride]);

  // Optional: disable navigation preload to avoid HTML fallbacks
  React.useEffect(() => {
    if (!disableSWNavPreload) return;
    try {
      if ("serviceWorker" in navigator) {
        navigator.serviceWorker.ready
          .then((reg: any) => reg.navigationPreload?.disable?.())
          .catch(() => { });
      }
    } catch { }
  }, [disableSWNavPreload]);

  // ------------ Utilities ------------
  // Helper function to get English site URL from current site URL
  const getEnglishSiteUrl = React.useCallback((): string => {
    // Use web.absoluteUrl to get the current subsite, not the site collection root
    const currentUrl =
      context.pageContext?.web?.absoluteUrl ||
      context.pageContext?.site?.absoluteUrl ||
      "";

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname
        .split("/")
        .filter((segment) => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(
        (seg) =>
          seg.toLowerCase() === "english" || seg.toLowerCase() === "arabic"
      );

      if (langIndex === -1) {
        // No language segment found, append /English
        return `${url.origin}/${pathSegments.join("/")}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = "English";

      return `${url.origin}/${englishSegments.join("/")}`;
    } catch (error) {
      console.error("[GenericItemsDetails] Error parsing URL:", error);
      // Fallback: replace /Arabic with /English
      return currentUrl
        .replace(/\/Arabic(\/|$)/i, "/English$1")
        .replace(/\/arabic(\/|$)/i, "/English$1");
    }
  }, [context]);

  // Helper function to format file size
  const formatFileSize = React.useCallback((bytes: number): string => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
  }, []);

  const toAbsoluteUrl = React.useCallback((rawUrl: string): string => {
    const value = String(rawUrl || '').trim();
    if (!value) return '';
    if (/^https?:\/\//i.test(value)) return value;
    if (value.startsWith('/')) return `${window.location.origin}${value}`;
    return `${window.location.origin}/${value}`;
  }, []);

  const triggerFileDownload = React.useCallback(async (rawUrl: string, fileName: string): Promise<void> => {
    const absoluteUrl = toAbsoluteUrl(rawUrl);
    if (!absoluteUrl) return;

    try {
      const response = await fetch(absoluteUrl, {
        credentials: 'include',
      });

      if (!response.ok) {
        throw new Error(`Download failed with status ${response.status}`);
      }

      const blob = await response.blob();
      const blobUrl = window.URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = blobUrl;
      link.download = fileName || 'download';
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.URL.revokeObjectURL(blobUrl);
    } catch (downloadError) {
      console.warn('[GenericItemsDetails] Blob download failed, falling back to direct download', downloadError);
      const link = document.createElement('a');
      link.href = absoluteUrl;
      link.download = fileName || 'download';
      link.target = '_self';
      document.body.appendChild(link);
      link.click();
      link.remove();
    }
  }, [toAbsoluteUrl]);

  const toggleSelectedIndex = React.useCallback((index: number): void => {
    setSelectedDownloadIndexes((prev) => {
      if (prev.includes(index)) {
        return prev.filter((value) => value !== index);
      }
      return [...prev, index].sort((a, b) => a - b);
    });
  }, []);

  const downloadSelectedImages = React.useCallback(async (): Promise<void> => {
    if (!fetchFolderFiles || !enableMultiImageDownload || items.length === 0) return;

    const uniqueIndexes = Array.from(
      new Set(selectedDownloadIndexes.filter((index) => index >= 0 && index < items.length))
    );
    if (uniqueIndexes.length === 0) return;

    const zip = new JSZip();
    const fileCounts = new Map<string, number>();

    await Promise.all(uniqueIndexes.map(async (index) => {
      const fileItem = items[index];
      const downloadSource = String(
        fileItem?.FileDownloadUrl ||
        fileItem?.DownloadUrl ||
        fileItem?.ServerRelativeUrl ||
        fileItem?.CoverImage ||
        ''
      ).trim();

      if (!downloadSource) return;

      const rawFileName = String(
        fileItem?.Title ||
        fileItem?.EnglishName ||
        fileItem?.Name ||
        fileItem?.FileLeafRef ||
        `image-${index + 1}`
      ).trim() || `image-${index + 1}`;

      const safeBaseName = rawFileName.replace(/[\\/:*?"<>|]+/g, "_").trim() || `image-${index + 1}`;
      const extension = safeBaseName.includes('.') ? "" : ".jpg";
      const baseName = safeBaseName + extension;
      const currentCount = fileCounts.get(baseName) || 0;
      fileCounts.set(baseName, currentCount + 1);

      const response = await fetch(toAbsoluteUrl(downloadSource), { credentials: "include" });
      if (!response.ok) return;

      const blob = await response.blob();
      const finalFileName = currentCount === 0 ? baseName : `${baseName.replace(/(\.[^./]+)?$/, `_${currentCount + 1}$1`)}`;
      zip.file(finalFileName, blob);
    }));

    const zipBlob = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 6 } });
    const link = document.createElement("a");
    const blobUrl = window.URL.createObjectURL(zipBlob);
    link.href = blobUrl;
    link.download = `selected-images-${new Date().toISOString().replace(/[:.]/g, "-")}.zip`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.URL.revokeObjectURL(blobUrl);
  }, [fetchFolderFiles, enableMultiImageDownload, items, selectedDownloadIndexes, toAbsoluteUrl]);

  const isDevModeEnabled = React.useCallback((): boolean => {
    try {
      const params = new URLSearchParams(window.location.search);
      const getParamCaseInsensitive = (name: string): string | null => {
        const direct = params.get(name);
        if (direct != null) return direct;
        const target = name.toLowerCase();
        let found: string | null = null;
        params.forEach((value, key) => {
          if (found != null) return;
          if (String(key).toLowerCase() === target) {
            found = value;
          }
        });
        return found;
      };

      const raw = String(getParamCaseInsensitive('devmode') || '').trim().toLowerCase();
      return raw === 'true' || raw === '1' || raw === 'yes' || raw === 'on';
    } catch {
      return false;
    }
  }, []);

  const redirectToErrorPage = React.useCallback((errorId: number): void => {
    if (isDevModeEnabled()) {
      const message = isArabic
        ? `وضع المطور مفعل: تم منع التحويل إلى صفحة الخطأ (ErrorID=${errorId})`
        : `Developer mode enabled: Error page redirect was bypassed (ErrorID=${errorId})`;
      console.warn('[GenericItemsDetails] Dev mode redirect bypass active', {
        errorId,
        href: window.location.href,
      });
      setError(message);
      setLoading(false);
      return;
    }

    try {
      const currentPath = window.location.pathname || '';
      if (currentPath.toLowerCase().includes('/sitepages/error.aspx')) {
        return;
      }

      const u = new URL(window.location.href);
      const segs = u.pathname.split('/').filter(Boolean);
      const langIdx = segs.findIndex((s) => {
        const ls = String(s).toLowerCase();
        return (
          ls === 'english' ||
          ls === 'en' ||
          ls === 'en-us' ||
          ls === 'arabic' ||
          ls === 'ar' ||
          ls === 'ar-sa'
        );
      });
      const redirectIsArabic = langIdx >= 0
        ? ['arabic', 'ar', 'ar-sa'].includes(String(segs[langIdx]).toLowerCase())
        : isArabic;

      let langRoot = '';
      if (langIdx >= 0) {
        segs[langIdx] = redirectIsArabic ? 'Arabic' : 'English';
        langRoot = `${u.origin}/${segs.slice(0, langIdx + 1).join('/')}`;
      } else {
        try {
          const webAbs = context.pageContext?.web?.absoluteUrl;
          const w = new URL(webAbs);
          const raw = `${w.origin}${w.pathname}`.replace(/\/$/, '');
          const normalized = raw.replace(
            /\/(english|en-us|en|arabic|ar-sa|ar)(\/|$)/i,
            `/${redirectIsArabic ? 'Arabic' : 'English'}$2`
          );
          langRoot = normalized !== raw
            ? normalized
            : `${raw}/${redirectIsArabic ? 'Arabic' : 'English'}`;
        } catch {
          langRoot = `${u.origin}`;
        }
      }

      const target = `${langRoot}/SitePages/Error.aspx?ErrorID=${encodeURIComponent(
        String(errorId)
      )}`;
      window.location.replace(target);
    } catch {
      // ignore
    }
  }, [context, isArabic, isDevModeEnabled]);

  const getIdFromUrl = React.useCallback((): number | null => {
    const tryParse = (v: string | null) =>
      v && Number.isFinite(Number(v)) ? Number(v) : null;

    const getParamCaseInsensitive = (params: URLSearchParams, name: string): string | null => {
      const direct = params.get(name);
      if (direct != null) return direct;
      const lowerName = name.toLowerCase();
      let found: string | null = null;
      params.forEach((value, key) => {
        if (found != null) return;
        if (String(key).toLowerCase() === lowerName) {
          found = value;
        }
      });
      return found;
    };
    try {
      const u = new URL(window.location.href);

      const allParamNames = [
        idParamName,
        ...fallbackParamNames,
        'CaseId',
        'CaseID',
        'CustomID',
        'CustomId'
      ];

      for (const key of allParamNames) {
        const v = tryParse(getParamCaseInsensitive(u.searchParams, key));
        if (v != null) return v;
      }

      // Hash: #?CustomID=12 or #CustomID=12
      const rawHash = u.hash?.replace(/^#/, "");
      if (rawHash) {
        const q = rawHash.includes("?") ? rawHash.split("?")[1] : rawHash;
        const sp = new URLSearchParams(q);

        for (const key of allParamNames) {
          const v = tryParse(getParamCaseInsensitive(sp, key));
          if (v != null) return v;
        }
      }
    } catch { }
    return null;
  }, [idParamName, fallbackParamNames]);

  const getIdInfoFromUrl = React.useCallback((): { status: 'ok' | 'missing' | 'invalid'; id?: number } => {
    const getParamCaseInsensitive = (params: URLSearchParams, name: string): string | null => {
      const direct = params.get(name);
      if (direct != null) return direct;
      const lowerName = name.toLowerCase();
      let found: string | null = null;
      params.forEach((value, key) => {
        if (found != null) return;
        if (String(key).toLowerCase() === lowerName) {
          found = value;
        }
      });
      return found;
    };

    try {
      const u = new URL(window.location.href);
      const allParamNames = [
        idParamName,
        ...fallbackParamNames,
        'CaseId',
        'CaseID',
        'CustomID',
        'CustomId'
      ];

      const tryResolve = (sp: URLSearchParams): string | null => {
        for (const key of allParamNames) {
          const raw = getParamCaseInsensitive(sp, key);
          if (raw != null && String(raw).trim() !== '') return raw;
        }
        return null;
      };

      const rawFromSearch = tryResolve(u.searchParams);
      if (rawFromSearch != null) {
        const n = Number(rawFromSearch);
        if (Number.isFinite(n) && n > 0) return { status: 'ok', id: n };
        return { status: 'invalid' };
      }

      const rawHash = u.hash?.replace(/^#/, '');
      if (rawHash) {
        const q = rawHash.includes('?') ? rawHash.split('?')[1] : rawHash;
        const sp = new URLSearchParams(q);
        const rawFromHash = tryResolve(sp);
        if (rawFromHash != null) {
          const n = Number(rawFromHash);
          if (Number.isFinite(n) && n > 0) return { status: 'ok', id: n };
          return { status: 'invalid' };
        }
      }
    } catch { }

    return { status: 'missing' };
  }, [fallbackParamNames, idParamName]);

  // Unused after year-hiding was disabled. Kept commented for reference.
  // const normalizeListNameForUpcomingCheck = (value?: string): string => {
  //   const raw = String(value ?? "").trim();
  //   if (!raw) return "";

  //   let decoded = raw;
  //   try {
  //     decoded = decodeURIComponent(raw);
  //   } catch {
  //     decoded = raw;
  //   }

  //   return decoded
  //     .toLowerCase()
  //     .replace(/%20/gi, "")
  //     .replace(/[_\-\s]+/g, "")
  //     .replace(/[^a-z0-9]/g, "");
  // };

  const shouldHideYearForUpcomingEvents = (): boolean => {
    // NOTE: Year-hiding for events / upcoming events lists is disabled.
    // The original detection logic is commented out below; dates now always
    // include the year regardless of the list/web part title.
    return false;

    // const candidates = [listTitle, webPartTitle];

    // return candidates.some((candidate) => {
    //   const raw = String(candidate || "");
    //   const normalized = normalizeListNameForUpcomingCheck(raw);
    //   const compactArabic = raw
    //     .toLowerCase()
    //     .replace(/[#\s_%-]+/g, "")
    //     .replace(/[^\u0600-\u06ff0-9a-z]/g, "");

    //   return normalized === "events"
    //     || normalized.includes("upcomingevents")
    //     || normalized.includes("upcomingevent")
    //     || normalized.includes("aleventsk")
    //     || normalized.includes("alahdathalmutadari")
    //     || compactArabic === "الفعاليات"
    //     || compactArabic === "الأحداث"
    //     || compactArabic.includes("الفعالياتالقادمة")
    //     || compactArabic.includes("الأحداثالقادمة");
    // });
  };

  const stripYearFromFormattedDate = (value: string, actualFormat: string, year: number): string => {
    const text = String(value ?? "").trim();
    if (!text || !/\d{4}/.test(text)) return text;

    const withoutYear = text
      .replace(new RegExp(`(^|[\\s,/-])${year}(?=$|[\\s,/-])`, "i"), "$1")
      .replace(/^[\s,/-]+|[\s,/-]+$/g, "")
      .trim();

    if (!withoutYear) return "";

    if (actualFormat === "yyyy-MM-dd") {
      return withoutYear.replace(/^[-/]+|[-/]+$/g, "").trim();
    }

    return withoutYear;
  };

  // Enhanced date formatting with Arabic digit support and multiple formats
  const formatDate = (dateStr: string, format?: string) => {
    if (!dateStr) return "";
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return dateStr;

    // Convert to Dubai timezone (Asia/Dubai - GMT+4)
    const dubaiDate = new Date(
      date.toLocaleString("en-US", { timeZone: "Asia/Dubai" })
    );

    let formatted = "";
    const actualFormat = format || dateFormat || "dd-MM-yyyy";
    const hideYear = shouldHideYearForUpcomingEvents();

    const day = dubaiDate.getDate();
    const month = dubaiDate.getMonth() + 1;
    const year = dubaiDate.getFullYear();
    const dayPadded = day.toString().padStart(2, "0");
    const monthPadded = month.toString().padStart(2, "0");

    // Month names in English and Arabic
    const monthNamesEn = [
      "January",
      "February",
      "March",
      "April",
      "May",
      "June",
      "July",
      "August",
      "September",
      "October",
      "November",
      "December",
    ];
    const monthNamesAr = [
      "يناير",
      "فبراير",
      "مارس",
      "أبريل",
      "مايو",
      "يونيو",
      "يوليو",
      "أغسطس",
      "سبتمبر",
      "أكتوبر",
      "نوفمبر",
      "ديسمبر",
    ];
    // Short month names (3-letter abbreviations) for dd-MON-YYYY format
    const monthsShortEN = [
      "Jan",
      "Feb",
      "Mar",
      "Apr",
      "May",
      "Jun",
      "Jul",
      "Aug",
      "Sep",
      "Oct",
      "Nov",
      "Dec",
    ];

    const monthName = isArabic
      ? monthNamesAr[month - 1]
      : monthNamesEn[month - 1];
    const monthNameShort = isArabic
      ? monthNamesAr[month - 1]
      : monthNamesEn[month - 1].substring(0, 3);

    // Arabic override: always render dates as "day monthName year" with English digits
    if (isArabic) {
      const arabicMonthName = monthNamesAr[month - 1];
      formatted = `${day} ${arabicMonthName} ${year}`;
      if (hideYear) {
        return `${day} ${arabicMonthName}`;
      }
      return formatted;
    }

    switch (actualFormat) {
      case "MM/dd/yyyy":
        formatted = `${monthPadded}/${dayPadded}/${year}`;
        break;
      case "yyyy-MM-dd":
        formatted = `${year}-${monthPadded}-${dayPadded}`;
        break;
      case "dd MMM yyyy":
        formatted = `${dayPadded} ${monthNameShort} ${year}`;
        break;
      case "dd MMMM yyyy":
        formatted = `${day} ${monthName} ${year}`;
        break;
      case "dd-MON-YYYY":
        // Same format as DahcNetwaysDynamicListing: uses short month name
        const monthNameForMon = monthsShortEN[month - 1];
        formatted = `${day} ${monthNameForMon} ${year}`;
        break;
      case "MMMM dd, yyyy":
        formatted = `${monthName} ${day}, ${year}`;
        break;
      case "dd-MM-yyyy":
      default:
        formatted = `${dayPadded}-${monthPadded}-${year}`;
        break;
    }

    if (hideYear) {
      return stripYearFromFormattedDate(formatted, actualFormat, year);
    }

    return formatted;
  };

  const formatTime = (dateStr: string, format?: string) => {
    if (!dateStr) return "";
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return "";

    // Convert to Dubai timezone (Asia/Dubai - GMT+4)
    const dubaiDate = new Date(
      date.toLocaleString("en-US", { timeZone: "Asia/Dubai" })
    );

    const actualFormat = format || "hh:mm tt";
    let formatted = "";

    const hours = dubaiDate.getHours();
    const minutes = dubaiDate.getMinutes();
    const seconds = dubaiDate.getSeconds();

    const hours12 = hours % 12 || 12;
    const hour12_2 = hours12.toString().padStart(2, "0");
    const minutes_2 = minutes.toString().padStart(2, "0");
    const ampm = hours >= 12 ? (isArabic ? "م" : "PM") : isArabic ? "ص" : "AM";

    switch (actualFormat) {
      case "HH:mm":
        formatted = `${hours.toString().padStart(2, "0")}:${minutes_2}`;
        break;
      case "HH:mm:ss":
        formatted = `${hours.toString().padStart(2, "0")}:${minutes_2}:${seconds
          .toString()
          .padStart(2, "0")}`;
        break;
      case "hh:mm tt":
        formatted = `${hour12_2}:${minutes_2} ${ampm}`;
        break;
      case "h:mm tt":
        formatted = `${hours12}:${minutes_2} ${ampm}`;
        break;
      default:
        // Default to 12-hour format with AM/PM (same as DahcNetwaysDynamicListing)
        formatted = `${hour12_2}:${minutes_2} ${ampm}`;
        break;
    }

    // Convert to Arabic digits if Arabic language
    if (isArabic) {
      formatted = translateDigits(formatted);
    }

    return formatted;
  };

  const formatDateTime = (
    dateStr: string,
    dateFormat?: string,
    timeFormat?: string
  ) => {
    if (!dateStr) return "";
    const datePart = formatDate(dateStr, dateFormat);
    // Default to 12-hour format with AM/PM if no time format specified (same as DahcNetwaysDynamicListing)
    const actualTimeFormat = timeFormat || "hh:mm tt";
    const timePart = formatTime(dateStr, actualTimeFormat);

    if (datePart && timePart) {
      return isArabic ? `${datePart} ${timePart}` : `${datePart} ${timePart}`;
    }
    return datePart || timePart;
  };

  const translateDigits = (input: string): string => {
    // Keep numbers in English digits on Arabic pages.
    // Arabic month names are handled by the monthNamesAr array directly.
    return input;
  };

  const stripHtmlTags = (html: string): string => {
    if (!html || typeof html !== "string") return html;

    // Check if the string contains HTML tags or entities
    const hasHtmlContent = /<[^>]*>/g.test(html) || /&[#\w]+;/g.test(html);
    if (!hasHtmlContent) return html;

    // Create a temporary div element to parse HTML and decode entities
    const tempDiv = document.createElement("div");
    tempDiv.innerHTML = html;

    // Get plain text content (this automatically decodes HTML entities like &nbsp;, &amp;, etc.)
    return tempDiv.textContent || tempDiv.innerText || "";
  };

  const sanitizeHtml = (raw?: string) => {
    if (!raw) return "";
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(raw, "text/html");

      // Remove dangerous elements entirely
      ["script", "iframe", "object", "embed", "link", "style"].forEach(
        (tag) => {
          doc.querySelectorAll(tag).forEach((n) => n.remove());
        }
      );
      // Strip risky attributes (keep class/style OUT for safety)
      doc.body.querySelectorAll("*").forEach((el: Element) => {
        el.removeAttribute("style");
        el.removeAttribute("class");
        Array.from(el.attributes).forEach((attr) => {
          if (/^on/i.test(attr.name)) el.removeAttribute(attr.name);
          if (
            (attr.name === "href" || attr.name === "src") &&
            /javascript:/i.test(attr.value || "")
          ) {
            el.removeAttribute(attr.name);
          }
        });
      });
      return doc.body.innerHTML || "";
    } catch {
      return raw || "";
    }
  };

  const getFieldValue = (path: string, data: AnyItem) => {
    // support nested path like Image.Url
    return path
      .split(".")
      .reduce<any>((acc, key) => (acc ? acc[key] : undefined), data);
  };

  const isUrlLikeValue = (value: any): boolean => {
    if (typeof value !== "string") return false;
    const text = value.trim();
    if (!text) return false;

    return (
      /^(https?:)?\/\//i.test(text) ||
      /^(mailto:|tel:|ftp:|data:image\/|blob:)/i.test(text) ||
      /^\/(sites|assets|_layouts|lists|siteassets)\//i.test(text) ||
      /\.(aspx|html?|pdf|docx?|xlsx?|pptx?|png|jpe?g|gif|webp|svg|mp4|mov|avi)(\?|#|$)/i.test(text)
    );
  };

  const isUrlImageOrLinkField = (fieldPath: string): boolean => {
    const normalized = String(fieldPath || "")
      .toLowerCase()
      .replace(/[^a-z0-9]/g, "");

    return [
      "url",
      "link",
      "href",
      "src",
      "image",
      "photo",
      "picture",
      "icon",
      "file",
      "attachment",
      "serverrelative",
      "cover",
      "thumbnail",
      "media",
      "download"
    ].some((token) => normalized.includes(token));
  };

  const shouldKeepValueUntranslated = (fieldPath: string, value: any): boolean => {
    return isUrlImageOrLinkField(fieldPath) || isUrlLikeValue(value);
  };

  const applyVacanciesArabicFallbackInPlace = React.useCallback((itm: any): void => {
    try {
      if (!itm || typeof itm !== 'object') return;
      const currentList = String(listTitle || '').trim().toLowerCase();
      if (currentList !== 'vacancies') return;
      const isArabicActive = isArabic || !!(itm as any).IsArabic;
      if (!isArabicActive) return;

      const hasValue = (v: any): boolean => {
        if (v === null || v === undefined) return false;
        if (typeof v === 'string') return v.trim() !== '';
        if (Array.isArray(v)) return v.length > 0;
        return true;
      };

      Object.keys(itm).forEach((rawKey) => {
        let cleanKey = rawKey;
        if (cleanKey.endsWith('.')) cleanKey = cleanKey.slice(0, -1);

        if (/^Arabic[A-Z0-9_]/.test(cleanKey)) {
          const baseKey = cleanKey.replace(/^Arabic/, '');
          const arabicVal = (itm as any)[cleanKey];
          if (baseKey && hasValue(arabicVal)) {
            (itm as any)[baseKey] = arabicVal;
          }
          return;
        }

        const suffixes = ['Ar', 'AR', '_Ar', '_AR', 'Arabic', '_Arabic'];
        const suffix = suffixes.find(s => cleanKey.endsWith(s));
        if (!suffix) return;
        const baseKey = cleanKey.slice(0, -suffix.length);
        const arabicVal = (itm as any)[cleanKey];
        if (baseKey && hasValue(arabicVal)) {
          (itm as any)[baseKey] = arabicVal;
        }
      });

      Object.keys(itm).forEach((k) => {
        const v = (itm as any)[k];
        if (!v || typeof v !== 'object') return;
        if (Array.isArray(v)) {
          v.forEach((x: any) => {
            if (x && typeof x === 'object' && hasValue(x.ArabicTitle)) {
              x.Title = x.ArabicTitle;
            }
          });
        } else {
          if (hasValue((v as any).ArabicTitle)) {
            (v as any).Title = (v as any).ArabicTitle;
          }
        }
      });
    } catch {
      // ignore
    }
  }, [listTitle, isArabic]);

  // const lookupListHasArabicTitle = React.useCallback(async (lookupListId: string): Promise<boolean> => {
  //   const cacheKey = String(lookupListId || '').trim().toLowerCase();
  //   if (!cacheKey) return false;
  //   const cached = lookupArabicTitleCacheRef.current.get(cacheKey);
  //   if (cached !== undefined) return cached;
  //   try {
  //     const lf = await (sp as any).web.lists.getById(lookupListId).fields.select('InternalName', 'Title')();
  //     const norm = (s: any): string => String(s || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  //     const has = (lf || []).some((f: any) => {
  //       const internal = norm(f?.InternalName);
  //       const title = norm(f?.Title);
  //       return internal === 'arabictitle' || title === 'arabictitle';
  //     });
  //     lookupArabicTitleCacheRef.current.set(cacheKey, !!has);
  //     return !!has;
  //   } catch {
  //     lookupArabicTitleCacheRef.current.set(cacheKey, false);
  //     return false;
  //   }
  // }, [sp]);

  // Helper function to get the appropriate default field text based on language
  const getDefaultFieldText = (): string | undefined => {
    if (isArabic) {
      // If Arabic text is explicitly set (even if empty), use it; otherwise fall back to English or default
      if (defaultFieldTextArabic !== undefined) {
        return defaultFieldTextArabic;
      }
      // If no Arabic text but English text is set, use English
      if (defaultFieldText !== undefined) {
        return defaultFieldText;
      }
      // Default Arabic fallback
      return "غير مذكور";
    } else {
      // If English text is explicitly set (even if empty), use it; otherwise fall back to default
      if (defaultFieldText !== undefined) {
        return defaultFieldText;
      }
      // Default English fallback
      return "Not Listed";
    }
  };

  // Enhanced template engine with better date handling and language support
  const renderTemplate = (tpl: string, data: AnyItem | AnyItem[]) => {
    // Handle {{#each items}} loop for folder files mode
    if (Array.isArray(data) && tpl.includes("{{#each items}}")) {
      const loopMatch = tpl.match(
        /\{\{#each items\}\}([\s\S]*?)\{\{\/each\}\}/
      );
      if (loopMatch) {
        const loopContent = loopMatch[1];
        const itemsHtml = data
          .map((item: AnyItem) => renderTemplate(loopContent, item))
          .join("");
        tpl = tpl.replace(loopMatch[0], itemsHtml);
      }
    }

    // If data is array but no loop, use first item or convert to single object
    const singleData = Array.isArray(data)
      ? data.length > 0
        ? data[0]
        : {}
      : data;

    // Handle social component placeholder first
    if (
      tpl.includes("{{socialComponent}}") &&
      (enableLikes || enableComments)
    ) {
      console.log(
        "Social component placeholder found, enableLikes:",
        enableLikes,
        "enableComments:",
        enableComments
      );
      const socialContainerId = `social-${singleData.ID || singleData.Id || "details"
        }`;
      tpl = tpl.replace(
        "{{socialComponent}}",
        `<div id="${socialContainerId}"></div>`
      );

      // Render social component after template is processed
      setTimeout(() => {
        const container = document.getElementById(socialContainerId);
        console.log(
          "Looking for container:",
          socialContainerId,
          "Found:",
          !!container,
          "Full data object:",
          singleData
        );

        // Try to find any ID-like property in the data
        const itemId =
          singleData.ID ||
          singleData.Id ||
          singleData.id ||
          singleData.ItemID ||
          singleData.itemId ||
          getIdFromUrl();
        console.log("Resolved itemId:", itemId);

        if (container && itemId) {
          const newsWebUrl = getEnglishSiteUrl();
          console.log("Rendering social component with:", {
            listTitle,
            itemId,
            enableLikes,
            enableComments,
            newsWebUrl,
          });
          let socialRoot = socialRoots.current.get(container);
          if (!socialRoot) {
            socialRoot = createRoot(container);
            socialRoots.current.set(container, socialRoot);
          }
          socialRoot.render(
            <SocialComponent
              context={context}
              listName={listTitle}
              itemId={itemId}
              enableLikes={enableLikes || false}
              enableComments={enableComments || false}
              newsWebUrl={newsWebUrl}
            />
          );
        } else {
          console.log(
            "Cannot render social component - missing container or itemId"
          );
        }
      }, 100);
    }

    // Handle {{#each FieldName}} loops for array fields (e.g., {{#each Attachments}})
    // This must run before {{#if}} so that nested conditionals work correctly
    tpl = tpl.replace(
      /\{\{#each\s+(\w+)\}\}([\s\S]*?)\{\{\/each\}\}/g,
      (_m, fieldName, inner) => {
        // Skip if it's the special "items" loop (already handled above)
        if (fieldName === "items") {
          return _m; // Return original, let the items handler process it
        }

        // Get the field value from singleData (the current item)
        const fieldValue = getFieldValue(fieldName, singleData);

        // If field is an array, loop through it
        if (Array.isArray(fieldValue) && fieldValue.length > 0) {
          const itemsHtml = fieldValue
            .map((item: any) => {
              // For each item in the array, recursively render the inner template
              // This allows nested {{#if}} and other template features to work
              return renderTemplate(inner, item);
            })
            .join("");
          return itemsHtml;
        }

        // If field doesn't exist or is empty, return empty string
        return "";
      }
    );

    // handle {{#if ...}} sections first
    tpl = tpl.replace(
      /\{\{#if\s+([^}]+)\}\}([\s\S]*?)\{\{\/if\}\}/g,
      (_m, cond, inner) => {
        const v = getFieldValue(cond.trim(), data);
        return v ? inner : "";
      }
    );
    console.log("DETAILS ITEM:", item);

    // --- UNIVERSAL SHAREPOINT IMAGE FIELD HANDLING ---
    // --- FIX FOR ATTACHMENT-BASED IMAGE FIELD (Photos contains JSON string) ---
    // UNIVERSAL IMAGE HANDLER
    // if (tpl.includes("{{Photos}}")) {
    //   let url = "";

    //   try {
    //     const raw = singleData["Photos"];
    //     console.log("Photos raw:", raw);

    //     // CASE 2 FIRST: Attachment JSON (SharePoint reserved format)
    //     if (typeof raw === "string" && raw.includes("fileName")) {
    //       const img = JSON.parse(raw);
    //       if (img?.fileName) {

    //         // FIX: always force English instead of Arabic
    //         let base = context.pageContext.web.absoluteUrl
    //           .replace(/\/$/, "")
    //           .replace(/\/Arabic/i, "/English");

    //         console.log("Base URL:", base);

    //         url = `${base}/Lists/${listTitle}/Attachments/${singleData.ID}/${img.fileName}`;
    //       }
    //     }

    //     // CASE 1: Modern Image Column
    //     else if (typeof raw === "string" && raw.trim().startsWith("{")) {
    //       const img = JSON.parse(raw);
    //       if (img.serverUrl && img.serverRelativeUrl) {
    //         url = img.serverUrl + img.serverRelativeUrl;
    //       }
    //     }

    //     // CASE 3: Already URL string
    //     else if (typeof raw === "string" && raw.startsWith("http")) {
    //       url = raw;
    //     }

    //     // CASE 4: SP Attachment Array
    //     else if (raw?.length > 0 && raw[0]?.ServerRelativeUrl) {
    //       url = raw[0].ServerRelativeUrl;
    //     }

    //   } catch (e) {
    //     console.warn("Image parsing failed:", e);
    //   }

    //   // If no URL found, use default thumbnail
    //   if (!url) {
    //     const baseUrl = context.pageContext?.site?.absoluteUrl || context.pageContext?.web?.absoluteUrl || "";
    //     url = `${baseUrl}/Assets/DubaiHealth/images/default-thumb.png`;
    //   }

    //   tpl = tpl.replaceAll("{{Photos}}", url);
    // }
    // --- UNIVERSAL SHAREPOINT IMAGE FIELD HANDLING ---
    // --- UNIVERSAL SHAREPOINT IMAGE FIELD HANDLING ---
    // if (tpl.includes("{{Photos}}")) {
    //   let url = "";

    //   try {
    //     const raw = singleData["Photos"];

    //     // CASE 1: SharePoint "Image" Attachment (contains 'Reserved_ImageAttachment' or 'fileName')
    //     if (
    //       typeof raw === "string" &&
    //       (raw.includes("Reserved_ImageAttachment") || raw.includes("fileName"))
    //     ) {
    //       try {
    //         // Check if it's a JSON string
    //         const isJson = raw.trim().startsWith("{");
    //         const imgData = isJson ? JSON.parse(raw) : null;
    //         const fileName = isJson ? imgData?.fileName : raw; // Fallback to raw string if it's just the filename

    //         if (fileName) {
    //           // Force English site context as per your requirement
    //           let base = context.pageContext.web.absoluteUrl
    //             .replace(/\/$/, "")
    //             .replace(/\/Arabic/i, "/English");
    //           // Remove spaces AND ensure it's URL safe
    //           const noSpaces = listTitle.replaceAll(" ", "");
    //           const safeListTitle = encodeURIComponent(noSpaces);

    //           // Attachment URLs follow this pattern: .../Lists/ListName/Attachments/ID/FileName
    //           const itemId = singleData.ID || singleData.Id;
    //           url = `${base}/Lists/${safeListTitle}/Attachments/${itemId}/${fileName}`;
    //         }
    //       } catch (e) {
    //         console.error("Failed to parse Photos JSON", e);
    //       }
    //     }
    //     // CASE 2: Modern Image Column (Thumbnail JSON)
    //     else if (typeof raw === "string" && raw.trim().startsWith("{")) {
    //       const img = JSON.parse(raw);
    //       url = img.serverUrl
    //         ? img.serverUrl + img.serverRelativeUrl
    //         : img.serverRelativeUrl;
    //     }
    //     // CASE 3: Standard URL String or Relative Path
    //     else if (typeof raw === "string" && raw.length > 5) {
    //       url = raw;
    //     }
    //     // CASE 4: Standard Attachment Array (via Expand)
    //     else if (Array.isArray(raw) && raw.length > 0) {
    //       url = raw[0].ServerRelativeUrl || raw[0].Value;
    //     }
    //   } catch (e) {
    //     console.warn("Image parsing failed:", e);
    //   }

    //   // Cleanup: Make relative URLs absolute
    //   if (url && url.startsWith("/") && !url.startsWith("http")) {
    //     url = window.location.origin + url;
    //   }

    //   // Fallback to default if nothing found
    //   if (!url) {
    //     const baseUrl =
    //       context.pageContext?.site?.absoluteUrl ||
    //       context.pageContext?.web?.absoluteUrl ||
    //       "";
    //     url = `${baseUrl}/Assets/DubaiHealth/images/default-thumb.png`;
    //   }

    //   tpl = tpl.replaceAll("{{Photos}}", url);
    // }
    // --- UNIVERSAL SHAREPOINT IMAGE FIELD HANDLING ---
    // --- UNIVERSAL SHAREPOINT IMAGE FIELD HANDLING ---
    if (tpl.includes("{{Photos}}")) {
      let url = "";

      try {
        // 1. Try to get value from Photos field
        let raw = singleData["Photos"];

        // 2. If Photos is empty, check ImageUrl
        if (!raw || raw === "" || (Array.isArray(raw) && raw.length === 0)) {
          raw = singleData["ImageUrl"];
        }

        // Modern SharePoint Image column can arrive as JSON with serverUrl/serverRelativeUrl.
        const buildSharePointImageUrl = (img: any): string => {
          if (!img || typeof img !== "object") return "";
          if (img.serverUrl && img.serverRelativeUrl) {
            console.log("From Taher 1", String(img.serverRelativeUrl));
            if (String(img.serverRelativeUrl).includes(String(img.serverUrl).replace(/\/$/, ""))) {
              return `${String(img.serverRelativeUrl)}`;

            }
            else {
              return `${String(img.serverUrl).replace(/\/$/, "")}${String(img.serverRelativeUrl)}`;
            }
          }
          if (img.serverRelativeUrl) {
            //changes from taher
            // return `${window.location.origin}${String(img.serverRelativeUrl)}`;
            console.log("From Taher 2", String(img.serverRelativeUrl));
            if (String(img.serverRelativeUrl).includes(window.location.origin)) {
              return `${String(img.serverRelativeUrl)}`;

            }
            else {
              return `${window.location.origin}${String(img.serverRelativeUrl)}`;
            }
            return `${String(img.serverRelativeUrl)}`;
          }
          // if (img.serverUrl && img.serverRelativeUrl) {
          //   return `${String(img.serverUrl).replace(/\/$/, "")}${String(img.serverRelativeUrl)}`;
          // }
          // if (img.serverRelativeUrl) {
          //   return `${window.location.origin}${String(img.serverRelativeUrl)}`;
          // }
          if (img.Url) return String(img.Url);
          return "";
        };

        if (typeof raw === "string" && raw.trim().startsWith("{")) {
          const img = JSON.parse(raw);
          url = buildSharePointImageUrl(img);
        }
        // --- FIX: Handle the specific { Description: "...", Url: "..." } structure ---
        if (raw && typeof raw === "object" && raw.Url) {
          url = raw.Url;
        }
        else if (raw && typeof raw === "object" && raw.serverRelativeUrl) {
          url = buildSharePointImageUrl(raw);
        }
        // CASE 1: SharePoint "Image" Attachment JSON
        else if (!url && typeof raw === "string" && (raw.includes("Reserved_ImageAttachment") || raw.includes("fileName"))) {
          try {
            const isJson = raw.trim().startsWith("{");
            const imgData = isJson ? JSON.parse(raw) : null;
            const fileName = isJson ? imgData?.fileName : raw;

            url = buildSharePointImageUrl(imgData);
            if (!url && fileName) {
              let base = context.pageContext.web.absoluteUrl
                .replace(/\/$/, "")
                .replace(/\/Arabic/i, "/English");
              console.log("the single data Otype: ", singleData["odata.type"]);
              var nameOfList = singleData["odata.type"]?.replace("SP.Data.", "").replace("ListItem", "").replace(/_x0020_/g, " ");
              console.log("Name of List After Enhancements: ", nameOfList);
              //const noSpaces = listTitle.replaceAll(" ", "");
              //const safeListTitle = encodeURIComponent(noSpaces);
              const itemId = singleData.ID || singleData.Id;
              url = `${base}/Lists/${nameOfList}/Attachments/${itemId}/${fileName}`;
            }
          } catch (e) { console.error("Failed to parse Photos JSON", e); }
        }
        // CASE 2: Modern Image Column (Thumbnail JSON)
        else if (!url && typeof raw === "string" && raw.trim().startsWith("{")) {
          const img = JSON.parse(raw);
          url = buildSharePointImageUrl(img);
        }
        // CASE 3: Standard URL String
        else if (!url && typeof raw === "string" && raw.length > 5) {
          url = raw;
        }
        // CASE 4: Attachment Array
        else if (!url && raw?.length > 0 && raw[0]?.ServerRelativeUrl) {
          url = raw[0].ServerRelativeUrl;
        }
      } catch (e) {
        console.warn("Image parsing failed:", e);
      }

      // Cleanup & Fallback
      if (url && url.startsWith("/") && !url.startsWith("http")) {
        url = window.location.origin + url;
      }
      if (!url) {
        const baseUrl = context.pageContext?.site?.absoluteUrl || context.pageContext?.web?.absoluteUrl || "";
        url = `${baseUrl}/Assets/DubaiHealth/images/default-thumb.png`;
      }

      tpl = tpl.replaceAll("{{Photos}}", url);
    }

    if (tpl.includes("{{Location}}")) {
      const locationMapPin = getFieldValue("LocationMapPin", singleData) || getFieldValue("Location_x0020_Map_x0020_Pin", singleData) || getFieldValue("LocationMap", singleData) || "";
      const locationText = isArabic
        ? (getFieldValue("ArabicLocation", singleData) || getFieldValue("Arabic_Location", singleData) || getFieldValue("Location", singleData) || "")
        : (getFieldValue("Location", singleData) || "");
      const mapPinValue = typeof locationMapPin === "string" ? locationMapPin.trim() : "";
      const locationValue = typeof locationText === "string" ? locationText.trim() : "";
      const escapeHtml = (input: string): string => String(input || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");

      // Replace a token ONLY where it appears inside a quoted HTML attribute value
      // (e.g. title="{{Location}}"). The location normally resolves to HTML markup
      // which corrupts an attribute if injected raw, so in-attribute occurrences get
      // attribute-safe plain text while content-context tokens keep the rich markup.
      const replaceTokenInsideAttributes = (html: string, token: string, attrSafeValue: string): string => {
        if (html.indexOf(token) === -1) return html;
        const tokenRe = new RegExp(token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g");
        return html
          .replace(/="([^"]*)"/g, (full, inner) =>
            inner.indexOf(token) === -1 ? full : `="${inner.replace(tokenRe, attrSafeValue)}"`)
          .replace(/='([^']*)'/g, (full, inner) =>
            inner.indexOf(token) === -1 ? full : `='${inner.replace(tokenRe, attrSafeValue)}'`);
      };
      const safeLocation = escapeHtml(locationValue);

      // When Location is missing, do NOT render "Not Listed". Emit only the location
      // sentinel so the post-render pass hides the whole containing block (incl. icon).
      const locationReplacement = !locationValue
        ? EMPTY_LOCATION_FIELD_SENTINEL
        : (mapPinValue
          ? `<span class="dynamic-location-link" title="${safeLocation}" data-location-map-pin="${escapeHtml(mapPinValue)}" role="link" tabindex="0" style="color:inherit;cursor:pointer;">${safeLocation}</span>`
          : `<span class="dl-location-text" title="${safeLocation}">${safeLocation}</span>`);

      // 1) In-attribute usages -> plain, attribute-safe text.
      tpl = replaceTokenInsideAttributes(tpl, "{{Location}}", safeLocation);
      // 2) Remaining content-context usages -> rich location markup (link/plain + title).
      tpl = tpl.replace(/{{Location}}/g, locationReplacement);
    }

    if (tpl.includes("{{Arabiclocation}}") || tpl.includes("{{ArabicLocation}}")) {
      const locationMapPin = getFieldValue("LocationMapPin", singleData) || getFieldValue("Location_x0020_Map_x0020_Pin", singleData) || getFieldValue("LocationMap", singleData) || "";
      const locationText = getFieldValue("ArabicLocation", singleData) || getFieldValue("Arabic_Location", singleData) || getFieldValue("Location", singleData) || "";
      const mapPinValue = typeof locationMapPin === "string" ? locationMapPin.trim() : "";
      const locationValue = typeof locationText === "string" ? locationText.trim() : "";
      const escapeHtml = (input: string): string => String(input || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");

      // Replace a token ONLY where it appears inside a quoted HTML attribute value
      // (e.g. title="{{ArabicLocation}}"); content-context tokens keep the rich markup.
      const replaceTokenInsideAttributes = (html: string, token: string, attrSafeValue: string): string => {
        if (html.indexOf(token) === -1) return html;
        const tokenRe = new RegExp(token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g");
        return html
          .replace(/="([^"]*)"/g, (full, inner) =>
            inner.indexOf(token) === -1 ? full : `="${inner.replace(tokenRe, attrSafeValue)}"`)
          .replace(/='([^']*)'/g, (full, inner) =>
            inner.indexOf(token) === -1 ? full : `='${inner.replace(tokenRe, attrSafeValue)}'`);
      };
      const safeLocation = escapeHtml(locationValue);

      // When ArabicLocation is missing, do NOT render "Not Listed". Emit only the
      // location sentinel so the post-render pass hides the containing block (incl. icon).
      const locationReplacement = !locationValue
        ? EMPTY_LOCATION_FIELD_SENTINEL
        : (mapPinValue
          ? `<span class="dynamic-location-link" title="${safeLocation}" data-location-map-pin="${escapeHtml(mapPinValue)}" role="link" tabindex="0" style="color:inherit;cursor:pointer;">${safeLocation}</span>`
          : `<span class="dl-location-text" title="${safeLocation}">${safeLocation}</span>`);

      // 1) In-attribute usages -> plain, attribute-safe text.
      tpl = replaceTokenInsideAttributes(tpl, "{{Arabiclocation}}", safeLocation);
      tpl = replaceTokenInsideAttributes(tpl, "{{ArabicLocation}}", safeLocation);
      // 2) Remaining content-context usages -> rich location markup (link/plain + title).
      tpl = tpl.replace(/{{Arabiclocation}}/g, locationReplacement);
      tpl = tpl.replace(/{{ArabicLocation}}/g, locationReplacement);
    }

    const renderedTemplate = tpl.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_m, inner: string) => {
      // Wraps the default text for an empty field with the sentinel marker so a
      // post-render pass can tag its wrapping element with data-status="Empty".
      const emptyDefault = (): string => {
        const defaultValue = getDefaultFieldText();
        const text = defaultValue !== undefined ? defaultValue : "";
        return appendEmptyFieldSentinel(text);
      };
      // Coalesce A||B||C
      if (
        inner.includes("||") &&
        !inner.includes("|plain") &&
        !inner.includes("|text") &&
        !inner.includes("|raw") &&
        !inner.includes("|date") &&
        !inner.includes("|time") &&
        !inner.includes("|datetime")
      ) {
        const parts = inner.split("||").map((s) => s.trim());
        for (const p of parts) {
          const v = getFieldValue(p, singleData);
          if (v !== "" && v !== undefined && v !== null) {
            // Return sanitized HTML by default for coalesced values
            const stringVal = String(v);
            const sanitized = sanitizeHtml(stringVal);
            // Translate digits to Arabic for plain-text values only (not HTML, to avoid breaking CSS class names)
            if (isArabic && !/<[^>]+>/.test(sanitized) && !shouldKeepValueUntranslated(p, sanitized)) {
              return translateDigits(sanitized);
            }
            return sanitized;
          }
        }
        // All coalesced values are empty - return default text
        return emptyDefault();
      }

      const [name, pipe] = inner.split("|").map((s) => s.trim());
      let rawVal = getFieldValue(name, singleData);

      // SharePoint hyperlink fields may be used as {{Link}}, {{Url}}, or as a
      // nested token such as {{Link.Url}}. Resolve object-shaped hyperlinks to
      // their URL before the generic value handling runs.
      if (rawVal && typeof rawVal === "object" && isUrlImageOrLinkField(name)) {
        rawVal = rawVal.Url || rawVal.url || rawVal.href || "";
      }

      // Handle empty values (null, undefined, or empty string)
      // Skip this check for date/time/datetime pipes as they handle empty values themselves
      // For plain/text/raw pipes, we'll handle empty values after pipe processing
      if (
        !pipe ||
        (!pipe.startsWith("date") &&
          pipe !== "time" &&
          pipe !== "datetime" &&
          pipe !== "plain" &&
          pipe !== "text" &&
          pipe !== "raw")
      ) {
        if (rawVal === null || rawVal === undefined || rawVal === "") {
          // For image fields, use default thumbnail
          const fieldNameLower = name.toLowerCase();
          if (
            fieldNameLower.includes("image") ||
            fieldNameLower.includes("photo") ||
            fieldNameLower.includes("customized") ||
            fieldNameLower.includes("cover")
          ) {
            const baseUrl =
              context.pageContext?.site?.absoluteUrl ||
              context.pageContext?.web?.absoluteUrl ||
              "";
            const defaultImg = `${baseUrl}/Assets/DubaiHealth/images/default-thumb.png`;
            return defaultImg;
          }

          // For other fields, use defaultFieldText or fallback text
          return emptyDefault();
        }
      }

      // Date formatting pipes
      if (pipe === "date") {
        // Check for empty values before formatting
        if (!rawVal || rawVal === null || rawVal === undefined || rawVal === "") {
          return emptyDefault();
        }
        const formatted = formatDate(String(rawVal));
        // If formatDate returns empty (invalid date), return default text
        if (!formatted || formatted.trim() === "") {
          return emptyDefault();
        }
        return formatted;
      }
      if (pipe && pipe.startsWith("date:")) {
        // Check for empty values before formatting
        if (!rawVal || rawVal === null || rawVal === undefined || rawVal === "") {
          return emptyDefault();
        }
        const customFormat = pipe.split(":")[1];
        const formatted = formatDate(String(rawVal), customFormat);
        // If formatDate returns empty (invalid date), return default text
        if (!formatted || formatted.trim() === "") {
          return emptyDefault();
        }
        return formatted;
      }
      // Time formatting pipes
      if (pipe === "time") {
        if (
          !rawVal ||
          rawVal === null ||
          rawVal === undefined ||
          rawVal === ""
        ) {
          return ""; // Return empty string for empty values, don't add N/A
        }
        const timeResult = formatTime(String(rawVal));
        // formatTime now returns empty string for invalid dates, so just return the result
        return timeResult || "";
      }
      if (pipe && pipe.startsWith("time:")) {
        if (
          !rawVal ||
          rawVal === null ||
          rawVal === undefined ||
          rawVal === ""
        ) {
          return ""; // Return empty string for empty values, don't add N/A
        }
        const customFormat = pipe.split(":")[1];
        const timeResult = formatTime(String(rawVal), customFormat);
        // formatTime now returns empty string for invalid dates, so just return the result
        return timeResult || "";
      }
      // DateTime formatting pipes
      if (pipe === "datetime") {
        return formatDateTime(String(rawVal ?? ""));
      }
      if (pipe && pipe.startsWith("datetime:")) {
        const formats = pipe.split(":")[1];
        if (formats.includes(",")) {
          const [dateFormat, timeFormat] = formats.split(",");
          return formatDateTime(String(rawVal ?? ""), dateFormat, timeFormat);
        } else {
          return formatDateTime(String(rawVal ?? ""), formats);
        }
      }
      // Plain text pipe - strips all HTML tags and decodes entities
      if (pipe === "plain" || pipe === "text") {
        const textValue = stripHtmlTags(String(rawVal ?? ""));
        // If empty after stripping, return default text
        if (!textValue || textValue.trim() === "") {
          return emptyDefault();
        }
        return textValue;
      }
      // Raw content pipe - completely unfiltered
      if (pipe === "raw") {
        const rawValue = String(rawVal ?? "");
        // If empty, return default text
        if (!rawValue || rawValue.trim() === "") {
          return emptyDefault();
        }
        return allowRawInTemplates ? rawValue : sanitizeHtml(rawValue);
      }
      // Default: return sanitized HTML (preserves HTML structure but removes dangerous content)
      // If value is empty, return default text
      if (rawVal === null || rawVal === undefined || rawVal === "") {
        return emptyDefault();
      }
      const stringVal = sanitizeHtml(String(rawVal));
      // Translate digits to Arabic for plain-text values only (not HTML, to avoid breaking CSS class names)
      if (isArabic && !/<[^>]+>/.test(stringVal) && !shouldKeepValueUntranslated(name, stringVal)) {
        return translateDigits(stringVal);
      }
      return stringVal;
    });

    return hideEmptyLinkControls(renderedTemplate);
  };

  // ------------ Error Logging ------------
  const submitError = React.useCallback(
    async (err: any) => {
      try {
        const errorCode = err?.status || err?.code || "999";
        const errorInfo = ERROR_MAP[errorCode] || ERROR_MAP["999"];

        console.error(
          `[GenericItemsDetails][${errorCode}] ${errorInfo.en}`,
          err
        );

        // Get SP instance for logging (use siteRoot if available, otherwise use current site)
        const targetSP: SPFI = getSP(context, siteRoot);

        // Log to SharePoint list WebPartLogs
        await targetSP.web.lists.getByTitle("WebPartLogs").items.add({
          Title: `Error ${errorCode}`,
          LogType: "Error",
          WebPartName: "GenericItemsDetails",
          Message: errorInfo.en,
          ArabicMessage: errorInfo.ar,
          StackTrace: err?.stack || "No stack trace",
          PageUrl: {
            Url: window.location.href,
            Description: document.title,
          },
          Timestamp: new Date(),
          Details: JSON.stringify(err, Object.getOwnPropertyNames(err)),
          SubmittedBy: "Unknown User",
          UserEmail: "N/A",
        });
      } catch (logErr) {
        console.warn("Failed to log error to WebPartLogs:", logErr);
      }
    },
    [context, siteRoot]
  );

  // ------------ Data ------------
  const fetchDetails = React.useCallback(async () => {
    // Prevent multiple simultaneous fetches
    if (fetchingRef.current) {
      console.log("Fetch already in progress, skipping duplicate call");
      return;
    }

    fetchingRef.current = true;
    setLoading(true);
    setError(null);

    try {
      // Folder files mode: fetch all files from folder
      if (fetchFolderFiles) {
        const params = new URLSearchParams(window.location.search);
        const getParamCaseInsensitive = (p: URLSearchParams, name: string): string | null => {
          const direct = p.get(name);
          if (direct != null) return direct;
          const lowerName = name.toLowerCase();
          let found: string | null = null;
          p.forEach((value, key) => {
            if (found != null) return;
            if (String(key).toLowerCase() === lowerName) {
              found = value;
            }
          });
          return found;
        };

        const getParamFromUrl = (name: string): string | null => {
          // 1) Querystring
          const fromSearch = getParamCaseInsensitive(params, name);
          if (fromSearch != null) return fromSearch;

          // 2) Hash (SharePoint sometimes uses #/SitePages/Page.aspx?Param=...)
          try {
            const rawHash = window.location.hash?.replace(/^#/, "") || "";
            if (!rawHash) return null;
            const hashQuery = rawHash.includes("?") ? rawHash.split("?")[1] : "";
            if (!hashQuery) return null;
            const hashParams = new URLSearchParams(hashQuery);
            return getParamCaseInsensitive(hashParams, name);
          } catch {
            return null;
          }
        };

        const currentFileName = (window.location.pathname || "").split("/").pop() || "";
        const currentFileNameLower = currentFileName.toLowerCase();

        const inferredListTitleFromUrl =
          getParamFromUrl("ListTitle") ||
          getParamFromUrl("Library") ||
          getParamFromUrl("List") ||
          getParamFromUrl("$List") ||
          "";

        const isBrandGuidelineDetails =
          currentFileNameLower === "brandguidlinedetails.aspx" ||
          currentFileNameLower.includes("brandguidl");

        const effectiveListTitle =
          (String(listTitle || "").trim() ||
            String(inferredListTitleFromUrl || "").trim() ||
            (isBrandGuidelineDetails ? "BrandGuidlinesGallery" : ""));

        // Some libraries have a display title that differs from the URL segment.
        // For URL/path construction we should prefer the known folder name.
        const baseFolderPathForUrl = isBrandGuidelineDetails
          ? "BrandGuidlinesGallery"
          : effectiveListTitle.replace(/\s+/g, "");

        // Some environments use the display title with spaces (e.g. "Brand Guidlines Gallery").
        // Try multiple title candidates when resolving the list.
        const listTitleCandidates = Array.from(
          new Set(
            [
              effectiveListTitle,
              effectiveListTitle.replace(/\s+/g, " ").trim(),
              effectiveListTitle.replace(/\s+/g, "").trim(),
              isBrandGuidelineDetails ? "Brand Guidlines Gallery" : "",
              isBrandGuidelineDetails ? "BrandGuidlinesGallery" : "",
            ].filter((t) => String(t || "").trim() !== "")
          )
        );

        const customId =
          getParamFromUrl(idParamName) ||
          getParamFromUrl('CaseId') ||
          getParamFromUrl('CaseID') ||
          getParamFromUrl('CustomID') ||
          getParamFromUrl('CustomId');
        const englishTitle = getParamFromUrl("English_Title") || getParamFromUrl("EnglishTitle");

        console.log(
          `[GenericItemsDetails] Fetching folder files. CustomID: ${customId}, English_Title: ${englishTitle}, List: ${effectiveListTitle || listTitle}`
        );

        if (!customId && !englishTitle) {
          redirectToErrorPage(1);
          return;
        }

        if (customId && (!Number.isFinite(Number(customId)) || Number(customId) <= 0)) {
          redirectToErrorPage(2);
          return;
        }

        // Get English site's server relative URL
        const englishWebInfo = await sp.web.select("ServerRelativeUrl")();
        const englishSiteRelativeUrl = englishWebInfo.ServerRelativeUrl;

        let targetFolderPath: string | null = null;

        // Find folder by CustomID from the list
        if (customId && effectiveListTitle) {
          try {
            // Get the folder item from the list by ID
            // For folders, use FileRef (full path) or FileLeafRef (folder name)
            let list: any = null;
            let lastListError: any = null;
            for (const candidate of listTitleCandidates) {
              try {
                list = (sp as any).web.lists.getByTitle(candidate);
                // Force a lightweight request to validate list exists
                await list.select("Id")();
                break;
              } catch (e: any) {
                lastListError = e;
                list = null;
              }
            }
            if (!list) {
              throw lastListError || new Error("List not found");
            }

            // Try to fetch with all fields first, fallback to basic fields if some don't exist
            let folderItem: any;
            try {
              folderItem = await list.items
                .getById(parseInt(customId, 10))
                .select(
                  "Id",
                  "FileLeafRef",
                  "FileRef",
                  "FileDirRef",
                  "ContentType",
                  "EnglishName",
                  "Title",
                  "ArabicName",
                  "Arabic_x0020_Name"
                )();
            } catch (fieldError: any) {
              // If some fields don't exist, try with only basic fields
              console.warn(
                `[GenericItemsDetails] Some fields not found, trying with basic fields:`,
                fieldError
              );
              // Fetch full item without select so we can still access custom fields
              // even if their internal names differ from what we expect.
              folderItem = await list.items.getById(parseInt(customId, 10))();
            }

            console.log(`[GenericItemsDetails] Found folder item:`, folderItem);

            // Map FileLeafRef to Name for consistency (FileLeafRef contains the folder name)
            // Name is not a list item field, but FileLeafRef contains the folder name
            const folderItemWithName = {
              ...folderItem,
              Name: folderItem.FileLeafRef || undefined,
            };

            // Store folder item for breadcrumb exposure
            setFolderItem(folderItemWithName);

            // Get folder path from the item
            // FileRef contains the full server relative URL to the folder
            if (folderItem.FileRef) {
              targetFolderPath = folderItem.FileRef;
            } else if (folderItem.FileLeafRef) {
              // If FileRef is not available, construct path from FileLeafRef
              // FileDirRef contains the parent directory, FileLeafRef is the folder name
              if (folderItem.FileDirRef) {
                targetFolderPath = `${folderItem.FileDirRef}/${folderItem.FileLeafRef}`;
              } else {
                // Fallback: construct from list root (list name without spaces)
                targetFolderPath = `${englishSiteRelativeUrl}/${baseFolderPathForUrl}/${folderItem.FileLeafRef}`;
              }
            } else {
              // Some folder items may not expose FileRef/FileLeafRef depending on list schema/permissions.
              // Try to resolve the folder URL via Folder/ServerRelativeUrl.
              try {
                const folderItemWithFolder: any = await list.items
                  .getById(parseInt(customId, 10))
                  .select(
                    "Id",
                    "FileLeafRef",
                    "FileRef",
                    "FileDirRef",
                    "Folder/ServerRelativeUrl",
                    "Folder/Name"
                  )
                  .expand("Folder")();

                const folderUrl: string | undefined = folderItemWithFolder?.Folder?.ServerRelativeUrl;
                const folderNameFromFolder: string | undefined = folderItemWithFolder?.Folder?.Name;
                if (folderUrl) {
                  targetFolderPath = folderUrl;
                } else if (folderItemWithFolder?.FileRef) {
                  targetFolderPath = folderItemWithFolder.FileRef;
                } else if (folderItemWithFolder?.FileLeafRef) {
                  targetFolderPath = `${englishSiteRelativeUrl}/${baseFolderPathForUrl}/${folderItemWithFolder.FileLeafRef}`;
                }

                // Improve breadcrumb exposure: store a better folder item shape when Folder info exists.
                if (folderUrl || folderNameFromFolder) {
                  const enrichedFolderItem: any = {
                    ...folderItem,
                    ...folderItemWithFolder,
                    FileRef: folderUrl || folderItemWithFolder?.FileRef || folderItem.FileRef,
                    Name:
                      folderItem.FileLeafRef ||
                      folderItemWithFolder?.FileLeafRef ||
                      folderNameFromFolder ||
                      folderItem.Name,
                  };
                  setFolderItem(enrichedFolderItem);
                }
              } catch (folderExpandErr) {
                console.warn(
                  "[GenericItemsDetails] Failed to expand Folder info for item; will attempt folder browsing fallback:",
                  folderExpandErr
                );
              }
            }

            // Last resort: browse library folders and match by list item ID
            if (!targetFolderPath) {
              try {
                const englishGalleryPath = `${englishSiteRelativeUrl}/${baseFolderPathForUrl}`;
                const folders: any[] = await sp.web
                  .getFolderByServerRelativePath(englishGalleryPath)
                  .folders.select(
                    "Name",
                    "ServerRelativeUrl",
                    "ListItemAllFields/ID",
                    "ListItemAllFields/EnglishName",
                    "ListItemAllFields/ArabicName",
                    "ListItemAllFields/Arabic_x0020_Name"
                  )
                  .expand("ListItemAllFields")();

                const targetFolder = folders.find(
                  (f: any) =>
                    f.ListItemAllFields?.ID == customId ||
                    f.ListItemAllFields?.ID == parseInt(customId, 10)
                );

                if (targetFolder) {
                  targetFolderPath =
                    targetFolder.ServerRelativeUrl || `${englishGalleryPath}/${targetFolder.Name}`;
                  // Ensure breadcrumb exposure still has the right folder item if we found it here.
                  if (targetFolder.ListItemAllFields) {
                    const fallbackFolderItemWithName = {
                      ...targetFolder.ListItemAllFields,
                      Name: targetFolder.Name,
                      FileRef: targetFolder.ServerRelativeUrl,
                    };
                    setFolderItem(fallbackFolderItemWithName);
                  }
                }
              } catch (browseErr) {
                console.warn(
                  "[GenericItemsDetails] Folder browsing fallback failed:",
                  browseErr
                );
              }
            }

            console.log(
              `[GenericItemsDetails] Target folder path: ${targetFolderPath}`
            );
          } catch (err: any) {
            console.warn(
              `[GenericItemsDetails] Error fetching folder from list ${effectiveListTitle}:`,
              err
            );

            // Fallback: try to find folder by browsing the folder structure using list name
            if (englishTitle) {
              const englishGalleryPath = `${englishSiteRelativeUrl}/${baseFolderPathForUrl}`;

              try {
                const folders: any[] = await sp.web
                  .getFolderByServerRelativePath(englishGalleryPath)
                  .folders.select(
                    "Name",
                    "ServerRelativeUrl",
                    "ListItemAllFields/ID",
                    "ListItemAllFields/EnglishName",
                    "ListItemAllFields/ArabicName",
                    "ListItemAllFields/Arabic_x0020_Name"
                  )
                  .expand("ListItemAllFields")();

                const targetFolder = folders.find(
                  (f: any) =>
                    f.ListItemAllFields?.ID == customId ||
                    f.ListItemAllFields?.ID == parseInt(customId, 10)
                );

                if (targetFolder) {
                  targetFolderPath =
                    targetFolder.ServerRelativeUrl ||
                    `${englishGalleryPath}/${targetFolder.Name}`;
                } else if (englishTitle) {
                  targetFolderPath = `${englishGalleryPath}/${englishTitle}`;
                }
              } catch (folderErr) {
                console.warn(
                  "Error fetching folders from folder structure:",
                  folderErr
                );
                if (englishTitle) {
                  targetFolderPath = `${englishGalleryPath}/${englishTitle}`;
                }
              }
            }
          }
        } else if (englishTitle && effectiveListTitle) {
          // Fallback to English_Title if no CustomID - use list name as base path
          targetFolderPath = `${englishSiteRelativeUrl}/${baseFolderPathForUrl}/${englishTitle}`;
        }

        if (!targetFolderPath) {
          throw new Error(
            "Could not determine folder path. Please provide CustomID or English_Title."
          );
        }

        // Normalize path - getFolderByServerRelativePath expects path relative to site root
        let relativePath = targetFolderPath;
        if (targetFolderPath.startsWith(englishSiteRelativeUrl)) {
          relativePath = targetFolderPath.substring(
            englishSiteRelativeUrl.length
          );
          relativePath = relativePath.startsWith("/")
            ? relativePath.substring(1)
            : relativePath;
        } else if (targetFolderPath.startsWith("/")) {
          // If it's a full server relative URL, extract the part after the site
          if (targetFolderPath.startsWith(englishSiteRelativeUrl)) {
            relativePath = targetFolderPath.substring(
              englishSiteRelativeUrl.length + 1
            );
          } else {
            relativePath = targetFolderPath.substring(1);
          }
        }

        console.log(
          `[GenericItemsDetails] Fetching files from folder: ${relativePath}`
        );

        // // Fetch all files from folder
        // let filesQuery = sp.web
        //   .getFolderByServerRelativePath(relativePath)
        //   .files.select(
        //     "Name",
        //     "ServerRelativeUrl",
        //     "FileLeafRef",
        //     "Title",
        //     "ImageCreateDate",
        //     "Description",
        //     "Keywords",
        //     "FileType",
        //     "ImageSize",
        //     "TimeCreated",
        //     "ItemOrder",
        //     "TimeLastModified"
        //   );

        // // ✅ Apply Order By if enabled
        // if (enableOrderBy && orderByField) {
        //   filesQuery = filesQuery.orderBy(
        //     orderByField,
        //     orderByDirection === "asc"
        //   );
        // }
        // 1. Fetch the files (Note the () at the end of the chain instead of .get())
        // const files: any[] = await filesQuery();


        // if (files && files.length > 0) {
        //   // Map files to items format
        //   const fileItems = files.map((file: any) => ({
        //     Name: file.Name,
        //     FileLeafRef: file.FileLeafRef || file.Name,
        //     ServerRelativeUrl: file.ServerRelativeUrl,
        //     Title: file.Title || file.Name,
        //     ImageCreateDate: file.ImageCreateDate,
        //     Description: file.Description,
        //     Keywords: file.Keywords,
        //     Order: file?.ItemOrder,
        //     FileType: file.FileType,
        //     ImageSize: file.ImageSize,
        //     PreviewOnForm: file.PreviewOnForm,
        //     CoverImage: file.ServerRelativeUrl, // Use ServerRelativeUrl as image source
        //     EnglishName: file.Title || file.Name,
        //     ArabicName: file.Title || file.Name,
        //     ColorFolder: file.ColorFolder,
        //     FlowUpdated: file.FlowUpdated,
        //     ContentType: file.ContentType, // ContentType is usually on the File level
        //   }));

        //   setItems(fileItems);
        //   setItem(null); // Clear single item
        //   console.log(
        //     `[GenericItemsDetails] Successfully fetched ${fileItems.length} files from folder`
        //   );
        // } else {
        //   // No files found - set empty items array instead of throwing error
        //   setItems([]);
        //   setItem(null);
        //   console.log(`[GenericItemsDetails] No files found in folder`);
        // }
        // 1. Fetch files with Expand to get custom metadata
        let files = await sp.web
          .getFolderByServerRelativePath(relativePath)
          .files
          .expand("ListItemAllFields")
          .select(
            "Name",
            "ServerRelativeUrl",
            "FileLeafRef",
            "TimeCreated",
            "TimeLastModified",
            // These custom fields MUST be selected via the expanded object
            "ListItemAllFields/Title",
            "ListItemAllFields/ImageCreateDate",
            "ListItemAllFields/Description",
            "ListItemAllFields/Keywords",
            "ListItemAllFields/FileType",
            "ListItemAllFields/ImageSize",
            "ListItemAllFields/ItemOrder",
            "ListItemAllFields/ColorFolder",
            "ListItemAllFields/FlowUpdated"
          )();

        // 2. Manual Client-Side Sorting
        // Note: We check 'ListItemAllFields' if the property isn't directly on the file
        if (enableOrderBy && orderByField && files.length > 0) {
          files = [...files].sort((a: any, b: any) => {
            // Check if the value is in the root or inside ListItemAllFields
            const valA = a[orderByField] ?? a.ListItemAllFields?.[orderByField] ?? "";
            const valB = b[orderByField] ?? b.ListItemAllFields?.[orderByField] ?? "";

            if (orderByDirection === "asc") {
              return valA > valB ? 1 : -1;
            } else {
              return valA < valB ? 1 : -1;
            }
          });
        }

        // Keep only images and videos 
        if (files.length > 0) {
          const mediaExtensions = [
            // images
            ".jpg", ".jpeg", ".png", ".gif", ".webp", ".svg", ".bmp", ".tiff", ".tif", ".avif", ".heic",
            // videos
            ".mp4", ".webm", ".ogg", ".mov", ".avi", ".mkv", ".m4v"
          ];
          files = files.filter((file: any) => {
            const name = String(file?.Name || file?.FileLeafRef || "").toLowerCase();
            return mediaExtensions.some((ext) => name.endsWith(ext));
          });
        }

        // 3. Mapping to fileItems
        if (files && files.length > 0) {
          const fileItems = files.map((file: any) => {
            // Create a shortcut to the metadata object
            const meta = file.ListItemAllFields || {};

            // Resolve names: Use metadata Title first, fallback to Name
            const displayName = meta.Title || file.Name;

            return {
              Name: file.Name,
              FileLeafRef: file.FileLeafRef || file.Name,
              ServerRelativeUrl: file.ServerRelativeUrl,
              Title: displayName,
              ImageCreateDate: meta.ImageCreateDate,
              Description: meta.Description,
              Keywords: meta.Keywords,
              Order: meta.ItemOrder,
              FileType: meta.FileType,
              ImageSize: meta.ImageSize,
              PreviewOnForm: file.PreviewOnForm,
              CoverImage: file.ServerRelativeUrl,
              EnglishName: displayName,
              ArabicName: displayName,
              ColorFolder: meta.ColorFolder,
              FlowUpdated: meta.FlowUpdated,
              ContentType: file.ContentType, // ContentType is usually on the File level
            };
          });

          setItems(fileItems);
          setItem(null);
          console.log(`[GenericItemsDetails] Successfully fetched ${fileItems.length} files from folder`);
        } else {
          setItems([]);
          setItem(null);
          console.log(`[GenericItemsDetails] No files found in folder`);

        }
      } else {
        // Original mode: fetch single list item
        const idInfo = getIdInfoFromUrl();
        if (idInfo.status === 'missing') {
          redirectToErrorPage(1);
          return;
        }
        if (idInfo.status === 'invalid') {
          redirectToErrorPage(2);
          return;
        }
        const id = idInfo.id as number;
        console.log(
          `[GenericItemsDetails] Fetching item with ID: ${id} from list: ${listTitle}`
        );

        const list = (sp as any).web.lists.getByTitle(listTitle);
        // Parse select fields - if "*" is present, we'll need to handle it specially when expanding lookups
        const originalSelectFields = listSelect
          ? listSelect
            .split(",")
            .map((f) => f.trim())
            .filter((f) => !!f)
          : ["Id", "*"];
        const hasWildcard = originalSelectFields.includes('*');
        const selectFields = [...originalSelectFields];
        let itm: AnyItem | null = null;

// ✅ AUTO-DETECTED ATTACHMENTS CONFIG: Variables to store auto-detected document library lookup
        const attachmentsLookupField = null as string | null;
        const documentLibraryName = null as string | null;
        // Track which lookup fields point to document libraries (for select field handling)
        const documentLibraryLookupFields = new Set<string>();

        try {
          // ✅ AUTO-DETECT LOOKUP FIELDS: Fetch lookup fields from the list with metadata
          let allLookupFields: string[] = [];
          let allListFields: string[] = []; // Store all field names for when * is removed
          let lookupFieldsData: any[] = [];

          try {
            // Get fields with lookup metadata - LookupListId might not always be available in select
            // So we'll try to get it, and if not available, use LookupList (which could be GUID or name)
            const fields = await list.fields
              .filter("Hidden eq false and ReadOnlyField eq false")
              .select("InternalName", "TypeAsString", "LookupList", "LookupListId", "EntityPropertyName")();

            // Store all field InternalNames for use when * is removed
            allListFields = fields.map((f: any) => f.InternalName);

            // Get all lookup fields
            lookupFieldsData = fields.filter((f: any) => {
              const type = f.TypeAsString?.toLowerCase() || '';
              return type.includes('lookup') || type === 'user' || type === 'usermulti';
            });

            allLookupFields = lookupFieldsData.map((f: any) => f.InternalName);

            console.log('[GenericItemsDetails] Lookup fields data:', lookupFieldsData.map((f: any) => ({
              InternalName: f.InternalName,
              TypeAsString: f.TypeAsString,
              LookupListId: f.LookupListId,
              LookupList: f.LookupList
            })));

            // ✅ AUTO-DETECT DOCUMENT LIBRARY LOOKUP: Find lookup field pointing to a document library
            // for (const field of lookupFieldsData) {
            //   // Try LookupListId first (GUID), then LookupList (could be GUID or name)
            //   let targetListId: string | null = null;

            //   if (field.LookupListId) {
            //     targetListId = field.LookupListId;
            //   } else if (field.LookupList) {
            //     // Check if LookupList is a GUID (format: xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)
            //     const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
            //     if (guidPattern.test(field.LookupList)) {
            //       // It's a GUID, use it directly
            //       targetListId = field.LookupList;
            //     } else {
            //       // It's a list name, try to get its ID
            //       try {
            //         const listInfo = await (sp as any).web.lists.getByTitle(field.LookupList)
            //           .select("Id")();
            //         targetListId = listInfo.Id;
            //       } catch (e: any) {
            //         console.warn(`[GenericItemsDetails] Could not get list ID for ${field.LookupList}:`, e.message);
            //       }
            //     }
            //   }

            //   if (targetListId) {
            //     try {
            //       // Check if the lookup target is a document library (BaseTemplate = 101)
            //       const targetList = await (sp as any).web.lists.getById(targetListId)
            //         .select("BaseTemplate", "Title")();

            //       if (targetList.BaseTemplate === 101) {
            //         documentLibraryLookupFields.add(field.InternalName);
            //         if (!attachmentsLookupField) {
            //           attachmentsLookupField = field.InternalName;
            //           documentLibraryName = targetList.Title;
            //         }
            //       }
            //     } catch (listCheckError: any) {
            //       // 🛡️ FIX: Silently catch 404 errors for lookup lists that don't exist on this subsite
            //       console.log(`[GenericItemsDetails] Lookup target list ${targetListId} for '${field.InternalName}' does not exist on this subsite. Skipping.`);
            //     }
            //   } else {
            //     console.warn(`[GenericItemsDetails] No LookupListId or LookupList found for ${field.InternalName}`);
            //   }
            // }

            console.log('[GenericItemsDetails] Auto-detected lookup fields:', allLookupFields);
            console.log('[GenericItemsDetails] Document library lookup fields:', Array.from(documentLibraryLookupFields));
          } catch (fieldsError: any) {
            console.warn('[GenericItemsDetails] Could not auto-detect lookup fields:', fieldsError.message);
          }

          // ✅ AUTO-EXPAND LOOKUP FIELDS: Combine manual expand, auto-detected lookups, and attachments field
          const expandFields = listExpand ? listExpand.split(',').map(f => f.trim()).filter(f => !!f) : [];

          // Add auto-detected lookup fields
          allLookupFields.forEach(lookupField => {
            if (!expandFields.includes(lookupField)) {
              expandFields.push(lookupField);
            }
          });

          // Add attachments lookup field if auto-detected
          if (attachmentsLookupField && !expandFields.includes(attachmentsLookupField)) {
            expandFields.push(attachmentsLookupField);
            console.log('[GenericItemsDetails] Adding auto-detected attachments lookup field to expand:', attachmentsLookupField);
          }

          // Build final select fields list (add lookup properties if needed)
          // SharePoint requires explicit lookup field properties in $select when using $expand
          // IMPORTANT: Document library lookups only support Id, not Title
          // IMPORTANT: When expanding lookups, we cannot use '*' - must use explicit fields
          const finalSelectFields = [...selectFields];
          addFilterFieldsToSelect(finalSelectFields, allListFields, filterConditions || "");
          if (expandFields.length > 0) {
            // Remove '*' if present - SharePoint doesn't allow * with $expand
            const starIndex = finalSelectFields.indexOf('*');
            if (starIndex !== -1) {
              finalSelectFields.splice(starIndex, 1);
              // When removing *, we need to ensure we have at least Id
              // Note: We can't get ALL fields when expanding, so we keep the explicitly listed ones
              // If only "*" was specified, we'll only get Id + lookup fields (limitation of $expand)
              if (!finalSelectFields.includes('Id')) {
                finalSelectFields.push('Id');
              }
              // When removing "*", add all list fields (since * means "all fields")
              // This ensures we get all fields that the template might need
              // Note: We exclude lookup fields that need expansion (they'll be added separately)
              if (hasWildcard) {
                // Add all fields from the list, excluding lookup fields that will be expanded
                // (lookup fields will be added as LookupField/Id separately)
                allListFields.forEach(field => {
                  // Skip if already in select
                  if (finalSelectFields.includes(field)) {
                    return;
                  }
                  // Skip lookup fields that are being expanded (they need special handling)
                  if (expandFields.includes(field)) {
                    return;
                  }
                  // Skip User fields - use their ID fields instead
                  if (field === 'Author' || field === 'Editor') {
                    return; // We'll add AuthorId/EditorId separately if needed
                  }
                  // Add the field
                  finalSelectFields.push(field);
                });
                console.log('[GenericItemsDetails] Added all list fields after removing *:', {
                  totalFields: allListFields.length,
                  addedFields: finalSelectFields.length - (selectFields.length - 1) // -1 because we removed *
                });
              }
            }

            // Auto-project any lookup sub-properties referenced in the template (e.g. {{Category.ArabicTitle}} -> Category/ArabicTitle)
            const templateSubFieldTokens = new Set<string>();
            if (detailsTemplate) {
              const tokenRegex = /\{\{\s*([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)(?:\|[^}]*)?\s*\}\}/g;
              let match: RegExpExecArray | null;
              while ((match = tokenRegex.exec(detailsTemplate)) !== null) {
                templateSubFieldTokens.add(`${match[1]}/${match[2]}`);
              }
            }

            for (const lookupField of expandFields) {
              // Always add lookup field Id (required by SharePoint)
              const lookupIdField = `${lookupField}/Id`;
              if (!finalSelectFields.includes(lookupIdField)) {
                finalSelectFields.push(lookupIdField);
              }

              // Only add Title for non-document-library lookups
              // Document library lookups don't support Title projection
              // Also skip Title if field name suggests it's an attachment/document field (safety fallback)
              const isLikelyDocumentLibrary = documentLibraryLookupFields.has(lookupField) ||
                lookupField.toLowerCase().includes('attachment') ||
                lookupField.toLowerCase().includes('document') ||
                lookupField.toLowerCase().includes('file');

              if (!isLikelyDocumentLibrary) {
                const lookupTitleField = `${lookupField}/Title`;
                if (!finalSelectFields.includes(lookupTitleField)) {
                  finalSelectFields.push(lookupTitleField);
                }


              } else {
                console.log(`[GenericItemsDetails] Skipping Title for ${lookupField} (document library or attachment field)`);
              }
            }

            // Also project any other template-referenced lookup fields directly into the expand query
            templateSubFieldTokens.forEach((token) => {
              const [parent] = token.split('/');
              if (expandFields.includes(parent) && !finalSelectFields.includes(token)) {
                finalSelectFields.push(token);
              }
            });
          }

          // Use getById - CustomID parameter value IS the SharePoint Id
          let q = list.items.getById(id).select(...finalSelectFields);

          if (expandFields.length > 0) {
            q = q.expand(expandFields.join(','));
            console.log('[GenericItemsDetails] Expanding lookup fields:', expandFields);
            console.log('[GenericItemsDetails] Select fields:', finalSelectFields);
          }

          itm = await q();

          // Lookup values ({{JobTitle.Title}}, {{Category.Title}}, ...) are read straight from the
          // already-expanded item. No extra API calls are made here.
          // Only guard against SharePoint returning field metadata instead of an expanded value.
          try {
            const jobTitleRaw = (itm as any)?.JobTitle;
            if (jobTitleRaw && typeof jobTitleRaw === 'object') {
              const odataType = String(jobTitleRaw['odata.type'] || '').toLowerCase();
              const isFieldMetadata =
                odataType.includes('sp.fieldlookup') ||
                String(jobTitleRaw.TypeAsString || '').toLowerCase() === 'lookup' ||
                (!!jobTitleRaw.InternalName && !!(jobTitleRaw['odata.id'] || jobTitleRaw['odata.editLink']));
              if (isFieldMetadata) (itm as any).JobTitle = null;
            }
          } catch {
            // ignore
          }

          applyVacanciesArabicFallbackInPlace(itm);

          console.log(
            `[GenericItemsDetails] Successfully fetched item with getById. Item ID: ${itm?.Id || itm?.id || "unknown"
            }`
          );
        } catch (firstError: any) {
          console.warn(
            `[GenericItemsDetails] getById failed, trying filter approach:`,
            firstError?.message
          );

          try {
            // Fallback: use filter with Id field (CustomID param value = SharePoint Id)

            // ✅ AUTO-DETECT LOOKUP FIELDS: Fetch lookup fields from the list with metadata (fallback)
            // Note: attachmentsLookupField and documentLibraryName are already declared above
            // Re-initialize documentLibraryLookupFields for fallback
            const documentLibraryLookupFieldsFallback = new Set<string>();
            let allLookupFields: string[] = [];
            let allListFieldsFallback: string[] = []; // Store all field names for when * is removed

            try {
              const fields = await list.fields
                .filter("Hidden eq false and ReadOnlyField eq false")
                .select("InternalName", "TypeAsString", "LookupList", "LookupListId", "EntityPropertyName")();

              // Store all field InternalNames for use when * is removed
              allListFieldsFallback = fields.map((f: any) => f.InternalName);

              // Get all lookup fields
              const lookupFieldsData = fields.filter((f: any) => {
                const type = f.TypeAsString?.toLowerCase() || '';
                return type.includes('lookup') || type === 'user' || type === 'usermulti';
              });

              allLookupFields = lookupFieldsData.map((f: any) => f.InternalName);

              // ✅ AUTO-DETECT DOCUMENT LIBRARY LOOKUP: Find lookup field pointing to a document library
              // for (const field of lookupFieldsData) {
              //   // Try LookupListId first (GUID), then LookupList (could be GUID or name)
              //   let targetListId: string | null = null;

              //   if (field.LookupListId) {
              //     targetListId = field.LookupListId;
              //   } else if (field.LookupList) {
              //     // Check if LookupList is a GUID (format: xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx)
              //     const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
              //     if (guidPattern.test(field.LookupList)) {
              //       // It's a GUID, use it directly
              //       targetListId = field.LookupList;
              //     } else {
              //       // It's a list name, try to get its ID
              //       try {
              //         const listInfo = await (sp as any).web.lists.getByTitle(field.LookupList)
              //           .select("Id")();
              //         targetListId = listInfo.Id;
              //       } catch (e: any) {
              //         console.warn(`[GenericItemsDetails] Could not get list ID for ${field.LookupList} (fallback):`, e.message);
              //       }
              //     }
              //   }

              //   if (targetListId) {
              //     try {
              //       const targetList = await (sp as any).web.lists.getById(targetListId)
              //         .select("BaseTemplate", "Title")();

              //       if (targetList.BaseTemplate === 101) {
              //         documentLibraryLookupFieldsFallback.add(field.InternalName);
              //         if (!attachmentsLookupField) {
              //           attachmentsLookupField = field.InternalName;
              //           documentLibraryName = targetList.Title;
              //         }
              //       }
              //     } catch (listCheckError: any) {
              //       // 🛡️ FIX: Silently catch 404 errors in the fallback block too
              //       console.log(`[GenericItemsDetails] Lookup target list ${targetListId} for '${field.InternalName}' does not exist on this subsite (fallback). Skipping.`);
              //     }
              //   } else {
              //     console.warn(`[GenericItemsDetails] No LookupListId or LookupList found for ${field.InternalName} (fallback)`);
              //   }
              // }

              console.log('[GenericItemsDetails] Auto-detected lookup fields (fallback):', allLookupFields);
              console.log('[GenericItemsDetails] Document library lookup fields (fallback):', Array.from(documentLibraryLookupFieldsFallback));
            } catch (fieldsError: any) {
              console.warn('[GenericItemsDetails] Could not auto-detect lookup fields (fallback):', fieldsError.message);
            }

            // ✅ AUTO-EXPAND LOOKUP FIELDS: Combine manual expand, auto-detected lookups, and attachments field
            const expandFields = listExpand ? listExpand.split(',').map(f => f.trim()).filter(f => !!f) : [];

            // Add auto-detected lookup fields
            allLookupFields.forEach(lookupField => {
              if (!expandFields.includes(lookupField)) {
                expandFields.push(lookupField);
              }
            });

            // Add attachments lookup field if auto-detected
            if (attachmentsLookupField && !expandFields.includes(attachmentsLookupField)) {
              expandFields.push(attachmentsLookupField);
            }

            // Build final select fields list (add lookup properties if needed)
            // SharePoint requires explicit lookup field properties in $select when using $expand
            // IMPORTANT: Document library lookups only support Id, not Title
            // IMPORTANT: When expanding lookups, we cannot use '*' - must use explicit fields
            const finalSelectFields = [...selectFields];
            addFilterFieldsToSelect(finalSelectFields, allListFieldsFallback, filterConditions || "");
            if (expandFields.length > 0) {
              // Remove '*' if present - SharePoint doesn't allow * with $expand
              const starIndex = finalSelectFields.indexOf('*');
              if (starIndex !== -1) {
                finalSelectFields.splice(starIndex, 1);
                // When removing *, we need to ensure we have at least Id
                // Note: We can't get ALL fields when expanding, so we keep the explicitly listed ones
                // If only "*" was specified, we'll only get Id + lookup fields (limitation of $expand)
                if (!finalSelectFields.includes('Id')) {
                  finalSelectFields.push('Id');
                }
                // When removing "*", add all list fields (since * means "all fields")
                // This ensures we get all fields that the template might need
                // Note: We exclude lookup fields that need expansion (they'll be added separately)
                if (hasWildcard) {
                  // Add all fields from the list, excluding lookup fields that will be expanded
                  // (lookup fields will be added as LookupField/Id separately)
                  allListFieldsFallback.forEach(field => {
                    // Skip if already in select
                    if (finalSelectFields.includes(field)) {
                      return;
                    }
                    // Skip lookup fields that are being expanded (they need special handling)
                    if (expandFields.includes(field)) {
                      return;
                    }
                    // Skip User fields - use their ID fields instead
                    if (field === 'Author' || field === 'Editor') {
                      return; // We'll add AuthorId/EditorId separately if needed
                    }
                    // Add the field
                    finalSelectFields.push(field);
                  });
                  console.log('[GenericItemsDetails] Added all list fields after removing * (fallback):', {
                    totalFields: allListFieldsFallback.length,
                    addedFields: finalSelectFields.length - (selectFields.length - 1) // -1 because we removed *
                  });
                }
              }

              const templateSubFieldTokensFallback = new Set<string>();
              if (detailsTemplate) {
                const tokenRegex = /\{\{\s*([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)(?:\|[^}]*)?\s*\}\}/g;
                let match: RegExpExecArray | null;
                while ((match = tokenRegex.exec(detailsTemplate)) !== null) {
                  templateSubFieldTokensFallback.add(`${match[1]}/${match[2]}`);
                }
              }

              expandFields.forEach(lookupField => {
                // Always add lookup field Id (required by SharePoint)
                const lookupIdField = `${lookupField}/Id`;
                if (!finalSelectFields.includes(lookupIdField)) {
                  finalSelectFields.push(lookupIdField);
                }

                // Only add Title for non-document-library lookups
                // Document library lookups don't support Title projection
                // Also skip Title if field name suggests it's an attachment/document field (safety fallback)
                const isLikelyDocumentLibrary = documentLibraryLookupFieldsFallback.has(lookupField) ||
                  lookupField.toLowerCase().includes('attachment') ||
                  lookupField.toLowerCase().includes('document') ||
                  lookupField.toLowerCase().includes('file');

                if (!isLikelyDocumentLibrary) {
                  const lookupTitleField = `${lookupField}/Title`;
                  if (!finalSelectFields.includes(lookupTitleField)) {
                    finalSelectFields.push(lookupTitleField);
                  }


                } else {
                  console.log(`[GenericItemsDetails] Skipping Title for ${lookupField} (document library or attachment field - fallback)`);
                }
              });

              templateSubFieldTokensFallback.forEach((token) => {
                const [parent] = token.split('/');
                if (expandFields.includes(parent) && !finalSelectFields.includes(token)) {
                  finalSelectFields.push(token);
                }
              });
            }

            let q = list.items.select(...finalSelectFields);

            if (expandFields.length > 0) {
              q = q.expand(expandFields.join(','));
              console.log('[GenericItemsDetails] Expanding lookup fields (fallback):', expandFields);
              console.log('[GenericItemsDetails] Select fields (fallback):', finalSelectFields);
            }

            const res = await q.filter(`Id eq ${id}`).top(1)();
            itm = res?.[0] || null;
            console.log(
              `[GenericItemsDetails] Successfully fetched item using Id filter. Result count: ${res?.length || 0
              }, Item ID: ${itm?.Id || itm?.id || "unknown"}`
            );
          } catch (secondError: any) {
            console.error(
              `[GenericItemsDetails] Both fetch methods failed:`,
              secondError?.message
            );
            throw secondError;
          }
        }

        if (!itm) {
          redirectToErrorPage(3);
          return;
        }

        if (
          filterConditions &&
          !matchesFilterConditions(itm, filterConditions, filterOperator || "AND")
        ) {
          redirectToErrorPage(3);
          return;
        }

        // ✅ NORMALIZE ATTACHMENTS: Convert lookup field to Attachments array (using auto-detected values)
        if (attachmentsLookupField && documentLibraryName) {
          console.log('[GenericItemsDetails] Normalizing attachments from lookup field', {
            lookupFieldName: attachmentsLookupField,
            documentLibraryName: documentLibraryName,
            itemId: itm.Id || itm.id
          });

          try {
            const attachmentsFieldName = attachmentsLookupField;
            const web = await (sp as any).web.select('Url')();
            const webUrl = web.Url;
            const webUrlObj = new URL(webUrl);
            const baseUrl = webUrlObj.origin;

            // Try multiple possible field name variations
            const possibleFieldNames = [
              attachmentsFieldName,
              `${attachmentsFieldName}Id`,
              attachmentsFieldName.replace(/\s/g, ''),
              attachmentsFieldName.replace(/\s/g, '_')
            ];

            let foundAttachments = null;
            for (const fieldName of possibleFieldNames) {
              if (itm[fieldName]) {
                foundAttachments = itm[fieldName];
                console.log(`[GenericItemsDetails] Found attachments using field name: ${fieldName}`);
                break;
              }
            }

            if (foundAttachments) {
              const attachments = Array.isArray(foundAttachments)
                ? foundAttachments
                : [foundAttachments];

              console.log(`[GenericItemsDetails] Item has ${attachments.length} attachment(s) in lookup field`);

              // Collect attachment IDs
              const attachmentIds: number[] = [];
              attachments.forEach((att: any) => {
                if (att && att.Id) {
                  attachmentIds.push(att.Id);
                }
              });

              // Fetch file details from document library
              const attachmentFileMap = new Map<number, { Name: string; ServerRelativeUrl: string; Length: number }>();
              if (attachmentIds.length > 0) {
                const uniqueIds = Array.from(new Set(attachmentIds));
                const batchSize = 50;

                for (let i = 0; i < uniqueIds.length; i += batchSize) {
                  const batch = uniqueIds.slice(i, i + batchSize);
                  const filterConditions = batch.map(id => `Id eq ${id}`).join(' or ');

                  try {
                    const attachmentItems = await (sp as any).web.lists
                      .getByTitle(documentLibraryName)
                      .items
                      .filter(filterConditions)
                      .select('Id', 'File/Name', 'File/ServerRelativeUrl', 'File/Length')
                      .expand('File')();

                    attachmentItems.forEach((attItem: any) => {
                      if (attItem.File) {
                        attachmentFileMap.set(attItem.Id, {
                          Name: attItem.File.Name,
                          ServerRelativeUrl: attItem.File.ServerRelativeUrl,
                          Length: attItem.File.Length || 0
                        });
                      }
                    });
                  } catch (batchError: any) {
                    console.warn('[GenericItemsDetails] Error fetching batch of attachments:', batchError);
                  }
                }

                console.log('[GenericItemsDetails] Retrieved file details for', attachmentFileMap.size, 'out of', uniqueIds.length, 'attachments');
              }

              // Map attachments with file details
              itm.Attachments = attachments
                .filter((att: any) => att.Id)
                .map((att: any) => {
                  const fileInfo = attachmentFileMap.get(att.Id);
                  const serverRelativeUrl = fileInfo?.ServerRelativeUrl || '';
                  const absoluteUrl = serverRelativeUrl ? `${baseUrl}${serverRelativeUrl}` : '';
                  const downloadUrl = absoluteUrl
                    ? `${absoluteUrl}${absoluteUrl.includes('?') ? '&' : '?'}download=1`
                    : '';
                  return {
                    id: att.Id,
                    name: fileInfo?.Name || att.Title || 'Unknown',
                    url: absoluteUrl,
                    serverRelativeUrl,
                    downloadUrl,
                    size: fileInfo?.Length || 0,
                    sizeFormatted: formatFileSize(fileInfo?.Length || 0)
                  };
                })
                .filter((a: any) => !!a.serverRelativeUrl);

              itm.AttachmentsCount = itm.Attachments.length;

              if (itm.AttachmentsCount > 0) {
                console.log(`[GenericItemsDetails] Item has ${itm.AttachmentsCount} attachment(s)`, {
                  attachmentNames: itm.Attachments.map((a: any) => a.name)
                });
              }
            } else {
              itm.Attachments = [];
              itm.AttachmentsCount = 0;
              console.log(`[GenericItemsDetails] Item has no attachments in lookup field (tried: ${possibleFieldNames.join(', ')})`);
            }
          } catch (normalizeError: any) {
            console.error('[GenericItemsDetails] Error normalizing attachments:', normalizeError);
            // Don't fail the entire fetch - just set empty attachments
            itm.Attachments = [];
            itm.AttachmentsCount = 0;
          }
        } else {
          // No attachments configuration - set empty arrays
          itm.Attachments = [];
          itm.AttachmentsCount = 0;
        }

        try {
          const currentList = String(listTitle || '').trim().toLowerCase();
          const jobId = Number(itm?.Id || itm?.ID || itm?.id);
          if (currentList === 'vacancies' && Number.isFinite(jobId) && jobId > 0) {
            // Resolve IsActive field internal name (may be 'IsActive' or 'isActive')
            let activeFieldInternal = 'IsActive';
            try {
              const fi: any = await (sp as any).web.lists.getByTitle('Employee Job')
                .fields.getByInternalNameOrTitle('IsActive').select('InternalName')();
              if (fi?.InternalName) activeFieldInternal = String(fi.InternalName);
            } catch {
              try {
                const fi2: any = await (sp as any).web.lists.getByTitle('Employee Job')
                  .fields.getByInternalNameOrTitle('isActive').select('InternalName')();
                if (fi2?.InternalName) activeFieldInternal = String(fi2.InternalName);
              } catch { /* fallback to 'IsActive' */ }
            }

            // Try server-side filter (IsActive=true AND Status ne 'Draft')
            let rows: any[] = [];
            const baseQuery = (sp as any).web.lists
              .getByTitle('Employee Job')
              .items
              .select('Id')
              .top(5000);
            try {
              rows = await baseQuery
                .filter(`JobIDId eq ${jobId} and (${activeFieldInternal} eq 1 or ${activeFieldInternal} eq true) and Status ne 'Draft'`)();
            } catch {
              // SharePoint may reject the boolean syntax; fall back to filter without IsActive
              try {
                rows = await baseQuery
                  .filter(`JobIDId eq ${jobId} and Status ne 'Draft'`)();
              } catch {
                // Last resort: no filter, count all
                rows = await baseQuery.filter(`JobIDId eq ${jobId}`)();
              }
            }

            const count = Array.isArray(rows) ? rows.length : 0;
            (itm as any).Applicants = count;
            (itm as any).ApplicantsCount = count;
          }
        } catch {
          (itm as any).Applicants = (itm as any).Applicants ?? 0;
          (itm as any).ApplicantsCount = (itm as any).ApplicantsCount ?? (itm as any).Applicants ?? 0;
        }

        setItem(itm);
        setItems([]);
        setFolderItem(null);

      }
    } catch (e: any) {
      console.error(`[GenericItemsDetails] All fetch attempts failed:`, e);

      const msg = String(e?.message || e || '');
      if (/Item not found\.?/i.test(msg) || /does not exist/i.test(msg)) {
        redirectToErrorPage(3);
        return;
      }

      await submitError(e);
      setError(e?.message || String(e));
      setItem(null);
      setItems([]);
      setFolderItem(null);
    } finally {
      setLoading(false);
      fetchingRef.current = false;
    }
  }, [
    sp,
    listTitle,
    listSelect,
    listExpand,
    filterConditions,
    filterOperator,
    getIdFromUrl,
    getIdInfoFromUrl,
    fetchFolderFiles,
    idParamName,
    submitError,
    redirectToErrorPage,
    formatFileSize,
    enableOrderBy,
    orderByField,
    orderByDirection
  ]);

  const getErrorIdFromUrl = React.useCallback((): number | null => {
    const paramName = (errorIdParamName || 'ErrorID').trim() || 'ErrorID';

    const parse = (raw: string | null): number | null => {
      if (raw == null || String(raw).trim() === '') return null;
      const n = Number(raw);
      if (Number.isFinite(n) && n > 0) return n;
      return null;
    };

    try {
      const u = new URL(window.location.href);
      const fromSearch = parse(u.searchParams.get(paramName));
      if (fromSearch != null) return fromSearch;

      const rawHash = u.hash?.replace(/^#/, "");
      if (rawHash) {
        const q = rawHash.includes("?") ? rawHash.split("?")[1] : rawHash;
        const sp = new URLSearchParams(q);
        const fromHash = parse(sp.get(paramName));
        if (fromHash != null) return fromHash;
      }
    } catch {
      return null;
    }

    return null;
  }, [errorIdParamName]);

  const getErrorMessages = React.useCallback(
    (id: number | null): { en: string; ar: string } => {
      if (id === 1) {
        return {
          en: 'Missing required ID in the URL.',
          ar: 'معرّف مطلوب غير موجود في الرابط.',
        };
      }
      if (id === 2) {
        return {
          en: 'Invalid ID in the URL.',
          ar: 'المعرّف في الرابط غير صالح.',
        };
      }
      if (id === 3) {
        return {
          en: 'The requested item was not found.',
          ar: 'لم يتم العثور على العنصر المطلوب.',
        };
      }
      return {
        en: 'Unknown error.',
        ar: 'خطأ غير معروف.',
      };
    },
    []
  );

  const renderErrorCard = (id: number | null): JSX.Element => {
    const messages = getErrorMessages(id);
    return (
      <div
        className="no-quick-links-found"
        role="status"
        style={{ height: "100%" }}
      >
        <div className="no-item-container">
          <img
            src="../../Assets/DubaiHealth/images/Information.svg"
            alt=""
            className="not-item-icon"
          />
          <div
            className="agenda-title hide-ar"
            style={{ fontSize: "2rem", fontWeight: 700 }}
          >
            {id === 3 ? "Item Not Found" : messages.en}
          </div>
          <div
            className="agenda-title hide-en"
            style={{ fontSize: "2rem", fontWeight: 700 }}
          >
            {messages.ar}
          </div>
        </div>
      </div>
    );
  };

  const isErrorPageMode = !!enableErrorPageMode;

  React.useEffect(() => {
    if (isErrorPageMode) {
      setLoading(false);
      setError(null);
      setItem(null);
      setItems([]);
      setFolderItem(null);
      return;
    }
    void fetchDetails();
  }, [fetchDetails, isErrorPageMode]);

  React.useEffect(() => {
    try {
      const h: any = (window as any).onbeforeunload;
      if (typeof h === 'function') {
        const s = String(h.toString ? h.toString() : h);
        if (s.includes('_handleBeforeUnload')) {
          (window as any).onbeforeunload = null;
        }
      }
    } catch {
      // ignore
    }
  }, []);

  // Expose item title to breadcrumb extension
  React.useEffect(() => {
    lastBreadcrumbTitleRef.current = null;
    delete (window as any).__genericItemsDetailsTitle;
    delete (window as any).__genericItemsDetailsItem;
    delete (window as any).__genericItemsDetailsLanguage;
    delete (window as any).__breadcrumbItemTitle;

    if (item) {
      // Get the title from the current language only — no cross-language fallbacks.
      const itemTitle = isArabic
        ? item.Arabic_Title || item.ArabicTitle || item.Arabic_Name || item.ArabicName || ""
        : item.English_Title || item.EnglishTitle || item.EnglishName || item.Name || item.Title || "";

      // Expose title string and item object, but signal to BreadCrumb: use language-only, NO fallbacks
      (window as any).__genericItemsDetailsTitle = itemTitle;
      (window as any).__genericItemsDetailsItem = item;
      (window as any).__genericItemsDetailsLanguage = isArabic ? "Arabic" : "English";

      // Only dispatch event if the title actually changed
      if (itemTitle === lastBreadcrumbTitleRef.current) {
        return;
      }
      lastBreadcrumbTitleRef.current = itemTitle;

      // Dispatch custom event for breadcrumb
      const event = new CustomEvent("genericItemsDetailsLoaded", {
        detail: { title: itemTitle, item: item },
      });
      window.dispatchEvent(event);

      console.log(
        "GenericItemsDetails: Exposed item title to breadcrumb:",
        itemTitle,
        "Language:",
        isArabic ? "Arabic" : "English"
      );
    } else if (fetchFolderFiles && folderItem) {
      // For folder files mode, use folder item's name
      // Use the current language only.
      let folderTitle = "";

      if (isArabic) {
        folderTitle =
          folderItem.ArabicName ||
          folderItem.Arabic_Name ||
          folderItem.ArabicTitle ||
          folderItem.Arabic_Title ||
          "";
      } else {
        folderTitle =
          folderItem.EnglishName ||
          folderItem.English_Title ||
          folderItem.EnglishTitle ||
          "";
      }

      // Expose title string and item object with language flag (NO cross-language fallbacks in BreadCrumb)
      (window as any).__genericItemsDetailsTitle = folderTitle;
      (window as any).__genericItemsDetailsItem = folderItem;
      (window as any).__genericItemsDetailsLanguage = isArabic ? "Arabic" : "English";

      if (folderTitle !== lastBreadcrumbTitleRef.current) {
        lastBreadcrumbTitleRef.current = folderTitle;
        const event = new CustomEvent("genericItemsDetailsLoaded", {
          detail: { title: folderTitle, item: folderItem },
        });
        window.dispatchEvent(event);
      }

      console.log(
        "GenericItemsDetails: Exposed folder title to breadcrumb:",
        folderTitle,
        "Language:",
        isArabic ? "Arabic" : "English"
      );
    } else if (fetchFolderFiles && items.length > 0) {
      // Fallback: use first item or folder name
      const params = new URLSearchParams(window.location.search);
      const englishTitle = params.get("English_Title");
      const itemTitle = englishTitle || items[0]?.EnglishName || "";

      // Expose ONLY title to prevent BreadCrumb fallback logic
      (window as any).__genericItemsDetailsTitle = itemTitle;
      (window as any).__genericItemsDetailsItem = items[0];
      (window as any).__genericItemsDetailsLanguage = "English"; // Fallback always uses English

      if (itemTitle !== lastBreadcrumbTitleRef.current) {
        lastBreadcrumbTitleRef.current = itemTitle;
        const event = new CustomEvent("genericItemsDetailsLoaded", {
          detail: { title: itemTitle, item: items[0] },
        });
        window.dispatchEvent(event);
      }

      console.log(
        "GenericItemsDetails: Exposed folder title to breadcrumb:",
        itemTitle,
        "Language: English"
      );
    } else {
      // Clear when no item
      lastBreadcrumbTitleRef.current = null;
      delete (window as any).__genericItemsDetailsTitle;
      delete (window as any).__genericItemsDetailsItem;
      delete (window as any).__genericItemsDetailsLanguage;
    }
  }, [item, items, folderItem, isArabic, fetchFolderFiles]);

  // Inject custom CSS
  React.useEffect(() => {
    if (!customCss) return;

    const styleId = `gid-custom-styles-${context.instanceId}`;
    let existingStyle = document.getElementById(styleId);

    if (existingStyle) {
      existingStyle.textContent = customCss;
    } else {
      const style = document.createElement("style");
      style.id = styleId;
      style.textContent = customCss;
      document.head.appendChild(style);
    }

    return () => {
      const styleElement = document.getElementById(styleId);
      if (styleElement) {
        styleElement.remove();
      }
    };
  }, [customCss, context.instanceId]);

  // Built-in gallery download styles for folder files mode
  React.useEffect(() => {
    if (!fetchFolderFiles || !enableImageDownload) return;

    const styleId = `gid-gallery-download-styles-${context.instanceId}`;
    const css = `
.gid-gallery-select-all-row,
.gid-gallery-toolbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin: 0 0 16px;
  flex-wrap: wrap;
}

.gid-gallery-toolbar {
  padding: 8px 0;
}

.gid-gallery-multi-download-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  padding: 8px 16px;
  border: 1px solid #0d6a6b;
  background: #0d6a6b;
  color: #fff;
  border-radius: 999px;
  cursor: pointer;
  font-weight: 600;
}

.gid-gallery-multi-download-btn:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

.gid-gallery-checkbox {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  color: #1f2937;
  font-size: 14px;
  cursor: pointer;
}

.gid-gallery-select-wrap {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 32px;
  min-height: 32px;
  border: 1px solid #d1d5db;
  border-radius: 8px;
  background: #fff;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06);
}

.gid-gallery-select-checkbox {
  width: 18px;
  height: 18px;
  margin: 0;
  accent-color: #0d6a6b;
  cursor: pointer;
}

.gid-gallery-download-item {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  justify-content: center;
}

.gid-gallery-headline {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 14px;
  font-weight: 600;
  color: #1f2937;
}

.gid-gallery-file-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin-top: 8px;
}

.gid-gallery-caption {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
}

.gid-gallery-file-name,
.gid-gallery-caption-text {
  display: block;
  flex: 1 1 auto;
  color: #1f2937;
  font-size: 14px;
  line-height: 1.35;
  font-weight: 600;
  word-break: break-word;
}

.gid-gallery-download-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 34px;
  height: 34px;
  flex: 0 0 auto;
  padding: 0;
  border: 1px solid #0d6a6b;
  border-radius: 999px;
  color: #0d6a6b;
  background: #ffffff;
  text-decoration: none;
  cursor: pointer;
  transition: background-color 0.2s ease, color 0.2s ease;
}

.gid-gallery-download-btn:hover,
.gid-gallery-download-btn:focus {
  background: #0d6a6b;
  color: #ffffff;
  text-decoration: none;
}

.gid-gallery-download-icon {
  display: inline-flex;
  align-items: center;
  justify-content: center;
}

.gid-gallery-download-icon-svg {
  width: 16px;
  height: 16px;
  display: block;
  fill: currentColor;
}

@media (max-width: 767px) {
  .gid-gallery-caption {
    gap: 8px;
  }
}
`.trim();

    let existingStyle = document.getElementById(styleId);
    if (existingStyle) {
      existingStyle.textContent = css;
    } else {
      const style = document.createElement('style');
      style.id = styleId;
      style.textContent = css;
      document.head.appendChild(style);
    }

    return () => {
      const styleElement = document.getElementById(styleId);
      if (styleElement) {
        styleElement.remove();
      }
    };
  }, [fetchFolderFiles, enableImageDownload, context.instanceId]);

  React.useEffect(() => {
    if (!fetchFolderFiles || !items.length) {
      setSelectedDownloadIndexes([]);
    }
  }, [fetchFolderFiles, items.length]);

  // Convert existing gallery captions into single-line caption + icon download action
  React.useEffect(() => {
    if (!fetchFolderFiles || !enableImageDownload || items.length === 0) return;

    const timeoutId = window.setTimeout(() => {
      const container = document.querySelector('.gid-details-wrap');
      if (!container) return;

      const buttons: HTMLButtonElement[] = [];
      const galleryMedia = Array.from(
        container.querySelectorAll('img[data-lightbox-index], video[data-lightbox-index]')
      ) as HTMLElement[];

      const buildIconMarkup = (): string => `
        <span class="gid-gallery-download-icon" aria-hidden="true">
          <svg class="gid-gallery-download-icon-svg" viewBox="0 0 20 20" focusable="false" aria-hidden="true">
            <path d="M10 2a1 1 0 0 1 1 1v7.59l2.3-2.29a1 1 0 1 1 1.4 1.41l-4 4a1 1 0 0 1-1.4 0l-4-4a1 1 0 1 1 1.4-1.41L9 10.59V3a1 1 0 0 1 1-1Zm-6 13a1 1 0 0 1 1 1v1h10v-1a1 1 0 1 1 2 0v2a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1Z"></path>
          </svg>
        </span>
      `.trim();

      galleryMedia.forEach((mediaElement) => {
        const sourceIndex = Number(mediaElement.getAttribute('data-lightbox-index'));
        if (!Number.isFinite(sourceIndex) || sourceIndex < 0 || sourceIndex >= items.length) {
          return;
        }

        const fileItem = items[sourceIndex];
        const fileName = String(
          fileItem?.Title ||
          fileItem?.EnglishName ||
          fileItem?.Name ||
          fileItem?.FileLeafRef ||
          (isArabic ? 'ملف' : 'File')
        ).trim();

        const downloadSource = String(
          fileItem?.FileDownloadUrl ||
          fileItem?.DownloadUrl ||
          fileItem?.ServerRelativeUrl ||
          fileItem?.CoverImage ||
          ''
        ).trim();
        const absoluteDownloadUrl = toAbsoluteUrl(downloadSource);
        if (!absoluteDownloadUrl) {
          return;
        }

        const mediaWrapper = mediaElement.parentElement;
        const cardContainer = mediaWrapper?.parentElement || mediaWrapper;
        let captionElement: HTMLElement | null = null;

        if (cardContainer) {
          const directChildren = Array.from(cardContainer.children) as HTMLElement[];
          captionElement = directChildren.find((child) => {
            if (child === mediaWrapper) return false;
            if (child.querySelector('img, video')) return false;
            return /^(P|FIGCAPTION|DIV|SPAN)$/i.test(child.tagName);
          }) || null;
        }

        if (!captionElement && mediaWrapper?.nextElementSibling instanceof HTMLElement) {
          captionElement = mediaWrapper.nextElementSibling;
        }

        if (!captionElement && cardContainer instanceof HTMLElement) {
          captionElement = document.createElement('div');
          cardContainer.appendChild(captionElement);
        }

        if (!captionElement) {
          return;
        }

        captionElement.classList.add('gid-gallery-caption');

        let captionTextElement = captionElement.querySelector('.gid-gallery-caption-text') as HTMLElement | null;
        const existingCaptionText = String(captionElement.textContent || '').trim();

        if (!captionTextElement) {
          captionElement.textContent = '';
          captionTextElement = document.createElement('span');
          captionTextElement.className = 'gid-gallery-caption-text';
          captionElement.appendChild(captionTextElement);
        }

        captionTextElement.textContent = existingCaptionText || fileName;

        const existingSelectionWraps = captionElement.querySelectorAll('.gid-gallery-select-wrap');
        existingSelectionWraps.forEach((wrap) => wrap.remove());

        if (enableMultiImageDownload) {
          const checkboxWrap = document.createElement('label');
          checkboxWrap.className = 'gid-gallery-select-wrap';
          checkboxWrap.style.marginRight = '8px';

          const checkboxElement = document.createElement('input');
          checkboxElement.type = 'checkbox';
          checkboxElement.className = 'gid-gallery-select-checkbox';
          checkboxElement.checked = selectedDownloadIndexes.includes(sourceIndex);
          checkboxElement.setAttribute('aria-label', isArabic ? `تحديد ${fileName}` : `Select ${fileName}`);
          checkboxElement.title = isArabic ? `تحديد ${fileName}` : `Select ${fileName}`;
          checkboxElement.onclick = (event: MouseEvent) => {
            event.preventDefault();
            event.stopPropagation();
            toggleSelectedIndex(sourceIndex);
          };

          checkboxWrap.appendChild(checkboxElement);

          const spanTitleOfItem= captionElement.querySelector('.gid-gallery-caption-text') as HTMLElement | null;
          if (spanTitleOfItem) {
            captionElement.insertBefore(checkboxWrap, spanTitleOfItem);
          } else {
            captionElement.appendChild(checkboxWrap);
          }
        }

        let buttonElement = captionElement.querySelector('.gid-gallery-download-btn') as HTMLButtonElement | null;
        if (!buttonElement) {
          buttonElement = document.createElement('button');
          buttonElement.type = 'button';
          buttonElement.className = 'gid-gallery-download-btn';
          buttonElement.innerHTML = buildIconMarkup();
          captionElement.appendChild(buttonElement);
        }

        const ariaLabel = isArabic ? `تنزيل ${fileName}` : `Download ${fileName}`;
        buttonElement.setAttribute('aria-label', ariaLabel);
        buttonElement.setAttribute('title', ariaLabel);
        buttonElement.dataset.downloadUrl = absoluteDownloadUrl;
        buttonElement.dataset.fileName = fileName;

        if (!(buttonElement as any).__gidDownloadHandlerAttached) {
          const buttonClickHandler = (event: Event) => {
            event.preventDefault();
            event.stopPropagation();

            const target = event.currentTarget as HTMLButtonElement;
            void triggerFileDownload(
              String(target.dataset.downloadUrl || ''),
              String(target.dataset.fileName || 'download')
            );
          };

          buttonElement.addEventListener('click', buttonClickHandler);
          (buttonElement as any).__gidDownloadHandlerAttached = buttonClickHandler;
          buttons.push(buttonElement);
        }
      });

      buttons.forEach((button) => {
        const mouseDownHandler = (event: Event) => {
          event.preventDefault();
          event.stopPropagation();
        };
        button.addEventListener('mousedown', mouseDownHandler);
        (button as any).__gidDownloadMouseDownHandlerAttached = mouseDownHandler;
      });
    }, 0);

    return () => {
      window.clearTimeout(timeoutId);
      const container = document.querySelector('.gid-details-wrap');
      if (!container) return;

      const buttons = Array.from(
        container.querySelectorAll('.gid-gallery-download-btn')
      ) as HTMLButtonElement[];

      buttons.forEach((button) => {
        const clickHandler = (button as any).__gidDownloadHandlerAttached;
        if (clickHandler) {
          button.removeEventListener('click', clickHandler);
          delete (button as any).__gidDownloadHandlerAttached;
        }

        const mouseDownHandler = (button as any).__gidDownloadMouseDownHandlerAttached;
        if (mouseDownHandler) {
          button.removeEventListener('mousedown', mouseDownHandler);
          delete (button as any).__gidDownloadMouseDownHandlerAttached;
        }
      });
    };
  }, [fetchFolderFiles, enableImageDownload, enableMultiImageDownload, isArabic, items, selectedDownloadIndexes, toggleSelectedIndex, triggerFileDownload, toAbsoluteUrl]);

  // Execute custom script
  React.useEffect(() => {
    if (!customScript) return;

    try {
      const spPageContextInfoCompat = {
        webAbsoluteUrl: context?.pageContext?.web?.absoluteUrl,
        webServerRelativeUrl: context?.pageContext?.web?.serverRelativeUrl,
        siteAbsoluteUrl: context?.pageContext?.site?.absoluteUrl,
      };

      (window as any)._spPageContextInfo =
        (window as any)._spPageContextInfo || spPageContextInfoCompat;

      const func = new Function(
        "context",
        "item",
        "isArabic",
        "spHttpClient",
        "SPHttpClient",
        "_spPageContextInfo",
        customScript
      );
      func(
        context,
        item,
        isArabic,
        context?.spHttpClient,
        SPHttpClient,
        (window as any)._spPageContextInfo
      );
    } catch (e) {
      console.warn("Error executing custom script:", e);
    }
  }, [customScript, context, item, isArabic]);

  React.useEffect(() => {
    const container = detailsWrapRef.current;
    if (!container) return;

    const openLocationMapPin = (rawHref: string): void => {
      const href = String(rawHref || '').trim();
      if (!href) return;

      try {
        window.open(href, '_blank', 'noopener,noreferrer');
      } catch {
        window.open(href, '_blank');
      }
    };

    const handleLocationClick = (event: MouseEvent): void => {
      const target = event.target as HTMLElement | null;
      if (!target) return;

      const trigger = target.closest('[data-location-map-pin]') as HTMLElement | null;
      if (!trigger || !container.contains(trigger)) return;

      const href = String(trigger.getAttribute('data-location-map-pin') || '').trim();
      if (!href) return;

      event.preventDefault();
      event.stopPropagation();
      openLocationMapPin(href);
    };

    const handleLocationKeyDown = (event: KeyboardEvent): void => {
      const target = event.target as HTMLElement | null;
      if (!target) return;

      const trigger = target.closest('[data-location-map-pin]') as HTMLElement | null;
      if (!trigger || !container.contains(trigger)) return;
      if (event.key !== 'Enter' && event.key !== ' ') return;

      const href = String(trigger.getAttribute('data-location-map-pin') || '').trim();
      if (!href) return;

      event.preventDefault();
      event.stopPropagation();
      openLocationMapPin(href);
    };

    container.addEventListener('click', handleLocationClick as EventListener);
    container.addEventListener('keydown', handleLocationKeyDown as EventListener);

    return () => {
      container.removeEventListener('click', handleLocationClick as EventListener);
      container.removeEventListener('keydown', handleLocationKeyDown as EventListener);
    };
  }, [loading, error, item, items, isArabic, isErrorPageMode]);

  // Update lightbox sources when items change (folder files mode)
  React.useEffect(() => {
    if (fetchFolderFiles && items.length > 0) {
      // ServerRelativeUrl is relative to site collection root
      // Extract origin (protocol + host) from site collection URL
      const siteCollectionUrl = context.pageContext?.site?.absoluteUrl || "";

      const sources = items
        .map((item: AnyItem) => {
          const url = item.ServerRelativeUrl || item.CoverImage;
          if (!url || typeof url !== "string") return null;

          // If already absolute URL, use as-is
          if (url.startsWith("http://") || url.startsWith("https://")) {
            return url;
          }

          // ServerRelativeUrl is relative to site collection (e.g., /sites/Dev-DubaiHealth/English/...)
          // Extract origin from site collection URL and prepend to ServerRelativeUrl
          if (url.startsWith("/")) {
            try {
              const siteUrlObj = new URL(siteCollectionUrl);
              // ServerRelativeUrl already includes full path from root, just prepend origin
              return `${siteUrlObj.protocol}//${siteUrlObj.host}${url}`;
            } catch (e) {
              console.warn(
                "[GenericItemsDetails] Error parsing site collection URL:",
                e
              );
              // Fallback: assume ServerRelativeUrl is already correct
              return url;
            }
          }

          // Relative URL without leading slash - shouldn't happen with ServerRelativeUrl, but handle it
          const webUrl = context.pageContext?.web?.absoluteUrl || "";
          return webUrl + (webUrl.endsWith("/") ? "" : "/") + url;
        })
        .filter((url: string | null): url is string => url !== null);
      setLightboxSources(sources);
      console.log("[GenericItemsDetails] Lightbox sources updated:", sources);
    } else {
      setLightboxSources([]);
    }
  }, [items, fetchFolderFiles, context]);

  // Add click handlers to images for lightbox (folder files mode)
  React.useEffect(() => {
    if (
      !fetchFolderFiles ||
      items.length === 0 ||
      lightboxSources.length === 0
    ) {
      console.log("[GenericItemsDetails] Click handler setup skipped:", {
        fetchFolderFiles,
        itemsLength: items.length,
        lightboxSourcesLength: lightboxSources.length,
      });
      return;
    }

    console.log("[GenericItemsDetails] Setting up click handlers...");

    const handlers: Array<{ element: Element; handler: (e: Event) => void }> =
      [];
    let observer: MutationObserver | null = null;

    // Function to attach handlers to images
    const attachHandlersToMedia = (container: Element) => {
      // Select both <img> and <video> elements that might trigger the lightbox
      const allImages = container.querySelectorAll("img, video");
      const imagesWithIndex = container.querySelectorAll("[data-lightbox-index]");

      console.log(
        "[GenericItemsDetails] Total images:",
        allImages.length,
        "Images with lightbox index:",
        imagesWithIndex.length,
        "Sources:",
        lightboxSources.length
      );

      if (imagesWithIndex.length === 0 && allImages.length > 0) {
        console.warn(
          "[GenericItemsDetails] No images have data-lightbox-index attribute. Using fallback."
        );
        // Try to add handlers to all images as fallback
        allImages.forEach((mediaElement, imgIndex) => {
          if (
            imgIndex < lightboxSources.length && // Ensure there's a corresponding source
            !(mediaElement as any).__lightboxHandler // Prevent attaching multiple handlers
          ) {
            const mediaElementTyped = mediaElement as HTMLElement;
            mediaElementTyped.style.cursor = "pointer";
            const parentDiv = mediaElement.closest("div");
            if (parentDiv) {
              parentDiv.style.cursor = "pointer";
            }
            const clickHandler = (e: Event) => {
              e.preventDefault();
              e.stopPropagation();
              console.log(
                "[GenericItemsDetails] Image clicked (fallback), opening lightbox at index:",
                imgIndex + 1
              );
              setLightboxSlideIndex(imgIndex + 1);
              setLightboxToggler((prev) => !prev);
            };
            mediaElement.addEventListener("click", clickHandler);
            handlers.push({ element: mediaElement, handler: clickHandler });
            if (parentDiv) {
              parentDiv.addEventListener("click", clickHandler);
              handlers.push({ element: parentDiv, handler: clickHandler });
            }
            (mediaElement as any).__lightboxHandler = clickHandler;
            console.log(
              "[GenericItemsDetails] Added fallback click handler to image:",
              imgIndex
            );
          }
        });
        return;
      }

      let handlersAdded = 0;
      imagesWithIndex.forEach((mediaElement) => {
        // Skip if already has click handler
        if ((mediaElement as any).__lightboxHandler) {
          return;
        }

        const dataIndex = mediaElement.getAttribute("data-lightbox-index");
        if (dataIndex === null) {
          console.warn(
            "[GenericItemsDetails] Image missing data-lightbox-index"
          );
          return;
        }

        const sourceIndex = parseInt(dataIndex, 10);
        if (
          isNaN(sourceIndex) ||
          sourceIndex < 0 ||
          sourceIndex >= lightboxSources.length
        ) {
          console.warn(
            "[GenericItemsDetails] Invalid lightbox index:",
            dataIndex,
            "Max:",
            lightboxSources.length - 1
          );
          return;
        }

        const mediaElementTyped = mediaElement as HTMLElement;
        mediaElementTyped.style.cursor = "pointer";
        const parentDiv = mediaElement.closest("div");
        if (parentDiv) {
          parentDiv.style.cursor = "pointer";
        }

        const clickHandler = (e: Event) => {
          e.preventDefault();
          e.stopPropagation();
          console.log(
            "[GenericItemsDetails] Image clicked, opening lightbox at index:",
            sourceIndex + 1,
            "Total sources:",
            lightboxSources.length
          );
          setLightboxSlideIndex(sourceIndex + 1);
          setLightboxToggler((prev) => {
            const newValue = !prev;
            console.log(
              "[GenericItemsDetails] Toggling lightbox from",
              prev,
              "to",
              newValue
            );
            return newValue;
          });
        };

        mediaElement.addEventListener("click", clickHandler, { capture: false });
        handlers.push({ element: mediaElement, handler: clickHandler });
        if (parentDiv) {
          parentDiv.addEventListener("click", clickHandler, { capture: false });
          handlers.push({ element: parentDiv, handler: clickHandler });
        }
        (mediaElement as any).__lightboxHandler = clickHandler;
        handlersAdded++;
        console.log(
          "[GenericItemsDetails] Added click handler to image with index:",
          sourceIndex,
          "Image src:",
          mediaElement.getAttribute("src")
        );
      });

      if (handlersAdded > 0) {
        console.log(
          `[GenericItemsDetails] Click handler setup complete. Added ${handlersAdded} handlers.`
        );
      }
    };

    // Use a function that retries if container not found
    const setupHandlers = (attempt = 0) => {
      const container = document.querySelector(".gid-details-wrap");
      if (!container) {
        if (attempt < 20) {
          console.log(
            `[GenericItemsDetails] Container not found, retrying... (attempt ${attempt + 1
            })`
          );
          setTimeout(() => setupHandlers(attempt + 1), 150);
        } else {
          console.warn(
            "[GenericItemsDetails] Container not found after 20 attempts"
          );
        }
        return;
      }

      // Attach handlers to existing images
      attachHandlersToMedia(container);

      // Set up MutationObserver to watch for new images
      observer = new MutationObserver((mutations) => {
        let shouldReattach = false;
        mutations.forEach((mutation) => {
          if (mutation.type === "childList") {
            mutation.addedNodes.forEach((node) => {
              if (node.nodeType === Node.ELEMENT_NODE) {
                const element = node as Element;
                if (element.tagName === "IMG" || element.tagName === "VIDEO" || element.querySelector("img") || element.querySelector("video")) {
                  shouldReattach = true;
                }
              }
            });
          }
        });

        if (shouldReattach) {
          console.log(
            "[GenericItemsDetails] DOM changed, reattaching handlers..."
          );
          // Clear existing handlers
          handlers.forEach(({ element, handler }) => {
            element.removeEventListener("click", handler);
            if ((element as any).__lightboxHandler) {
              delete (element as any).__lightboxHandler;
            }
          });
          handlers.length = 0;
          // Reattach to all images
          attachHandlersToMedia(container);
        }
      });

      observer.observe(container, {
        childList: true,
        subtree: true,
      });
    };

    // Start setup after a short delay to ensure DOM is ready
    const timeoutId = setTimeout(() => setupHandlers(), 200);

    // Cleanup function
    return () => {
      clearTimeout(timeoutId);
      if (observer) {
        observer.disconnect();
      }
      // Remove all event listeners
      handlers.forEach(({ element, handler }) => {
        element.removeEventListener("click", handler);
        if ((element as any).__lightboxHandler) {
          delete (element as any).__lightboxHandler;
        }
      });
    };
  }, [items, fetchFolderFiles, lightboxSources]);

  // ------------ UI ------------
  const renderContent = () => {
    if (loading) {
      return <Loader isArabic={isArabic} />;
    }

    if (isErrorPageMode) {
      const errorId = getErrorIdFromUrl();

      return (
        <div
          ref={detailsWrapRef}
          className="gid-details-wrap"
          dir={isArabic ? "rtl" : "ltr"}
        >
          {renderErrorCard(errorId)}
        </div>
      );
    }

    if (error) {
      return (
        <div className="gid-error" role="alert">
          {isArabic ? `خطأ: ${error}` : `Error: ${error}`}
        </div>
      );
    }

    if (!item && items.length === 0) {
      return renderErrorCard(3);
    }

    // Use items array if in folder files mode, otherwise use single item
    const templateData =
      fetchFolderFiles && items.length > 0 ? items : item || {};

    let renderedHtml = renderTemplate(detailsTemplate, templateData);

    // Add data attributes to images for lightbox (folder files mode)
    if (fetchFolderFiles && items.length > 0 && lightboxSources.length > 0) {
      console.log(
        "[GenericItemsDetails] Adding lightbox attributes to images. Sources:",
        lightboxSources.length
      );
      // Find all img tags and add data-lightbox-index attribute
      // Also transform <img> to <video> if src is a video file
      let imageCount = 0;
      renderedHtml = renderedHtml.replace(/<img([^>]*)>/gi, (match, attrs) => {
        imageCount++;
        // Extract src from attributes
        const srcMatch = attrs.match(/src=["']([^"']+)["']/i);
        if (srcMatch) {
          const imgSrc = srcMatch[1];
          const isVideo = isVideoFileExtension(imgSrc);
          // Find matching index in lightboxSources
          let sourceIndex = lightboxSources.findIndex((url: string) => {
            if (!url) return false;
            const normalizedUrl = url.toLowerCase();
            const normalizedSrc = imgSrc.toLowerCase();
            return (
              normalizedSrc === normalizedUrl ||
              normalizedSrc.includes(normalizedUrl) ||
              normalizedUrl.includes(normalizedSrc) ||
              normalizedSrc.endsWith(normalizedUrl.split("/").pop() || "") ||
              normalizedUrl.endsWith(normalizedSrc.split("/").pop() || "")
            );
          });

          // If not found, try filename match
          if (sourceIndex < 0) {
            const imgFileName = imgSrc.split("/").pop()?.toLowerCase() || "";
            sourceIndex = lightboxSources.findIndex((url: string) => {
              const urlFileName = url.split("/").pop()?.toLowerCase() || "";
              return urlFileName === imgFileName && urlFileName !== "";
            });
          }

          // Fallback: use image count as index (assuming images are in same order as items)
          if (sourceIndex < 0 && imageCount <= lightboxSources.length) {
            sourceIndex = imageCount - 1;
          }

          if (sourceIndex >= 0 && sourceIndex < lightboxSources.length) {
            // Add data attribute and cursor style
            if (!attrs.includes("data-lightbox-index")) {
              attrs += ` data-lightbox-index="${sourceIndex}"`;
            }
            if (
              !attrs.includes("style=") ||
              !attrs.match(/style=["'][^"']*cursor[^"']*["']/i)
            ) {
              // Preserve existing style or add new one
              if (attrs.includes("style=")) {
                attrs = attrs.replace(
                  /style=["']([^"']*)["']/i,
                  (_m: string, existingStyle: string) => {
                    return `style="${existingStyle}; cursor: pointer;"`;
                  }
                );
              } else {
                attrs += ` style="cursor: pointer;"`;
              }
            }
            console.log(
              `[GenericItemsDetails] Added lightbox index ${sourceIndex} to image ${imageCount}`
            );

            // Extract style attribute
            let styleAttr = '';
            const styleMatch = attrs.match(/style=["']([^"']*)["']/i);
            if (styleMatch) {
              styleAttr = `style="${styleMatch[1]}"`;
            }

            if (isVideo) {
              // For videos, remove alt attribute if present, add video specific attributes
              attrs = attrs.replace(/alt=["']([^"']*)["']/i, '');
              return `<video src="${imgSrc}" ${styleAttr} controls autoplay muted loop playsinline data-lightbox-index="${sourceIndex}"></video>`;
            }
          } else {
            console.warn(
              `[GenericItemsDetails] Could not find lightbox index for image ${imageCount}:`,
              imgSrc
            );
          }
        }
        return `<img${attrs}>`;
      });
      console.log(
        `[GenericItemsDetails] Processed ${imageCount} media elements for lightbox`
      );
    }

    // Tag wrapping elements of empty fields with data-status="Empty" and remove markers.
    renderedHtml = applyEmptyFieldStatus(renderedHtml);

    const selectedCount = selectedDownloadIndexes.length;
    const showBulkControls = fetchFolderFiles && enableImageDownload && enableMultiImageDownload && items.length > 0;

    return (
      <div>
        {showBulkControls && (
          <div className="gid-gallery-toolbar">
            <label className="gid-gallery-checkbox" title={isArabic ? 'تحديد الكل' : 'Select all'}>
              <input
                type="checkbox"
                checked={selectedCount === items.length && items.length > 0}
                onChange={(event) => {
                  if (event.target.checked) {
                    setSelectedDownloadIndexes(items.map((_, index) => index));
                  } else {
                    setSelectedDownloadIndexes([]);
                  }
                }}
              />
              <span>{isArabic ? 'تحديد الكل' : 'Select all'}</span>
            </label>

            <button
              type="button"
              className="gid-gallery-multi-download-btn"
              disabled={selectedCount === 0}
              onClick={() => { void downloadSelectedImages(); }}
            >
              {isArabic ? `تنزيل المختار (${selectedCount})` : `Download selected (${selectedCount})`}
            </button>
          </div>
        )}
        <div
          ref={detailsWrapRef}
          className="gid-details-wrap"
          dir={isArabic ? "rtl" : "ltr"}
          dangerouslySetInnerHTML={{ __html: renderedHtml }}
        />
      </div>
    );
  };

  // const closeFsLightBox = () => {
  //   console.log("in close");
  //   (document.querySelector("button[title='Close']") as HTMLButtonElement).click();
  //   window.removeEventListener('hashchange', closeFsLightBox);
  //   if (urlCheckInterval) {
  //     clearInterval(urlCheckInterval);
  //   }
  // };

  // Log lightbox state for debugging
  React.useEffect(() => {
    if (fetchFolderFiles && lightboxSources.length > 0) {
      console.log(
        "[GenericItemsDetails] FsLightbox should render with",
        lightboxSources.length,
        "sources"
      );
      console.log(
        "[GenericItemsDetails] Lightbox toggler:",
        lightboxToggler,
        "Slide index:",
        lightboxSlideIndex
      );
    }

    initialUrl = window.location.href;
    urlCheckInterval = setInterval(() => {
      // console.log("tt");
      if (window.location.href !== initialUrl) {
        // console.log("in close");
        if ((document.querySelector("button[title='Close']") as HTMLButtonElement)) {
          (document.querySelector("button[title='Close']") as HTMLButtonElement).click();
          if (urlCheckInterval) {
            clearInterval(urlCheckInterval);
          }
        }
        else {
          clearInterval(urlCheckInterval);
        }

      }
    }, 0);
  }, [
    fetchFolderFiles,
    lightboxSources.length,
    lightboxToggler,
    lightboxSlideIndex,
  ]);

  return (
    <div className="generic-items-details-container">
      {fetchFolderFiles && lightboxSources.length > 0 && (
        <FsLightbox
          toggler={lightboxToggler}
          sources={lightboxSources}
          slide={lightboxSlideIndex}
        />
      )}
      {webPartTitle && (
        <div className="gid-title">
          <h2>{webPartTitle}</h2>
        </div>
      )}
      {renderContent()}
    </div>
  );
};

export default GenericItemsDetails;