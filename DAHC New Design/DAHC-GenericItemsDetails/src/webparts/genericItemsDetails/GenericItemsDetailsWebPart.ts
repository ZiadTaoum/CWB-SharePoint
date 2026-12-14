// src/webparts/GenericItemsDetails/GenericItemsDetailsWebPart.ts
import { Version } from "@microsoft/sp-core-library";
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneToggle,
  PropertyPaneButton,
  PropertyPaneButtonType,
  IPropertyPaneDropdownOption
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import * as React from "react";
import { createRoot, Root } from "react-dom/client";
import GenericItemsDetails, { IGenericItemsDetailsProps } from "./components/GenericItemsDetails";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/fields";
import { getSP } from "../../pnpjsConfig";

export interface IGenericItemsDetailsWebPartProps {
  // Site & Data Source
  siteRoot: string;               // Site root path like "/English" or "" (empty for current site)
  listTitle: string;              // e.g., "News", "Announcements", "Offers"

  // ID Resolution
  idParamName: string;            // e.g., "CustomID"

  // Data Fetching
  listSelect: string;             // e.g., "ID,Title,English_Title,Arabic_Title,English_Description,Arabic_Description,date,Date,Image"
  listExpand: string;             // e.g., "Image"

  // Templates & Styling
  detailsTemplate: string;        // HTML template
  customCss: string;              // Custom CSS
  customScript: string;           // Custom JavaScript

  // Date Formatting
  dateFormat: string;             // Date format preference

  // Default Field Text
  defaultFieldText: string;       // Default text for empty/N/A fields (English)
  defaultFieldTextArabic: string; // Default text for empty/N/A fields (Arabic)

  // Social Features
  enableLikes: string;            // Enable likes functionality
  enableComments: string;         // Enable comments functionality

  // Folder Files Mode
  fetchFolderFiles: string;       // Enable folder files mode (fetch all files from folder)
  enableImageDownload?: boolean;  // Enable image download button in folder gallery (default: false)
  enableMultiImageDownload?: boolean; // Enable multi-select download in folder gallery (default: false)
  enableOrderBy: string;     // "true" | "false"
  orderByField: string;      // Internal field name
  orderByDirection: string;  // "asc" | "desc"
  filterConditions?: string;
  filterOperator?: "AND" | "OR";
  // Attachments from Lookup Field (auto-detected, no manual configuration needed)

  // Error Page Mode
  enableErrorPageMode: boolean | string; // allow legacy string values
  errorIdParamName: string; // default: "ErrorID"
}

const DEFAULT_TEMPLATE = `
<article class="gid-details">
  <figure class="gid-hero">
    {{#if Image.Url}}<img src="{{Image.Url}}" alt="{{English_Title||Title}}">{{/if}}
  </figure>
  <header class="gid-head">
    <h1>{{English_Title||Title}}</h1>
    <div class="gid-date">{{Date|date}}</div>
    <div class="gid-time">{{Date|time}}</div>
  </header>
  <section class="gid-body">
    {{English_Description||Description}}
  </section>
  <footer class="gid-social">
    {{socialComponent}}
  </footer>
</article>
`.trim();

export default class GenericItemsDetailsWebPart
  extends BaseClientSideWebPart<IGenericItemsDetailsWebPartProps> {

  private _listsDropdown: IPropertyPaneDropdownOption[] = [];
  private _fieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _expandFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _root: Root | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();

    // Set default siteRoot to /English if not already set
    if (!this.properties.siteRoot) {
      this.properties.siteRoot = "/English";
    }

    // Use wildcard to get all fields (like DAHCNetwaysDynamicListing approach)
    if (!this.properties.listSelect) {
      this.properties.listSelect = "Id,*";
    }
    if (!this.properties.listExpand) {
      this.properties.listExpand = "";
    }
    if (!this.properties.enableOrderBy) {
      this.properties.enableOrderBy = "false";
    }
    if (!this.properties.orderByDirection) {
      this.properties.orderByDirection = "desc";
    }
    if (this.properties.enableImageDownload === undefined || this.properties.enableImageDownload === null) {
      this.properties.enableImageDownload = false;
    }
    if (this.properties.enableMultiImageDownload === undefined || this.properties.enableMultiImageDownload === null) {
      this.properties.enableMultiImageDownload = false;
    }
    if (!this.properties.enableImageDownload) {
      this.properties.enableMultiImageDownload = false;
    }

    if (this.properties.enableErrorPageMode === undefined || this.properties.enableErrorPageMode === null) {
      this.properties.enableErrorPageMode = false;
    }
    if (!this.properties.errorIdParamName) {
      this.properties.errorIdParamName = "ErrorID";
    }

    // Load lists on initialization
    await this.loadLists();
    if (this.properties.listTitle) {
      await this.loadFields();
    }
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    // Always try to load lists when property pane opens
    await this.loadLists();
    if (this.properties.listTitle) {
      await this.loadFields();
    }
    this.context.propertyPane.refresh();
  }

  private async loadLists(): Promise<void> {
    try {
      console.log("Loading lists from siteRoot:", this.properties.siteRoot);

      // Use the simple getSP function like DAHCNetwaysDynamicListing
      const sp = getSP(this.context, this.properties.siteRoot);
      const lists = await sp.web.lists.filter("Hidden eq false").select("Title")();

      console.log("Loaded lists:", lists);
      this._listsDropdown = lists.map((l: any) => ({ key: l.Title, text: l.Title }));

      if (this._listsDropdown.length === 0) {
        this._listsDropdown = [{ key: "No lists found", text: "No lists found - site exists but no lists" }];
      }
    } catch (err: any) {
      console.error("Error loading lists:", err);
      const errorMsg = err?.message || err?.toString() || "Unknown error";

      if (errorMsg.includes('404')) {
        this._listsDropdown = [
          { key: "Error404", text: "Site not found (404) - check siteRoot path" },
          { key: "CurrentSite", text: `Use current site: ${this.context.pageContext.web.title}` },
          { key: "News", text: "News (fallback)" },
          { key: "Announcements", text: "Announcements (fallback)" }
        ];
      } else if (errorMsg.includes('403')) {
        this._listsDropdown = [
          { key: "Error403", text: "Access denied (403) - check permissions" },
          { key: "News", text: "News (fallback)" },
          { key: "Announcements", text: "Announcements (fallback)" }
        ];
      } else {
        this._listsDropdown = [
          { key: "Error", text: `Error: ${errorMsg.substring(0, 50)}...` },
          { key: "News", text: "News (fallback)" },
          { key: "Announcements", text: "Announcements (fallback)" }
        ];
      }
    }
  }

  private async loadFields(): Promise<void> {
    if (!this.properties.listTitle) {
      this._fieldsDropdown = [];
      this._expandFieldsDropdown = [];
      return;
    }
    try {
      console.log("Loading fields from list:", this.properties.listTitle, "on siteRoot:", this.properties.siteRoot);

      // Use the simple getSP function like DAHCNetwaysDynamicListing
      const sp = getSP(this.context, this.properties.siteRoot);
      const fields = await sp.web.lists.getByTitle(this.properties.listTitle).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString")();

      console.log("Loaded fields:", fields);

      // All fields for select dropdown
      this._fieldsDropdown = fields.map((f: any) => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})`
      }));

      // Only lookup fields for expand dropdown
      const lookupFields = fields.filter((f: any) =>
        f.TypeAsString === "Lookup" ||
        f.TypeAsString === "LookupMulti" ||
        f.TypeAsString === "User" ||
        f.TypeAsString === "UserMulti"
      );
      this._expandFieldsDropdown = lookupFields.map((f: any) => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})`
      }));

      console.log("Fields processed successfully:", this._fieldsDropdown.length, "total,", this._expandFieldsDropdown.length, "expandable");
    } catch (err: any) {
      console.error("Error loading fields:", err);
      const errorMsg = err?.message || err?.toString() || "Unknown error";

      // Provide fallback fields for common scenarios
      if (errorMsg.includes('404')) {
        console.warn("List not found, using fallback fields");
        this._fieldsDropdown = [
          { key: "ID", text: "ID" },
          { key: "Title", text: "Title" },
          { key: "Description", text: "Description" },
          { key: "Created", text: "Created" },
          { key: "Modified", text: "Modified" }
        ];
        this._expandFieldsDropdown = [];
      } else {
        this._fieldsDropdown = [
          { key: "Error", text: `Error loading fields: ${errorMsg.substring(0, 30)}...` }
        ];
        this._expandFieldsDropdown = [];
      }
    }
  }

  protected async onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): Promise<void> {
    if (propertyPath === "siteRoot" && newValue !== oldValue) {
      this.properties.siteRoot = newValue;
      await this.loadLists();
      this.properties.listTitle = "";
      this.properties.listSelect = "";
      this.properties.listExpand = "";
      this._fieldsDropdown = [];
      this._expandFieldsDropdown = [];
    }

    if (propertyPath === "listTitle" && newValue !== oldValue) {
      this.properties.listTitle = newValue;
      await this.loadFields();

      // Use wildcard approach (like DAHCNetwaysDynamicListing)
      // This automatically gets all available fields without errors
      this.properties.listSelect = "Id,*";
      this.properties.listExpand = "";

      console.log("Using wildcard field selection: Id,*");
      console.log("Available fields loaded:", this._fieldsDropdown.length);
    }

    if (propertyPath === "enableImageDownload" && newValue !== oldValue) {
      if (!newValue) {
        this.properties.enableMultiImageDownload = false;
      }
    }

    if (propertyPath === "enableErrorPageMode" && newValue !== oldValue) {
      // Ensure property pane re-renders groups when mode changes
      this.context.propertyPane.refresh();
    }

    this.context.propertyPane.refresh();
    this.render();
  }

  private async refreshData(): Promise<void> {
    try {
      console.log("Refreshing data...");
      await this.loadLists();
      if (this.properties.listTitle) {
        await this.loadFields();
      }
      this.context.propertyPane.refresh();
      console.log("Data refreshed successfully");
    } catch (error) {
      console.error("Error refreshing data:", error);
      // Show some feedback to user
      this._listsDropdown = [{ key: "Error", text: "Refresh failed - check console" }];
      this.context.propertyPane.refresh();
    }
  }

  public render(): void {
    // Construct the full URL using the simple approach like DAHCNetwaysDynamicListing
    const constructedUrl = this.properties.siteRoot && this.properties.siteRoot.trim() !== ""
      ? this.context.pageContext.site.absoluteUrl + this.properties.siteRoot
      : this.context.pageContext.site.absoluteUrl;

    const normalizedIdParamName = (this.properties.idParamName || "CustomID").trim();
    const fallbackParamNames = [
      "ID",
      "id",
      "ItemID",
      "itemId",
      "JobId",
      "jobId",
    ];

    const props: IGenericItemsDetailsProps = {
      context: this.context,
      siteRoot: this.properties.siteRoot,
      englishSegment: this.properties.siteRoot?.replace(/^\//, '') || "English",
      webUrlOverride: constructedUrl,
      listTitle: this.properties.listTitle || "News",
      idParamName: normalizedIdParamName || "CustomID",
      fallbackParamNames,
      listSelect: this.properties.listSelect || "Id,*",
      listExpand: this.properties.listExpand || "",
      allowRawInTemplates: false,
      disableSWNavPreload: true,
      detailsTemplate: this.properties.detailsTemplate || DEFAULT_TEMPLATE,
      customCss: this.properties.customCss || "",
      customScript: this.properties.customScript || "",
      dateFormat: this.properties.dateFormat || "dd-MM-yyyy",
      defaultFieldText: this.properties.defaultFieldText !== undefined ? this.properties.defaultFieldText : undefined,
      defaultFieldTextArabic: this.properties.defaultFieldTextArabic !== undefined ? this.properties.defaultFieldTextArabic : undefined,
      enableLikes: this.properties.enableLikes === "true",
      enableComments: this.properties.enableComments === "true",
      fetchFolderFiles: this.properties.fetchFolderFiles === "true",
      enableImageDownload: this.properties.enableImageDownload === true,
      enableMultiImageDownload: this.properties.enableImageDownload === true && this.properties.enableMultiImageDownload === true,
      enableOrderBy: this.properties.enableOrderBy ,
      orderByField: this.properties.orderByField,
      orderByDirection: this.properties.orderByDirection || "desc",
      filterConditions: this.properties.filterConditions || "",
      filterOperator: this.properties.filterOperator || "AND",

      enableErrorPageMode:
        (this.properties.enableErrorPageMode as any) === true ||
        this.properties.enableErrorPageMode === "true",
      errorIdParamName: this.properties.errorIdParamName || "ErrorID",
    };

    console.log("WebPart render - siteRoot:", this.properties.siteRoot);
    console.log("WebPart render - constructed URL:", props.webUrlOverride);
    console.log("WebPart render - listTitle:", props.listTitle);
    console.log("WebPart render - listSelect:", props.listSelect);

    const element = React.createElement(GenericItemsDetails, props);
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const isErrorMode =
      (this.properties.enableErrorPageMode as any) === true ||
      this.properties.enableErrorPageMode === "true";

    const modeGroupFields = [
      PropertyPaneToggle("enableErrorPageMode", {
        label: "Enable Error Page Mode (Error.aspx)",
        onText: "On",
        offText: "Off",
      }),
    ];

    const errorModeGroupFields = [
      PropertyPaneTextField("errorIdParamName", {
        label: "ErrorID Parameter Name",
        description: "URL parameter to read (default: ErrorID)",
        value: this.properties.errorIdParamName || "ErrorID"
      }),
    ];

    const sharedCssJsFields = [
      PropertyPaneTextField("customCss", {
        label: "Custom CSS",
        multiline: true,
        rows: 6,
        description: "Additional CSS styles for this web part"
      }),
      PropertyPaneTextField("customScript", {
        label: "Custom JavaScript",
        multiline: true,
        rows: 4,
        description: "Custom JS code (has access to context, item, isArabic variables)"
      }),
    ];

    return {
      pages: [
        {
          header: { description: "GenericItemsDetails • Simplified Universal Details WebPart" },
          groups: [
            {
              groupName: "Mode",
              groupFields: modeGroupFields,
            },
            ...(isErrorMode
              ? [
                {
                  groupName: "Error Page Mode",
                  groupFields: [...errorModeGroupFields, ...sharedCssJsFields]
                }
              ]
              : [
            {
              groupName: "Data Source",
              groupFields: [
                PropertyPaneTextField("siteRoot", {
                  label: "Site Root",
                  description: `Site root path (e.g., '/English' or '' for current site). Current site: ${this.context.pageContext.site.absoluteUrl}`,
                  placeholder: "/English",
                  value: this.properties.siteRoot || "/English"
                }),
                PropertyPaneDropdown("listTitle", {
                  label: "List Name",
                  options: this._listsDropdown
                }),
                ...(this.properties.listTitle && this._fieldsDropdown.length > 0 ? [
                  PropertyPaneTextField("selectedFieldsDisplay", {
                    label: "Auto-Selected Fields",
                    value: `${this._fieldsDropdown.length} fields: ${this._fieldsDropdown.map(f => f.key).join(", ")}`,
                    disabled: true,
                    multiline: true,
                    rows: 3
                  })
                ] : []),
                PropertyPaneDropdown("idParamName", {
                  label: "Primary ID Parameter",
                  options: [
                    { key: "CustomID", text: "CustomID" },
                    { key: "JobId", text: "JobId" },
                    { key: "ID", text: "ID" },
                    { key: "ItemID", text: "ItemID" },
                    { key: "itemId", text: "itemId" }
                  ]
                }),
                PropertyPaneButton("refreshButton", {
                  text: "Refresh Lists & Fields",
                  buttonType: PropertyPaneButtonType.Primary,
                  onClick: () => {
                    void this.refreshData();
                  }
                }),
                PropertyPaneButton("useCurrentSite", {
                  text: "Use Current Site",
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: () => {
                    this.properties.siteRoot = "";
                    void this.refreshData();
                  }
                }),
                PropertyPaneDropdown("fetchFolderFiles", {
                  label: "Fetch Folder Files Mode",
                  options: [
                    { key: "false", text: "No (Single List Item)" },
                    { key: "true", text: "Yes (Folder Files)" }
                  ]
                }),
                PropertyPaneToggle("enableImageDownload", {
                  label: "Enable Image Download",
                  onText: "On",
                  offText: "Off",
                  checked: this.properties.enableImageDownload === true,
                }),
                ...(this.properties.enableImageDownload === true ? [
                  PropertyPaneToggle("enableMultiImageDownload", {
                    label: "Enable Multi Images Download",
                    onText: "On",
                    offText: "Off",
                    checked: this.properties.enableMultiImageDownload === true,
                    disabled: this.properties.enableImageDownload !== true,
                  })
                ] : []),
              ],
            },
            {
              groupName: "Date & Formatting",
              groupFields: [
                PropertyPaneDropdown("dateFormat", {
                  label: "Date Format",
                  options: [
                    { key: "dd-MM-yyyy", text: "DD-MM-YYYY (25-12-2024)" },
                    { key: "MM/dd/yyyy", text: "MM/DD/YYYY (12/25/2024)" },
                    { key: "yyyy-MM-dd", text: "YYYY-MM-DD (2024-12-25)" },
                    { key: "dd MMM yyyy", text: "DD MMM YYYY (25 Dec 2024)" },
                    { key: "dd MMMM yyyy", text: "DD Month YYYY (25 December 2024)" },
                    { key: "MMMM dd, yyyy", text: "Month DD, YYYY (December 25, 2024)" }
                  ]
                }),
                PropertyPaneTextField("defaultFieldText", {
                  label: "Default Text for Empty Fields (English)",
                  description: "Text to display when a field is empty or null in English (e.g., 'N/A', or leave empty to hide). This applies to all fields except date/time which return empty strings.",
                  placeholder: "N/A"
                }),
                PropertyPaneTextField("defaultFieldTextArabic", {
                  label: "Default Text for Empty Fields (Arabic)",
                  description: "Text to display when a field is empty or null in Arabic (e.g., 'لا يوجد بيانات', or leave empty to hide). This applies to all fields except date/time which return empty strings.",
                  placeholder: "لا يوجد بيانات"
                })
              ]
            },
            {
              groupName: "Templates & Styling",
              groupFields: [
                PropertyPaneTextField("detailsTemplate", {
                  label: "Details Template (HTML)",
                  multiline: true,
                  rows: 12,
                  description: "Date/Time Formatting: {{Date|date}}, {{Date|time}}, {{Date|date:dd MMMM yyyy}}, {{Date|time:h:mm tt}}, {{Date|datetime}}. Use {{FieldName}} for fields, {{#if Field}}...{{/if}} for conditions. Add {{socialComponent}} for likes/comments"
                }),
                PropertyPaneTextField("customCss", {
                  label: "Custom CSS",
                  multiline: true,
                  rows: 6,
                  description: "Additional CSS styles for this web part"
                }),
                PropertyPaneTextField("customScript", {
                  label: "Custom JavaScript",
                  multiline: true,
                  rows: 4,
                  description: "Custom JS code (has access to context, item, isArabic variables)"
                }),
              ],
            },
            {
              groupName: "Filter Conditions",
              groupFields: [
                PropertyPaneTextField("filterConditions", {
                  label: "Filter Conditions",
                  multiline: true,
                  resizable: true,
                  description: `Write one condition per line:
                    ExpiryDate >= Now
                    Created >= Today
                    Status = Active
                    Price between 100,500
                    Title contains Report
                    Supported date operands include Today, Today+N, Today-N, Now, Now+N, and Now-N. Items that do not match are redirected to Error.aspx.`
                }),
                PropertyPaneDropdown("filterOperator", {
                  label: "Combine Conditions",
                  options: [
                    { key: "AND", text: "Match all conditions (AND)" },
                    { key: "OR", text: "Match any condition (OR)" }
                  ],
                  selectedKey: this.properties.filterOperator || "AND"
                })
              ]
            },
            {
              groupName: "Social Features",
              groupFields: [
                PropertyPaneDropdown("enableLikes", {
                  label: "Enable Likes",
                  options: [
                    { key: "true", text: "Yes" },
                    { key: "false", text: "No" }
                  ]
                }),
                PropertyPaneDropdown("enableComments", {
                  label: "Enable Comments",
                  options: [
                    { key: "true", text: "Yes" },
                    { key: "false", text: "No" }
                  ]
                })
              ]
            }, {
              groupName: "Filter/Sorting Features",
              groupFields: [
                PropertyPaneDropdown("enableOrderBy", {
                  label: "Enable Order By Field",
                  options: [
                    { key: "true", text: "Yes" },
                    { key: "false", text: "No" }
                  ]
                }),
                PropertyPaneDropdown("orderByField", {
                  label: "Order By Field",
                  options: this._fieldsDropdown,
                  disabled: this.properties.enableOrderBy !== "true"
                }),
                PropertyPaneDropdown("orderByDirection", {
                  label: "Order Direction",
                  options: [
                    { key: "asc", text: "Ascending (A → Z)" },
                    { key: "desc", text: "Descending (Z → A)" }
                  ],
                  disabled: this.properties.enableOrderBy !== "true"
                })

              ]
            },
              ])
            ],
        },
      ],
    };
  }
}
