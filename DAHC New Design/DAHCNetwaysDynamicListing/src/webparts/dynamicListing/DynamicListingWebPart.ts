import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption,
  PropertyPaneTextField,
  PropertyPaneButton,
  PropertyPaneToggle,
  PropertyPaneCheckbox
} from "@microsoft/sp-property-pane";
import * as ReactDom from "react-dom";
import * as React from "react";
import DynamicListing from "./components/DynamicListing";
import { IDynamicListingProps } from "./components/IDynamicListingProps";
import DocumentReader from "./components/DocumentReader";
import PolicyHub from "./components/PolicyHub";
import { HubMode } from "./components/PolicyHubData";
import { SPFI } from "@pnp/sp";
import { getSP } from "./pnpjsConfig";
import { PropertyFieldMultiSelect } from "@pnp/spfx-property-controls";

export interface IDynamicListingWebPartProps extends IDynamicListingProps {
  policyHubMode?: HubMode | "";
  policyHubConfigPath?: string;
  policyDefinitionCategory?: string;
  policyStandard?: string;
  policyRecentLimit?: string;
  documentReader?: boolean;
  policyCollectionsHome?: boolean;
  policyCollectionField?: string;
  policyHomeUrl?: string;
  allPoliciesUrl?: string;
  documentLibrary?: string;
  documentStatusField?: string;
  documentRenditionField?: string;
}

export default class DynamicListingWebPart extends BaseClientSideWebPart<IDynamicListingWebPartProps> {
  private _sp: SPFI = new SPFI;
  private _readerSp?: SPFI;
  private _documentLibraries: IPropertyPaneDropdownOption[] = [];
  private _listsDropdown: IPropertyPaneDropdownOption[] = [];
  private _tabsFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _lookupFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _expandLookupFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _orderByFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _richTextFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _excludedArabicNumeralFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _dateFieldsDropdown: IPropertyPaneDropdownOption[] = [];
  private _viewsDropdown: IPropertyPaneDropdownOption[] = [];

  private readonly _mandatoryExcludedArabicNumeralFields: string[] = [
    'ID',
    'CustomID',
    'AnnouncementSystemID'
  ];

  private normalizeToStringArray(value: unknown): string[] {
    if (Array.isArray(value)) {
      return value
        .map((v) => String(v).trim())
        .filter(Boolean);
    }
    if (typeof value === 'string') {
      return value
        .split(',')
        .map((v) => v.trim())
        .filter(Boolean);
    }
    return [];
  }

  private getExcludedArabicNumeralFields(): string[] {
    return this.normalizeToStringArray((this.properties as any)?.excludeFromArabicNumeralTranslation);
  }

  private isSeparateFoldersModeEnabled(): boolean {
    return String(this.properties.enableFetchSeparateFolders || 'false') === 'true';
  }

  private getSeparateFoldersSelectedKeys(): string[] {
    return this.normalizeToStringArray(this.properties.separateFoldersLists);
  }

  protected get disableReactivePropertyChanges(): boolean {
    return true;
  }

  /** On Init */
  protected async onInit(): Promise<void> {
    await super.onInit();

    // ✅ Force new bundle load by adding dynamic cache key
    const cacheBuster = `?v=${new Date().getTime()}`;
    const scriptTags = document.querySelectorAll(`script[src*="dynamic-listing"]`) as NodeListOf<HTMLScriptElement>;

    scriptTags.forEach((tag: HTMLScriptElement) => {
      const newSrc = tag.src.split("?")[0] + cacheBuster;
      tag.src = newSrc;
    });

    // ✅ SP Setup (keep your original logic)
    this._sp = getSP(this.context, this.properties.siteRoot);

    // ✅ Default/mandatory excluded fields for Arabic numeral translation
    const current = this.getExcludedArabicNumeralFields();

    const next = Array.from(new Set([
      ...current,
      ...this._mandatoryExcludedArabicNumeralFields
    ]));

    this.properties.excludeFromArabicNumeralTranslation = next;
  }

  private getExpandLookupCheckboxFields(): any[] {
    if (!this.properties.enableExpandLookup || this.properties.enableExpandLookup !== "true") {
      return [];
    }

    return this._expandLookupFieldsDropdown.map(field => {
      const isChecked = this.properties.expandLookupFields?.includes(String(field.key)) || false;
      return PropertyPaneCheckbox(`expandLookupField_${field.key}`, {
        text: field.text,
        checked: isChecked
      });
    });
  }
  /** PropertyPane: Load lists and fields */
  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    try {
      await this.loadLists();
      if (this.properties.enableSingleList === "true" && this.properties.lists) {

        await this.loadLookupFields(this.properties.lists);

        await this.loadOrderByFields(this.properties.lists);
        await this.loadRichTextFields(this.properties.lists);
        await this.loadExpandLookupFields(this.properties.lists);
        await this.loadExcludedArabicNumeralFields(this.properties.lists);
        await this.loadDateFields(this.properties.lists);
        await this.loadViews(this.properties.lists);
      } else {
        if (this.properties.tabsList) await this.loadTabsFields(this.properties.tabsList);
        if (this.properties.itemsList) {
          await this.loadLookupFields(this.properties.itemsList);
          await this.loadOrderByFields(this.properties.itemsList);
          await this.loadRichTextFields(this.properties.itemsList);
          await this.loadExpandLookupFields(this.properties.itemsList);
          await this.loadExcludedArabicNumeralFields(this.properties.itemsList);
          await this.loadDateFields(this.properties.itemsList);
          await this.loadViews(this.properties.itemsList);
        }
      }
      this.context.propertyPane.refresh();
    } catch (err) {
      console.error("[DynamicListingWebPart] onPropertyPaneConfigurationStart error", err);
      this.context.propertyPane.refresh();
    }
  }
  private async loadViews(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot
        ? getSP(this.context, this.properties.siteRoot)
        : this._sp;
      const views = await spToUse.web.lists.getByTitle(listName).views
        .select("Title")();
      this._viewsDropdown = views.map(v => ({ key: v.Title, text: v.Title }));
    } catch (err) {
      console.error("Error loading views:", err);
      this._viewsDropdown = [];
    }
  }

  /** Load date/time fields for lists */
  private async loadDateFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("InternalName,Title,TypeAsString,ReadOnlyField")();

      const systemDateFields = new Set(["Created", "Modified"]);
      this._dateFieldsDropdown = fields
        .filter(f => {
          const isDateTime = (f.TypeAsString || "").toLowerCase() === "datetime";
          const isAllowedReadOnlyField = systemDateFields.has(String(f.InternalName || ""));
          return isDateTime && (!f.ReadOnlyField || isAllowedReadOnlyField);
        })
        .map(f => ({ key: f.InternalName, text: f.Title }))
        .filter((option, index, options) =>
          index === options.findIndex(candidate => candidate.key === option.key)
        );
    } catch (err) {
      console.error("Error loading date fields:", err);
      this._dateFieldsDropdown = [];
    }
  }

  private async loadOrderByFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("InternalName,Title,TypeAsString,ReadOnlyField")();

      // Exclude non-sortable fields, but include Modified field specifically
      this._orderByFieldsDropdown = fields
        .filter(f => {
          // Exclude non-sortable field types
          if (["Note", "MultiChoice", "LookupMulti"].includes(f.TypeAsString)) {
            return false;
          }
          // Include Modified and Created fields (read-only system fields)
          if (f.ReadOnlyField && ["Modified", "Modified_x0020_Date", "Created", "Created_x0020_Date"].includes(f.InternalName)) {
            return true;
          }
          // Include all non-read-only fields
          return !f.ReadOnlyField;
        })
        .map(f => ({ key: f.InternalName, text: f.Title }));
    } catch (err) {
      console.error("Error loading order by fields:", err);
      this._orderByFieldsDropdown = [];
    }
  }

  /** Load all lists */
  private async loadLists(): Promise<void> {
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const lists = await spToUse.web.lists.filter("Hidden eq false").select("Title")();
      const libraries = await this.readerSp.web.lists.filter("Hidden eq false and BaseType eq 1").select("Title")();
      this._documentLibraries = libraries.map(list => ({ key: list.Title, text: list.Title }));
      this._listsDropdown = lists.map(l => ({ key: l.Title, text: l.Title }));
    } catch (err) {
      console.error("Error loading lists:", err);
      this._documentLibraries = [];
      this._listsDropdown = [];
    }
  }

  /** Load fields for tabs list */
  private async loadTabsFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title")();
      this._tabsFieldsDropdown = fields.map(f => ({ key: f.InternalName, text: f.Title }));
    } catch (err) {
      console.error("Error loading tab fields:", err);
      this._tabsFieldsDropdown = [];
    }
  }

  /** Load lookup fields for items list */
  private async loadLookupFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString")();
      this._lookupFieldsDropdown = fields
        .filter(f => f.TypeAsString?.toLowerCase().includes("lookup"))
        .map(f => ({ key: f.InternalName, text: f.Title }));
    } catch (err) {
      console.error("Error loading lookup fields:", err);
      this._lookupFieldsDropdown = [];
    }
  }

  /** Load expandable lookup fields for multi-select dropdown */
  private async loadExpandLookupFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString")();
      this._expandLookupFieldsDropdown = fields
        .filter(f => f.TypeAsString?.toLowerCase().includes("lookup"))
        .map(f => ({ key: f.InternalName, text: f.Title }));
    } catch (err) {
      console.error("Error loading expandable lookup fields:", err);
      this._expandLookupFieldsDropdown = [];
    }
  }

  /** Load rich text fields for items list */
  private async loadRichTextFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false and ReadOnlyField eq false")
        .select("InternalName,Title,TypeAsString")();

      // Filter for "Multiple lines of text" fields (Note type) that support rich text
      this._richTextFieldsDropdown = fields
        .filter(f => f.TypeAsString === "Note")
        .map(f => ({ key: f.InternalName, text: `${f.Title} (Multiple lines of text)` }));
    } catch (err) {
      console.error("Error loading rich text fields:", err);
      this._richTextFieldsDropdown = [];
    }
  }

  /** Load fields for excluding from Arabic numeral translation */
  private async loadExcludedArabicNumeralFields(listName: string): Promise<void> {
    if (!listName) return;
    try {
      const spToUse = this.properties.siteRoot ? getSP(this.context, this.properties.siteRoot) : this._sp;
      const fields = await spToUse.web.lists.getByTitle(listName).fields
        .filter("Hidden eq false")
        .select("InternalName,Title,TypeAsString")();

      // Only include numeric fields that could contain numbers to be translated
      this._excludedArabicNumeralFieldsDropdown = fields
        .filter(f => {
          const type = f.TypeAsString?.toLowerCase() || '';
          // Include only numeric field types
          return type === 'counter' ||
            type === 'integer' ||
            type === 'number' ||
            type === 'currency' ||
            type === 'decimal' ||
            type === 'double';
        })
        .map(f => ({ key: f.InternalName, text: `${f.Title} (${f.InternalName})` }));
    } catch (err) {
      console.error("Error loading excluded Arabic numeral fields:", err);
      this._excludedArabicNumeralFieldsDropdown = [];
    }
  }

  /** Generate checkbox fields for rich text fields */
  private getRichTextCheckboxFields(): any[] {
    if (!this.properties.enableRichText || this.properties.enableRichText !== "true") {
      return [];
    }

    return this._richTextFieldsDropdown.map(field => {
      const isChecked = this.properties.richTextFields?.includes(String(field.key)) || false;
      return PropertyPaneCheckbox(`richTextField_${field.key}`, {
        text: field.text,
        checked: isChecked
      });
    });
  }

  /** Generate checkbox fields for excluded Arabic numeral translation */
  private getExcludedArabicNumeralCheckboxFields(): any[] {
    const selected = this.getExcludedArabicNumeralFields();
    return this._excludedArabicNumeralFieldsDropdown.map(field => {
      const isChecked = selected.includes(String(field.key));
      return PropertyPaneCheckbox(`excludeArabicNumeralField_${field.key}`, {
        text: field.text,
        checked: isChecked
      });
    });
  }

  private get readerSp(): SPFI {
    if (!this._readerSp) {
      this._readerSp = getSP(this.context, this.context.pageContext.web.absoluteUrl);
    }
    return this._readerSp;
  }

  public render(): void {
    ReactDom.render(this.createWebPartElement(), this.domElement);
  }

  private createWebPartElement(): React.ReactElement {
    if (this.properties.policyHubMode) {
      const limit = Number(this.properties.policyRecentLimit);
      return React.createElement(PolicyHub, {
        key: this.properties.policyHubMode + (this.properties.policyHubConfigPath || ""),
        sp: this.readerSp,
        webUrl: this.context.pageContext.web.absoluteUrl,
        mode: this.properties.policyHubMode,
        configPath: this.properties.policyHubConfigPath || "",
        heading: this.properties.webPartTitle,
        description: this.properties.webPartSubTitle,
        definitionCategory: this.properties.policyDefinitionCategory || "Document type",
        standard: this.properties.policyStandard?.trim() || "ISO 37301:2021",
        recentLimit: [5, 6, 7].includes(limit) ? limit : 7,
        editing: this.displayMode === DisplayMode.Edit,
        legacyParameter: "document-" + this.instanceId
      });
    }
    if (this.properties.documentReader) {
      return React.createElement(DocumentReader, {
        key: JSON.stringify([this.properties.documentLibrary, this.properties.documentStatusField, this.properties.documentRenditionField]),
        sp: this.readerSp,
        webUrl: this.context.pageContext.web.absoluteUrl,
        library: this.properties.documentLibrary || "",
        statusField: this.properties.documentStatusField || "Status",
        renditionField: this.properties.documentRenditionField || "PdfRendition",
        queryParameter: "document-" + this.instanceId,
        collectionsHome: Boolean(this.properties.policyCollectionsHome),
        collectionField: this.properties.policyCollectionField?.trim() || "",
        homeUrl: this.properties.policyHomeUrl || this.context.pageContext.web.absoluteUrl,
        allPoliciesUrl: this.properties.allPoliciesUrl || this.context.pageContext.web.absoluteUrl + "/SitePages/AllPolicies.aspx"
      });
    }
    return React.createElement(
      DynamicListing,
      {
        ...this.properties,
        context: this.context,
        sp: this._sp
      }
    );
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected onAfterPropertyPaneChangesApplied(): void {
    this.render();
  }

  /** Handle property changes */
  protected async onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): Promise<void> {
    try {
      if (propertyPath === "policyHubMode" && newValue !== oldValue) {
        this.properties.policyHubMode = newValue;
        this.context.propertyPane.refresh();
        return;
      }
      if (propertyPath === "siteRoot" && newValue !== oldValue) {
        this._sp = getSP(this.context, newValue);
        await this.loadLists();
      }

      if (propertyPath === "enableFetchSeparateFolders" && newValue !== oldValue) {
        this.properties.enableFetchSeparateFolders = newValue;
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "separateFoldersLists" && newValue !== oldValue) {
        this.properties.separateFoldersLists = Array.isArray(newValue) ? newValue : this.normalizeToStringArray(newValue);
      }

      if (propertyPath === "separateFoldersFetchInternalItems" && newValue !== oldValue) {
        this.properties.separateFoldersFetchInternalItems = newValue;
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "separateFoldersLinkBehavior" && newValue !== oldValue) {
        this.properties.separateFoldersLinkBehavior = newValue;
      }

      if (propertyPath === "tabsList" && newValue !== oldValue) {
        this.properties.tabsList = newValue;
        this.properties.tabsField = undefined;
        await this.loadTabsFields(newValue);
      }

      if (propertyPath === "itemsList" && newValue !== oldValue) {
        this.properties.itemsList = newValue;
        this.properties.lookupField = undefined;
        await this.loadLookupFields(newValue);
        await this.loadOrderByFields(newValue); // <-- load fields for Order By dropdown
        await this.loadRichTextFields(newValue); // <-- load rich text fields
        await this.loadExpandLookupFields(newValue); // <-- load expandable lookup fields
        await this.loadDateFields(newValue); // <-- load date fields
      }
      if (propertyPath === "lists" && newValue !== oldValue) {
        this.properties.lists = newValue;

        this.properties.lookupField = undefined;
        await this.loadLookupFields(newValue);
        await this.loadOrderByFields(newValue); // <-- load fields for Order By dropdown
        await this.loadRichTextFields(newValue); // <-- load rich text fields
        await this.loadExpandLookupFields(newValue); // <-- load expandable lookup fields
        await this.loadDateFields(newValue); // <-- load date fields
      }

      if (propertyPath === "enableSearchDateFilter" && newValue !== oldValue) {
        this.properties.enableSearchDateFilter = newValue;
        if (newValue === "false") {
          this.properties.searchDateFilterFields = [];
        }
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "enableSearchRedirect" && newValue !== oldValue) {
        this.properties.enableSearchRedirect = newValue;
        if (newValue === "false") {
          this.properties.searchRedirectUrl = "";
        }
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "searchDateFilterFields" && newValue !== oldValue) {
        this.properties.searchDateFilterFields = Array.isArray(newValue) ? newValue : this.normalizeToStringArray(newValue);
      }

      if (propertyPath === "enableRichText" && newValue !== oldValue) {
        this.properties.enableRichText = newValue;
        // Clear rich text fields when disabling rich text
        if (newValue === "false") {
          this.properties.richTextFields = [];
        }
        // Refresh property pane to show/hide rich text fields checkboxes
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "enableExpandLookup" && newValue !== oldValue) {
        this.properties.enableExpandLookup = newValue;
        // Clear expand lookup fields when disabling expand lookup
        if (newValue === "false") {
          this.properties.expandLookupFields = [];
        }
        // Refresh property pane to show/hide expand lookup fields checkboxes
        this.context.propertyPane.refresh();
      }

      if (propertyPath === "richTextFields" && newValue !== oldValue) {
        this.properties.richTextFields = newValue;
      }

      if (propertyPath === "expandLookupFields" && newValue !== oldValue) {
        this.properties.expandLookupFields = newValue;
      }

      // Handle individual rich text field checkbox changes
      if (propertyPath.startsWith("richTextField_") && newValue !== oldValue) {
        const fieldKey = propertyPath.replace("richTextField_", "");
        const currentFields = this.properties.richTextFields || [];

        if (newValue) {
          // Add field if checked and not already in array
          if (!currentFields.includes(fieldKey)) {
            this.properties.richTextFields = [...currentFields, fieldKey];
          }
        } else {
          // Remove field if unchecked
          this.properties.richTextFields = currentFields.filter(f => f !== fieldKey);
        }
      }

      // Handle individual expand lookup field checkbox changes
      if (propertyPath.startsWith("expandLookupField_") && newValue !== oldValue) {
        const fieldKey = propertyPath.replace("expandLookupField_", "");
        const currentFields = this.properties.expandLookupFields || [];

        if (newValue) {
          // Add field if checked and not already in array
          if (!currentFields.includes(fieldKey)) {
            this.properties.expandLookupFields = [...currentFields, fieldKey];
          }
        } else {
          // Remove field if unchecked
          this.properties.expandLookupFields = currentFields.filter(f => f !== fieldKey);
        }
      }

      // Handle individual excluded Arabic numeral field checkbox changes
      if (propertyPath.startsWith("excludeArabicNumeralField_") && newValue !== oldValue) {
        const fieldKey = propertyPath.replace("excludeArabicNumeralField_", "");
        const currentFields = this.getExcludedArabicNumeralFields();

        // Prevent removing mandatory fields
        if (!newValue && this._mandatoryExcludedArabicNumeralFields.includes(fieldKey)) {
          this.properties.excludeFromArabicNumeralTranslation = Array.from(new Set([
            ...currentFields,
            ...this._mandatoryExcludedArabicNumeralFields
          ]));
          this.context.propertyPane.refresh();
          return;
        }

        if (newValue) {
          // Add field if checked and not already in array
          if (!currentFields.includes(fieldKey)) {
            this.properties.excludeFromArabicNumeralTranslation = [...currentFields, fieldKey];
          }
        } else {
          // Remove field if unchecked
          this.properties.excludeFromArabicNumeralTranslation = currentFields.filter(f => f !== fieldKey);
        }

        // Always keep mandatory fields
        this.properties.excludeFromArabicNumeralTranslation = Array.from(new Set([
          ...(this.properties.excludeFromArabicNumeralTranslation || []),
          ...this._mandatoryExcludedArabicNumeralFields
        ]));
      }

      this.context.propertyPane.refresh();
    } catch (err) {
      console.error("[DynamicListingWebPart] onPropertyPaneFieldChanged error", err);
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const mode = this.properties.policyHubMode;
    const policyMode = PropertyPaneDropdown("policyHubMode", {
      label: "Policy Hub page mode",
      selectedKey: mode || "",
      options: [
        { key: "", text: "Standard Dynamic Listing settings" },
        { key: "home", text: "Home" }, { key: "directory", text: "All Policies" },
        { key: "collection", text: "Collection landing page" }, { key: "reader", text: "Individual policy" },
        { key: "about", text: "About page" }, { key: "definitions", text: "About definitions" },
        { key: "questions", text: "Policy Q&A" },
        { key: "alignment", text: "Standards alignment" }
      ]
    });
    if (mode) {
      return { pages: [{ groups: [{ groupName: "Policy Hub", groupFields: [
        policyMode,
        PropertyPaneTextField("policyHubConfigPath", { label: "Site-relative configuration file", placeholder: "ExtensionCSS/policy-hub.json" }),
        ...(mode !== "collection" && mode !== "reader" ? [
          PropertyPaneTextField("webPartTitle", { label: "Title override" }),
          ...(mode !== "definitions" ? [PropertyPaneTextField("webPartSubTitle", { label: "Description override" })] : [])
        ] : []),
        ...(mode === "home" ? [PropertyPaneDropdown("policyRecentLimit", {
          label: "Recently effective documents",
          selectedKey: this.properties.policyRecentLimit || "7",
          options: ["5", "6", "7"].map(value => ({ key: value, text: value }))
        })] : []),
        ...(mode === "definitions" ? [PropertyPaneDropdown("policyDefinitionCategory", {
          label: "Definition category",
          selectedKey: this.properties.policyDefinitionCategory || "Document type",
          options: ["Document type", "Document status"].map(value => ({ key: value, text: value }))
        })] : []),
        ...(mode === "alignment" ? [PropertyPaneTextField("policyStandard", {
          label: "Default standard", placeholder: "ISO 37301:2021"
        })] : [])
      ] }] }] };
    }
    const readerToggle = PropertyPaneToggle("documentReader", { label: "Document library reader" });
    if (this.properties.documentReader) {
      return { pages: [{ groups: [{ groupName: "Document reader", groupFields: [
        policyMode, readerToggle,
        PropertyPaneDropdown("documentLibrary", { label: "Document library", options: this._documentLibraries }),
        PropertyPaneTextField("documentStatusField", { label: "Status column internal name", placeholder: "Status" }),
        PropertyPaneToggle("policyCollectionsHome", { label: "Collections home" }),
        PropertyPaneTextField("policyCollectionField", { label: "Policy Collection column internal name", placeholder: "Policy_x0020_Collection" }),
        PropertyPaneTextField("policyHomeUrl", { label: "Policy Hub home URL" }),
        PropertyPaneTextField("allPoliciesUrl", { label: "All Policies page URL" }),
        PropertyPaneTextField("documentRenditionField", { label: "PowerPoint PDF link column internal name", placeholder: "PdfRendition" })
      ] }] }] };
    }
    try {
      return {
        pages: [
          {
            header: { description: "Dynamic Listing WebPart Settings" },
            groups: [
              {
                groupName: "Section config",
                groupFields: [
                  policyMode, readerToggle,
                  PropertyPaneToggle("customHeader", { label: 'Custom Webpart Header?', checked: false }),
                  ...(this.properties.customHeader ?
                    [PropertyPaneTextField("headerTemplate", { label: "Header HTML Template", multiline: true, resizable: true })]
                    :
                    [PropertyPaneTextField("webPartTitle", { label: 'Section Title' }),
                    PropertyPaneTextField("webPartSubTitle", { label: 'Section subTitle' }),
                    PropertyPaneTextField("viewAllUrl", {
                      label: 'View All Url:',
                      description: 'Leave empty to read from Site Settings list'
                    }),
                    PropertyPaneTextField("viewAllUrlSiteSettingsKey", {
                      label: 'View All Url Site Settings Key:',
                      description: 'Key name in Site Settings list (e.g., "ViewAllUrl"). Used only if View All Url is empty.'
                    }),
                    PropertyPaneTextField("defaultViewAllText", { label: "Default View All Text" }),

                    PropertyPaneTextField("filterInUrl", {
                      label: "Filter Conditions In View all link",
                      multiline: true,
                      resizable: true,
                      description: `Write one condition per line :
                      {
                        item: "hello",
                        name: "name",
                        anotherParam: "value"
                      }
                      `
                    }),
                    ])

                ]
              },
              {
                groupName: "Data Source",
                groupFields: [
                  PropertyPaneDropdown("enableFetchSeparateFolders", {
                    label: "Quick Links / Separate Folders Mode?",
                    options: [
                      { key: "false", text: "No (Standard)" },
                      { key: "true", text: "Yes (Quick Links)" }
                    ]
                  }),
                  PropertyPaneTextField("siteRoot", {
                    label: "Site Root (leave empty for default '" + this.context.pageContext.site.absoluteUrl + "')"   //this.context.pageContext.site.absoluteUrl   || this.context.site.absoluteUrl
                  }),
                  ...(this.isSeparateFoldersModeEnabled()
                    ? [
                      PropertyFieldMultiSelect('separateFoldersLists', {
                        key: 'separateFoldersLists',
                        label: 'Select Folders / Lists',
                        options: this._listsDropdown.map(o => ({ key: String(o.key), text: o.text })),
                        selectedKeys: this.getSeparateFoldersSelectedKeys(),
                        onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                        properties: this.properties,
                        disabled: false
                      } as any),
                      PropertyPaneDropdown("separateFoldersFetchInternalItems", {
                        label: "Fetch Internal Items From Selected Lists?",
                        options: [
                          { key: "false", text: "No (Quick Links Cards Only)" },
                          { key: "true", text: "Yes (Items From All Selected Lists)" }
                        ]
                      }),
                      ...(this.properties.separateFoldersFetchInternalItems === "true"
                        ? [
                          PropertyPaneTextField("separateFoldersItemsPerList", {
                            label: "Total Items (All Selected Lists)",
                            description: "How many latest items to show in total across all selected lists (default: 5)."
                          }),
                          PropertyPaneDropdown("separateFoldersHideFolders", {
                            label: "Hide Folders From Results?",
                            options: [
                              { key: "false", text: "No (Show Folders & Files)" },
                              { key: "true", text: "Yes (Files / Items Only)" }
                            ]
                          })
                        ]
                        : []),
                      PropertyPaneDropdown("separateFoldersLinkBehavior", {
                        label: "When Clicking Item Link",
                        options: [
                          { key: "default", text: "Default (SharePoint decides)" },
                          { key: "open", text: "Open in Browser" },
                          { key: "download", text: "Force Download" }
                        ]
                      }),
                      PropertyPaneTextField("separateFoldersLinks", {
                        label: "Folder Links (one per line: FolderName|URL)",
                        multiline: true,
                        rows: 6,
                        resizable: true,
                        description: "The line order controls the displayed order of matching libraries. Example:\nCorporate|/sites/english/Lists/Corporate\nFacility|/sites/english/Lists/Facility"
                      }),
                    ]
                    : [
                      PropertyPaneDropdown("enableSingleList", {
                        label: "Items From One List?",
                        options: [
                          { key: "true", text: "Yes" },
                          { key: "false", text: "No" }
                        ]
                      }),
                      ...(this.properties.enableSingleList === "true"
                        ? [
                          PropertyPaneDropdown("lists", {
                            label: "Choose List",
                            options: this._listsDropdown
                          }),
                          PropertyPaneDropdown("enableGallery", {
                            label: "It is Photo Library?",
                            options: [
                              { key: "true", text: "Yes" },
                              { key: "false", text: "No" }
                            ]
                          }), PropertyPaneDropdown("isDocumentLibrary", {
                            label: "It is Document Library?",
                            options: [
                              { key: "true", text: "Yes" },
                              { key: "false", text: "No" }
                            ]
                          }),

                        ]
                        : [
                          PropertyPaneDropdown("tabsList", {
                            label: "Tabs List",
                            options: this._listsDropdown
                          }),
                          PropertyPaneDropdown("tabsField", {
                            label: "Tabs Field",
                            options: this._tabsFieldsDropdown
                          }),
                          PropertyPaneDropdown("itemsList", {
                            label: "Items List",
                            options: this._listsDropdown
                          }),
                          PropertyPaneDropdown("lookupField", {
                            label: "Lookup Field",
                            options: this._lookupFieldsDropdown
                          }),

                          PropertyPaneDropdown("scrollMode", {
                            label: "Scoll Tabs Mode?",
                            options: [
                              { key: "true", text: "Yes" },
                              { key: "false", text: "No" }
                            ]
                          }),
                        ]),
                      PropertyPaneDropdown("viewName", {
                        label: "Select View",
                        options: this._viewsDropdown
                      }),

                      PropertyPaneTextField("itemsToDisplay", {
                        label: "Number of items to display",
                        description: "Enter how many items you want to show (e.g. 3)",
                      })
                    ])
                ]
              },
              {
                groupName: "Templates & Styling",
                groupFields: [
                  PropertyPaneTextField("rowTemplate", { label: "Row HTML Template", multiline: true, resizable: true }),
                  PropertyPaneTextField("htmlTemplate", { label: "Item HTML Template", multiline: true, resizable: true }),
                  PropertyPaneTextField("otherConditonTemplate", { label: "Condition  Item HTML Template", multiline: true, resizable: true }),
                  PropertyPaneTextField("matchedItemsLimit", {
                    label: "Maximum items for matching condition",
                    description: "Caps items rendered with the Item HTML Template. Leave blank or enter 0 for no extra limit."
                  }),
                  PropertyPaneTextField("unmatchedItemsLimit", {
                    label: "Maximum items for non-matching condition",
                    description: "Caps items rendered with the Condition Item HTML Template. Leave blank or enter 0 for no extra limit."
                  }),
                  PropertyPaneTextField("noItemsHtml", {
                    label: "No Items HTML",
                    multiline: true,
                    resizable: true,
                    description: "HTML to display when no items are found"
                  }),
                  PropertyPaneTextField("defaultFieldText", { label: "Default Text for Empty Fields" }),
                  PropertyPaneDropdown("enableExpandLookup", {
                    label: "Use Lookup Fields in Template?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: "false"
                  }),
                  ...(this.properties.enableExpandLookup === "true" ? [
                    ...this.getExpandLookupCheckboxFields()
                  ] : []),
                  PropertyPaneDropdown("enableBlankTarget", {
                    label: "is the template use external links?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: "false"
                  }),
                  ...(this.properties.enableBlankTarget === "true" ? [
                    PropertyPaneDropdown("blankTargetField", {
                      label: "Choose external link Field option",
                      options: this._orderByFieldsDropdown
                    }),
                  ] : []),
                  PropertyPaneTextField("customCss", { label: "Custom CSS", multiline: true, resizable: true }),
                  PropertyPaneTextField("customScript", { label: "Custom JS", multiline: true, resizable: true }),
                  PropertyPaneTextField("arabicFieldAliasesJson", {
                    label: "Arabic Field Aliases (JSON)",
                    multiline: true,
                    resizable: true,
                    description: "Map clean field tokens to Arabic internal names. Example: {\"JobTitle\":\"Job_x0020_Title_x003a__x0020_Ara\" }"
                  }),

                ]
              },
              {
                groupName: "Rich Text Settings",
                groupFields: [
                  PropertyPaneDropdown("enableRichText", {
                    label: "Enable Rich Text",
                    options: [
                      { key: "false", text: "No (Default - Strip HTML)" },
                      { key: "true", text: "Yes (Preserve HTML formatting)" }
                    ],
                    selectedKey: "false"
                  }),
                  ...(this.properties.enableRichText === "true" ? [
                    ...this.getRichTextCheckboxFields()
                  ] : [])
                ]
              },
              {
                groupName: "Arabic Numeral Translation",
                groupFields: [
                  PropertyPaneTextField("excludeFromArabicNumeralTranslation", {
                    label: "Fields to Exclude (Read-only - Use checkboxes below)",
                    description: "Select fields below to exclude from Arabic numeral translation. ID, CustomID, and AnnouncementSystemID are checked by default.",
                    disabled: true,
                    value: this.getExcludedArabicNumeralFields().join(',')
                  }),
                  ...this.getExcludedArabicNumeralCheckboxFields()
                ]
              },
              {
                groupName: "Social Settings",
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
              },
              {
                groupName: "Pagination",
                groupFields: [
                  PropertyPaneDropdown("enablePagination", {
                    label: "Enable Pagination",
                    options: [
                      { key: "true", text: "Yes" },
                      { key: "false", text: "No" }
                    ]
                  }),
                  PropertyPaneTextField("itemsPerPage", {
                    label: "Items per page",
                    description: "Number of items to display on each page",
                  })
                ]
              },
              {
                groupName: "Date Settings",
                groupFields: [
                  PropertyPaneDropdown("dateFormat", {
                    label: "Date Format",
                    options: [
                      { key: "dd-MM-yyyy", text: "DD-MM-YYYY" },
                      { key: "MM/dd/yyyy", text: "MM/DD/YYYY" },
                      { key: "yyyy-MM-dd", text: "YYYY-MM-DD" },
                      { key: "dd-MON-YYYY", text: "dd-MONTH-YYYY" },
                      { key: "MMM d, yyyy", text: "Dec 1, 2025" },
                      { key: "dd-MMM-yyyy hh:mm a", text: "26 Nov 2024 12:45 PM" }

                    ]
                  }),
                  PropertyPaneDropdown("dateField", {
                    label: "Choose Date filter Field",
                    options: this._orderByFieldsDropdown
                  }),
                  PropertyPaneDropdown("EnableDateFilter", {
                    label: "Allow Date Filter?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" },

                    ]
                  }),
                  ...(this.properties.EnableDateFilter === "true" ? [
                    PropertyFieldMultiSelect('MultiDateFilter', {
                      key: 'MultiDateFilter',
                      label: 'Select Date Fields to Filter',
                      options: this._dateFieldsDropdown,
                      selectedKeys: this.properties.MultiDateFilter || [],
                      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                      properties: this.properties,
                      disabled: false
                    } as any),
                    PropertyPaneTextField("dateFilterTargetDiv", {
                      label: "Date Filter Target Div ID (Optional)",
                      description: "Specify a div ID to render the date filter outside the default position"
                    }),
                    PropertyPaneDropdown("renderDateFilterWithItems", {
                      label: "Show Date Filter Inside Items?",
                      options: [
                        { key: "false", text: "No" },
                        { key: "true", text: "Yes" }
                      ],
                      selectedKey: this.properties.renderDateFilterWithItems || "false"
                    })
                  ] : []),


                ]
              },
              {
                groupName: "Server Date Filter",
                groupFields: [
                  PropertyPaneDropdown("enableServerDateFilter", {
                    label: "Enable Server-side Date Filter",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: this.properties.enableServerDateFilter || "false"
                  }),
                  PropertyPaneDropdown("serverDateField", {
                    label: "Server Date Field",
                    options: this._dateFieldsDropdown
                  }),
                  PropertyPaneTextField("periodDaysManual", {
                    label: "Manual Period (days)",
                    description: "Overrides SiteSettings when provided",
                  }),
                  PropertyPaneTextField("siteSettingsKey", {
                    label: "SiteSettings Key",
                    description: "Defaults to NewJoinerPeriod",
                  }),
                ]
              },
              {
                groupName: "Sorting",
                groupFields: [
                  PropertyPaneDropdown("orderByField", {
                    label: "Order By Field",
                    options: this._orderByFieldsDropdown
                  }),
                  PropertyPaneDropdown("orderByAsc", {
                    label: "Sort Direction",
                    options: [
                      { key: "true", text: "Ascending" },
                      { key: "false", text: "Descending" }
                    ]
                  })
                ]
              },
              {
                groupName: "Search",
                groupFields: [
                  PropertyPaneDropdown("AllowSearch", {
                    label: "Allow Search?",
                    options: [
                      { key: "true", text: "Yes" },
                      { key: "false", text: "No" }
                    ]
                  }),
                  PropertyPaneTextField("searchTargetDiv", {
                    label: "Search Target Div ID (Optional)",
                    description: "Leave empty to show search inline, or enter a div ID (e.g., 'search-container') to render search in your custom HTML template",
                    placeholder: "search-container"
                  }),
                  PropertyPaneDropdown("searchVariant", {
                    label: "Search Style Variant",
                    options: [
                      { key: "default", text: "Default" },
                      { key: "compact", text: "Compact" },
                      { key: "large", text: "Large" }
                    ],
                    selectedKey: "default"
                  }),
                  PropertyPaneTextField("searchPlaceholder", {
                    label: "Search Placeholder (Optional)",
                    description: "Override the search box placeholder text. Leave empty to use the default ('Search For...' / 'ابحث عن...').",
                    placeholder: "Search For..."
                  }),

                  PropertyPaneDropdown("enableSearchRedirect", {
                    label: "Redirect Mode?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: this.properties.enableSearchRedirect || "false"
                  }),
                  ...(this.properties.enableSearchRedirect === "true" ? [
                    PropertyPaneTextField("searchRedirectUrl", {
                      label: "Redirect Page URL",
                      description: "Optional. When Redirect Mode is enabled, the search term is appended as '?q=<term>' and sent to this page. Relative paths are resolved from the current page; root-relative paths start at the site domain. The target page can host the same webpart to read the query and pre-fill the search box.",
                      placeholder: "/sites/english/SitePages/SearchResults.aspx"
                    })
                  ] : []),

                  PropertyPaneDropdown("enableSearchDateFilter", {
                    label: "Enable date filter with search?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: this.properties.enableSearchDateFilter || "false"
                  }),
                  ...(this.properties.enableSearchDateFilter === "true" ? [
                    PropertyFieldMultiSelect('searchDateFilterFields', {
                      key: 'searchDateFilterFields',
                      label: 'Date fields for Year / Month dropdowns',
                      options: this._dateFieldsDropdown,
                      selectedKeys: this.properties.searchDateFilterFields || [],
                      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                      properties: this.properties,
                      disabled: false
                    } as any)
                  ] : []),

                  PropertyPaneButton("resetSearchBtn", {
                    text: "Reset Search",
                    buttonType: 2,
                    onClick: () => { this.render(); }
                  })
                ]
              },
              {
                groupName: "Filters",
                groupFields: [
                  PropertyPaneDropdown("enableFilterLookup", {
                    label: "Enable Lookup Filter?",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: this.properties.enableFilterLookup || "false"
                  }),
                  ...(this.properties.enableFilterLookup === "true" ? [
                    PropertyPaneToggle("useFiltersSidebarLayout", {
                      label: "Use Filters Sidebar Layout?",
                      checked: this.properties.useFiltersSidebarLayout || false
                    }),
                    PropertyFieldMultiSelect('lookupSourceLists', {
                      key: 'lookupSourceLists',
                      label: 'Select Lookup Source Lists (Same Order)',
                      options: this._listsDropdown,
                      selectedKeys: this.properties.lookupSourceLists || [],
                      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                      properties: this.properties,
                      disabled: false
                    } as any),
                    PropertyFieldMultiSelect('lookupFieldFilters', {
                      key: 'lookupFieldFilters',
                      label: 'Select Lookup Fields to Filter',
                      options: this._lookupFieldsDropdown,
                      selectedKeys: this.properties.lookupFieldFilters || [],
                      onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                      properties: this.properties,
                      disabled: false
                    } as any),
                    PropertyPaneDropdown("manyDropDownInOne", {
                      label: "Checkboxes template Dropdown?",
                      options: [
                        { key: "false", text: "No" },
                        { key: "true", text: "Yes" }
                      ],
                      selectedKey: this.properties.enableFilterLookup || "false"
                    })] : []),


                  PropertyPaneTextField("filterConditions", {
                    label: "Filter Conditions",
                    multiline: true,
                    resizable: true,
                    description: `Write one condition per line:
                      Status=Active
                      Status!=Active
                      Created>2024-09-01
                      Price between 100,500
                      Title contains Report
                      Title not contains Report
                      UserID = {{CurrentUserId.userName}} (or {{CurrentUserId}})`
                  }),
                  PropertyPaneTextField("filterAdditionalConditions2", {
                    label: "Filter Conditions for Items Additional",
                    multiline: true,
                    resizable: true,
                    description: `Write one condition per line:
                      Status=Active
                      Status!=Active
                      Created>2024-09-01
                      Price between 100,500
                      Title contains Report
                      Title not contains Report
                      UserID = {{CurrentUserId.userName}} (or {{CurrentUserId}})`
                  }),
                  PropertyPaneDropdown("filterOperator", {
                    label: "Combine Conditions With",
                    options: [
                      { key: "AND", text: "AND" },
                      { key: "OR", text: "OR" }
                    ]
                  }),
                  PropertyPaneButton("resetFiltersBtn", {
                    text: "Reset Filters",
                    buttonType: 1, // Primary
                    onClick: () => {
                      this.properties.filterConditions = "";
                      this.properties.filterAdditionalConditions2 = "";
                      this.properties.filterOperator = "AND";
                      this.context.propertyPane.refresh();
                      this.render();
                    }
                  }),
                ]
              },

              {
                groupName: "Carousel Settings",
                groupFields: [
                  PropertyPaneDropdown("enableCarousel", {
                    label: "Enable Carousel",
                    options: [
                      { key: "false", text: "No" },
                      { key: "true", text: "Yes" }
                    ],
                    selectedKey: this.properties.enableCarousel || "false"
                  }),
                  ...(this.properties.enableCarousel === "true" ? [
                    PropertyPaneDropdown("carouselAutoPlay", {
                      label: "Auto Play",
                      options: [
                        { key: "true", text: "Yes" },
                        { key: "false", text: "No" }
                      ],
                      selectedKey: this.properties.carouselAutoPlay || "false"
                    }),
                    PropertyPaneTextField("carouselInterval", {
                      label: "Auto Play Interval (ms)",
                      description: "Default 3000",
                      value: this.properties.carouselInterval || "3000"
                    }),
                    PropertyPaneTextField("carouselItemsToShow", {
                      label: "Items to Show",
                      description: "Default 1",
                      value: this.properties.carouselItemsToShow || "1"
                    }),
                    PropertyPaneTextField("carouselResponsive", {
                      label: "Responsive Items (JSON)",
                      description: "Example: {\"0\":{\"items\":1},\"600\":{\"items\":2},\"1200\":{\"items\":5}}",
                      value: (this.properties as any).carouselResponsive || ""
                    }),
                    PropertyPaneTextField("carouselItemsToScroll", {
                      label: "Items to Scroll",
                      description: "Default 1",
                      value: this.properties.carouselItemsToScroll || "1"
                    }),
                    PropertyPaneDropdown("carouselShowArrows", {
                      label: "Show Arrows",
                      options: [
                        { key: "true", text: "Yes" },
                        { key: "false", text: "No" }
                      ],
                      selectedKey: this.properties.carouselShowArrows || "true"
                    }),
                    PropertyPaneTextField("carouselArrowsTargetSelector", {
                      label: "Arrows Target Selector",
                      description: "Optional. Example: .news-arrows-host (arrows will be moved inside this element)",
                      value: (this.properties as any).carouselArrowsTargetSelector || ""
                    }),
                    PropertyPaneDropdown("carouselShowDots", {
                      label: "Show Dots",
                      options: [
                        { key: "true", text: "Yes" },
                        { key: "false", text: "No" }
                      ],
                      selectedKey: this.properties.carouselShowDots || "false"
                    }),
                    PropertyPaneTextField("carouselDotsTargetSelector", {
                      label: "Dots Target Selector",
                      description: "Optional. Example: .news-dots-host (dots will be moved inside this element)",
                      value: (this.properties as any).carouselDotsTargetSelector || ""
                    }),


                    PropertyPaneDropdown("carouselInfiniteLoop", {
                      label: "Infinite Loop",
                      options: [
                        { key: "true", text: "Yes" },
                        { key: "false", text: "No" }
                      ],
                      selectedKey: this.properties.carouselInfiniteLoop || "true"
                    }),
                    PropertyPaneDropdown("carouselPauseOnHover", {
                      label: "Pause on Hover",
                      options: [
                        { key: "true", text: "Yes" },
                        { key: "false", text: "No" }
                      ],
                      selectedKey: this.properties.carouselPauseOnHover || "true"
                    }),
                    PropertyPaneTextField("carouselTransitionSpeed", {
                      label: "Transition Speed (ms)",
                      description: "Default 500",
                      value: this.properties.carouselTransitionSpeed || "500"
                    })
                  ] : [])
                ]
              }
            ]
          }
        ]
      };
    } catch (err: unknown) {
      console.error("[DynamicListingWebPart] getPropertyPaneConfiguration error", err);
      return {
        pages: [
          {
            header: { description: "Dynamic Listing WebPart Settings" },
            groups: [
              {
                groupName: "Error",
                groupFields: [
                  PropertyPaneTextField("__propertyPaneError", {
                    label: "Property Pane Error",
                    value: "An error occurred while building the property pane. Check console logs.",
                    disabled: true
                  })
                ]
              }
            ]
          }
        ]
      };
    }
  }

}
