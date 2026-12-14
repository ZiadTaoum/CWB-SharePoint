import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneToggle,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as React from 'react';
import * as ReactDom from 'react-dom';

import DahcQuickLinks from './components/DahcQuickLinks';
import type { IQuickLinksProps as ComponentProps } from './components/IDahcQuickLinksProps';

import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

// Web part props mirror the component props (single source of truth)
export type IQuickLinksWebPartProps = ComponentProps;

export default class QuickLinksWebPartWebPart
  extends BaseClientSideWebPart<IQuickLinksWebPartProps> {

  private _sp!: SPFI; // built once in onInit
  private _viewsDropdown: IPropertyPaneDropdownOption[] = [];

  /**
   * Get the English site URL based on current site depth
   * - If on /English or /Arabic → read from /English
   * - If on /English/{subsite} or /Arabic/{subsite} → read from /English/{subsite}
   */
  private getEnglishSiteUrl(): string {
    const currentUrl = this.context.pageContext.web.absoluteUrl;
    
    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);
      
      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg => 
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );
      
      if (langIndex === -1) {
        // No language segment found, fallback to root + /English
        return `${url.origin}/${pathSegments.slice(0, 2).join('/')}/English`;
      }
      
      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';
      
      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[QuickLinks WebPart] Error parsing URL:', error);
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }

  public async onInit(): Promise<void> {
    await super.onInit();
    // Build PnP sp bound to the English web
    const englishSiteUrl = this.getEnglishSiteUrl();
    this._sp = spfi(englishSiteUrl).using(SPFx(this.context));
  }

  public render(): void {
    // Pass the current web URL (not necessarily English) - component will handle URL parsing
    const currentSiteUrl = this.context.pageContext.web.absoluteUrl;

    const listName =
      (this.properties.listName && this.properties.listName.trim()) || 'Quick Links';

    const element: React.ReactElement<ComponentProps> = React.createElement(DahcQuickLinks, {
      // ---- existing props your component expects ----
      context:this.context,
      siteUrl: currentSiteUrl,
      listName,
      disablePagination: this.properties.disablePagination ?? false,
      useSecondDesign: this.properties.useSecondDesign ?? false,
      pageSize: this.properties.pageSize ?? 20,
      viewAllUrl: this.properties.viewAllUrl ?? '#',
      showFavorites: this.properties.showFavorites ?? true,
      enableShowFilter: this.properties.enableShowFilter ?? true,
      enableCarousel: this.properties.enableCarousel ?? false,
      carouselItemsPerPage: this.properties.carouselItemsPerPage ?? 8,
      carouselTotalItems: this.properties.carouselTotalItems ?? 0,
      carouselAutoRotate: this.properties.carouselAutoRotate ?? false,
      carouselInterval: this.properties.carouselInterval ?? 3,
      viewName: this.properties.viewName,
      noItemsHtml: this.properties.noItemsHtml,

      // ---- NEW: pass SPFI + display name for the logger ----
      sp: this._sp,
      currentUserDisplayName: this.context.pageContext.user.displayName
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /** PropertyPane: Load views when configuration starts */
  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    const listName = (this.properties.listName && this.properties.listName.trim()) || 'Quick Links';
    
    await this.loadViews(listName);
    this.context.propertyPane.refresh();
  }

  /** Load available views from the list */
  private async loadViews(listName: string): Promise<void> {
    if (!listName || listName.trim() === '') {
      
      this._viewsDropdown = [];
      return;
    }
    try {
      
      
      // Use the existing _sp instance which is already bound to the English site
      if (!this._sp) {
        const englishSiteUrl = this.getEnglishSiteUrl();
        this._sp = spfi(englishSiteUrl).using(SPFx(this.context));
      }
      
      const list = this._sp.web.lists.getByTitle(listName.trim());
      const views = await list.views.select("Title")();
      
      
      this._viewsDropdown = views.map(v => ({ key: v.Title, text: v.Title }));
      
      if (this._viewsDropdown.length === 0) {
        console.warn('[QuickLinks] No views found for list:', listName);
      } else {
        
      }
    } catch (err: unknown) {
      const error = err as { message?: string; status?: number; statusText?: string; stack?: string };
      console.error('[QuickLinks] Error loading views:', err);
      console.error('[QuickLinks] Error details:', {
        message: error?.message,
        status: error?.status,
        statusText: error?.statusText,
        stack: error?.stack
      });
      this._viewsDropdown = [];
    }
  }

  /** Handle property pane field changes to reload views when list changes */
  protected async onPropertyPaneFieldChanged(propertyPath: string, oldValue: unknown, newValue: unknown): Promise<void> {
    if (propertyPath === "listName" && newValue !== oldValue) {
      const listName = typeof newValue === 'string' ? newValue : String(newValue || '');
      
      this.properties.listName = listName;
      await this.loadViews(listName);
      // Clear viewName when list changes
      this.properties.viewName = "";
      this.context.propertyPane.refresh();
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Quick Links settings' },
        groups: [{
          groupName: 'Display',
          groupFields: [
            PropertyPaneToggle('useSecondDesign', {
              label: 'Show second design',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('showFavorites', {
              label: 'Show favorites (heart icon)',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('enableShowFilter', {
              label: 'Filter by Show field (only show items where Show=true)',
              onText: 'On',
              offText: 'Off'
            }),
            PropertyPaneToggle('disablePagination', {
              label: 'Disable pagination',
              onText: 'Disabled',
              offText: 'Enabled'
            }),
            PropertyPaneSlider('pageSize', {
              label: 'Items per page',
              min: 4, max: 40, step: 2,
              value: 20,
              disabled: this.properties.disablePagination === true
            }),
            PropertyPaneToggle('enableCarousel', {
              label: 'Enable carousel mode (dot navigation)',
              onText: 'On',
              offText: 'Off',
              disabled: this.properties.disablePagination === true
            }),
            PropertyPaneSlider('carouselItemsPerPage', {
              label: 'Carousel items per page',
              min: 4, max: 20, step: 1,
              value: 8,
              disabled: this.properties.disablePagination === true || this.properties.enableCarousel !== true
            }),
            PropertyPaneSlider('carouselTotalItems', {
              label: 'Carousel total items (0 = all items)',
              min: 0, max: 100, step: 1,
              value: 0,
              disabled: this.properties.disablePagination === true || this.properties.enableCarousel !== true
            }),
            PropertyPaneToggle('carouselAutoRotate', {
              label: 'Auto-rotate carousel',
              onText: 'On',
              offText: 'Off',
              disabled: this.properties.disablePagination === true || this.properties.enableCarousel !== true
            }),
            PropertyPaneSlider('carouselInterval', {
              label: 'Auto-rotation interval (seconds)',
              min: 2, max: 10, step: 1,
              value: 3,
              disabled: this.properties.disablePagination === true || 
                        this.properties.enableCarousel !== true || 
                        this.properties.carouselAutoRotate !== true
            }),
            PropertyPaneTextField('listName', {
              label: 'List Name',
              description: 'The list to read from on the /English site',
              value: this.properties.listName || 'Quick Links'
            }),
            PropertyPaneDropdown('viewName', {
              label: 'Select View',
              options: this._viewsDropdown.length > 0 
                ? this._viewsDropdown 
                : [{ key: '', text: this._viewsDropdown.length === 0 && this.properties.listName ? 'Loading views...' : 'No views available - select a list first' }],
              selectedKey: this.properties.viewName,
              disabled: this._viewsDropdown.length === 0
            }),
            PropertyPaneTextField('viewAllUrl', {
              label: '"View All" URL (second design)'
            }),
            PropertyPaneTextField('noItemsHtml', {
              label: 'No Items HTML',
              multiline: true,
              resizable: true,
              description: 'HTML to display when no items are found (spans the full grid width)'
            })
          ]
        }]
      }]
    };
  }
}
