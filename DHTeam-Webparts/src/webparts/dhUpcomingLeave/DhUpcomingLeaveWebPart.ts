import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-webpart-base';

import DhUpcomingLeave from './components/DhUpcomingLeave';
import { IDhUpcomingLeaveProps } from './components/IDhUpcomingLeaveProps';

export interface IDhUpcomingLeaveWebPartProps {
  applyUrl: string;
  titleEn: string;
  titleAr: string;
  allLeavesEnUrl: string;
  allLeavesArUrl: string;
}

export default class DhUpcomingLeaveWebPart
  extends BaseClientSideWebPart<IDhUpcomingLeaveWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IDhUpcomingLeaveProps> = React.createElement(
      DhUpcomingLeave,
      {
        context: this.context,
        applyUrl: this.properties.applyUrl,
        titleEn: this.properties.titleEn,
        titleAr: this.properties.titleAr,
        allLeavesEnUrl: this.properties.allLeavesEnUrl,
        allLeavesArUrl: this.properties.allLeavesArUrl
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Upcoming Leaves Settings" },
          groups: [
            {
              groupFields: [
                PropertyPaneTextField("applyUrl", {
                  label: "Apply Leave URL"
                }),
                PropertyPaneTextField("titleEn", {
                  label: "English Title",
                  placeholder: "Upcoming Leaves"
                }),
                PropertyPaneTextField("titleAr", {
                  label: "Arabic Title",
                  placeholder: "الإجازات القادمة"
                }),
                PropertyPaneTextField("allLeavesEnUrl", {
                  label: "English - All Upcoming Leaves URL"
                }),
                PropertyPaneTextField("allLeavesArUrl", {
                  label: "Arabic - All Upcoming Leaves URL"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
