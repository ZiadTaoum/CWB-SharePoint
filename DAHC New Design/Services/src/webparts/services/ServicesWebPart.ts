import * as React from "react";
import * as ReactDom from "react-dom";
import { Version } from "@microsoft/sp-core-library";
import { IPropertyPaneConfiguration } from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";

import Services from "./components/Services";
import { IServicesProps } from "./components/IServicesProps";

export interface IServicesWebPartProps {}

export default class ServicesWebPart extends BaseClientSideWebPart<IServicesWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IServicesProps> = React.createElement(Services, {
      siteUrl: this.context.pageContext.web.absoluteUrl,
      context: this.context
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: []
    };
  }
}
