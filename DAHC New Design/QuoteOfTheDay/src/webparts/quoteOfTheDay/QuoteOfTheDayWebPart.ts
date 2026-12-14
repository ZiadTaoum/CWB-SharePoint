import { Version } from "@microsoft/sp-core-library";
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  // IPropertyPaneDropdownOption
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";

import * as React from "react";
import * as ReactDom from "react-dom";
import QuoteOfTheDay from "./components/QuoteOfTheDay";
import { IQuoteOfTheDayProps } from "./components/IQuoteOfTheDayProps";

// import { spfi } from "@pnp/sp";
// import { SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";

export interface IQuoteOfTheDayWebPartProps {
  language: "en" | "ar";
  // listName: string;
}

export default class QuoteOfTheDayWebPart extends BaseClientSideWebPart<IQuoteOfTheDayWebPartProps> {

  public render(): void {
    // const listName = this.properties.language === "ar" ? "ArabicQuotesList" : "EnglishQuotesList"; // Replace with real list names

    const element: React.ReactElement<IQuoteOfTheDayProps> = React.createElement(
      QuoteOfTheDay,
      {
        context: this.context,
        language: this.properties.language,
        // listName: listName
      }
    );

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
      pages: [
        {
          header: { description: "Quote Language" },
          groups: [
            {
              groupName: "Settings",
              groupFields: [
                PropertyPaneDropdown("language", {
                  label: "Language",
                  options: [
                    { key: "en", text: "English" },
                    { key: "ar", text: "Arabic" }
                  ],
                  selectedKey: this.properties.language
                })
              ]
            }
          ]
        }
      ]
    };
  }
}