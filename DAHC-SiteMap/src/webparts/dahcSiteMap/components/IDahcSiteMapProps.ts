import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IDahcSiteMapProps {
  siteRoot: string;
  context: WebPartContext;
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  showNavigation: boolean;
  showPages: boolean;
  hideEmptyLinks: boolean;
  sortByOrder: boolean;
  hasTeamsContext: boolean;
  userDisplayName: string;
  CustomHeader: string;
  customCss: string;
}
