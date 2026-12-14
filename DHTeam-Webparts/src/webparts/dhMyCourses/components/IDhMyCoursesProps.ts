import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient } from '@microsoft/sp-http';

export interface IDahcMyCoursesProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  noItemsHtml: string;
  BaseCoursesUrl?: string;
  siteUrl: string;
  viewAllUrl?: string;
  Email?: string;
  pageSize?: number;
  enablePagination?: boolean;
  pageNumber?: number;
  spHttpClient: SPHttpClient;
}