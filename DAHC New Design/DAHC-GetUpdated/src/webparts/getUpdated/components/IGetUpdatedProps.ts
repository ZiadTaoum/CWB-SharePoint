import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IGetUpdatedProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  spHttpClient: SPHttpClient;
  siteUrl: string;
  eventsViewAllUrl: string;
  newsViewAllUrl: string;
  announcementsViewAllUrl: string;
  newsFilterConditions: string;
  eventsFilterConditions: string;
  announcementsFilterConditions: string;
  noEventsFoundHtml: string;
  noNewsFoundHtml: string;
  noAnnouncementsFoundHtml: string;
  noUpdatesFoundHtml: string;
  context: WebPartContext;
}
