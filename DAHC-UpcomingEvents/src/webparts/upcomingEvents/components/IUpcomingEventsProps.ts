import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';

export interface IUpcomingEventsProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  userDisplayName: string;
  context: WebPartContext; // ✅ Add context property
  spHttpClient: SPHttpClient; // Add spHttpClient to the interface

}
