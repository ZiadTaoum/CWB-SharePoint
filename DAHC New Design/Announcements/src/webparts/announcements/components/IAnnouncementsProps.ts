import { SPHttpClient } from '@microsoft/sp-http';

import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IAnnouncementsProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;

    siteUrl: string;
  spHttpClient: SPHttpClient;
    context: WebPartContext; // ✅ add this line

  userDisplayName: string;
}
