import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IDahcContactusProps {
  context: WebPartContext;
  description: string;
  isDarkTheme: boolean;
  notificationEmail?: string;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  MapUrl:string;
  showCaptcha: boolean;
}
