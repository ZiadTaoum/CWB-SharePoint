import { WebPartContext } from "@microsoft/sp-webpart-base";


export interface IMyInformationProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  leaverRequestUrl?: string;
}
