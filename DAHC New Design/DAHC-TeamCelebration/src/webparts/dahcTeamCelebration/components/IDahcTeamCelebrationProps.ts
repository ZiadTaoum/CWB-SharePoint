import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IDahcTeamCelebrationProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  siteRoot?: string;
  context: WebPartContext;
  pageSize?: number;
  enablePagination?: boolean;
  customCss?: string;
  employeeEmail?: string;
}
