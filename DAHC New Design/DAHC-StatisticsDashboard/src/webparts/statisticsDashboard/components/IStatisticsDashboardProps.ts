import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IStatisticsDashboardProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  
  dataSourcesJson?: string;
  customTemplate?: string;
  customCss?: string;
  chartsConfigJson?: string;
  filtersConfigJson?: string;
  siteRoot?: string;
  refreshInterval?: number;
}
