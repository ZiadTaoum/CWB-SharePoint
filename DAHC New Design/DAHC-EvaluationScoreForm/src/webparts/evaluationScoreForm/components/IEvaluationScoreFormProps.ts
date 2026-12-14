import { SPHttpClient } from '@microsoft/sp-http';

export interface IEvaluationScoreFormProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  headerHtml: string;
  bodyHtml: string;
  footerHtml: string;
  customCss: string;
  customJs: string;
  spHttpClient: SPHttpClient;
  siteUrl: string;
}
