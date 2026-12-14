import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IDahcStaticticsProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  customCss: string;
  searchVariant?: 'default' | 'compact' | 'large';
  isArabic: boolean;
  customSurveyPageLink: string;
}
