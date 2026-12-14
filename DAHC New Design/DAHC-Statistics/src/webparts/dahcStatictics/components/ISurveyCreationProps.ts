import { SPHttpClient } from '@microsoft/sp-http';
import { PageContext } from '@microsoft/sp-page-context';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import type { ISurveyQuestion } from './SurveyQuestion';

export interface ISurveyCreationProps {
  showOnHomepage: boolean;
  surveyName: string;
  surveyDescription: string;
  quickLaunchEnabled: boolean;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  spHttpClient: SPHttpClient;
  pageContext: PageContext;
  surveyPoints: number;
  surveyShownOnHomepage: boolean;
  isExternal: boolean;
  surveyOrder: number;
  externalLink: string;
  customSurveyPageLink: string;
  arabicSurveyTitle: string;
  surveyExpiryDate: string;
  context: WebPartContext;
  isEditMode?: boolean;
  latestSurveyItemId?: string;
  surveyListId?: string;
  surveyQuestions?: ISurveyQuestion[];
  itemSource?: string;
  surveyDisplayLink?: string;
  isReadOnly?: boolean;
  hasSurveyResponses?: boolean;
  onSaveSuccess?: () => void;
}
