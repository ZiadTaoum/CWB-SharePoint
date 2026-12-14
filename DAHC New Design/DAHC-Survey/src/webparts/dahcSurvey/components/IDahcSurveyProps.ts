export interface IDahcSurveyProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  surveyListName: string;
  webpartTitle: string;
  context: any;
  sp: any;
}

export interface ISurveyQuestion {
  id: string;
  title: string;
  choices: string[];
  results: { [key: string]: number };
  type: string;
}

export interface ISurveyResultsState {
  questions: ISurveyQuestion[];
  loading: boolean;
  error: string | null;
  surveyTitle: string;
}
