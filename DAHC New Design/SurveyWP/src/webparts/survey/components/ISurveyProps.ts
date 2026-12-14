import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ISurveyProps {
  description: string;
  selectedList?: string;
  questionsPerPage?: number;
  context: WebPartContext;
  languageMode?: 'en' | 'both'; // <- add `?` here

}