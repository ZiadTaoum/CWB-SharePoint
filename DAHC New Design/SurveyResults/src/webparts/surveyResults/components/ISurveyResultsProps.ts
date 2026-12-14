import { WebPartContext } from "@microsoft/sp-webpart-base";


export interface ISurveyResultsProps {
  description: string;
  selectedList?: string ;
  questionsPerPage?: number;
  context: WebPartContext;
  languageMode?: 'en' | 'both'; 
}
