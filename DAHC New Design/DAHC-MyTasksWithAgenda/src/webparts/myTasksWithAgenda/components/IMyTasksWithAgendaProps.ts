import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';


export interface IMyTasksWithAgendaProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  myTasksListName: string;
  agendaListName: string;
  myTasksFilterConditions?: string;
  agendaFilterConditions?: string;
  myTasksViewAllLink?: string;
  agendaViewAllLink?: string;
  noTasksHtml?: string;
  noAgendaHtml?: string;
  overrideEmail?: string;
  ivantiTasksUserName?: string;
  hideCompletedTasks?: boolean;
  spHttpClient: SPHttpClient;
  siteUrl: string;
}
