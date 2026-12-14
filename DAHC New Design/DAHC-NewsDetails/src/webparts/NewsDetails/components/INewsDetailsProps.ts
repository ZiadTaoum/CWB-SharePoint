import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface INewsDetailsProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  spHttpClient: SPHttpClient;
  siteUrl: string;
  context: WebPartContext;
  // optional language flag for the details component ('en' | 'ar')
  language?: 'en' | 'ar';
}

export interface INewsDetailsState {
  newsItem: INewsItem | null;
  loading: boolean;
  error: string | null;
}

export interface INewsItem {
  ID: number;
  Title: string;
  Arabic_Title: string;
  Description: string;
  Arabic_Description: string;
  Date: string;
  ImagePath?: string;
  LikesCount: number;
  CommentsCount: number;
}
