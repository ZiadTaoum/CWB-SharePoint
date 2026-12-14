import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';


export interface INewsItem {
  ID: number;
  Title: string;
  Arabic_Title: string;
  Description: string;
  Arabic_Description: string;
  Date: string;
  ImagePath?: string;
  LikesCount?: number;
  CommentsCount?: number;
}
export interface ILatestNewsProps {
  siteUrl: string;
  listName: string;
  spHttpClient: SPHttpClient;
  context: WebPartContext; // Add this for SocialComponent
  userId: number; // Added userId property
  viewAllButtonEnabled: boolean;
  viewAllButtonText: string;
  viewAllButtonUrl: string;
  viewAllButtonUrlArabic?: string; // Arabic URL for View All button
  noItemsHtml?:string;
  selectedView?:string,
  filterConditions: string;
  numberOfItems?: number; // Number of items to render
}
export interface ILatestNewsState {
  items: INewsItem[];
  tabs: {
    Id: number;
    EnglishTitle: string;
    ArabicTitle?: string;
  }[];
  selectedTab: number | null;
  selectedItem: INewsItem | null;
  showComments: boolean;
  activeSlideIndex: number;
  sortOrder: 'asc' | 'desc';
  filterKeyword: string,
  isLoading: boolean;  

  showFilterBox: boolean,
}
