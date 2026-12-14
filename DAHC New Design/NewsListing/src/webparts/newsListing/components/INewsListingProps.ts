import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface INewsListingProps {
  siteUrl: string;
  listName: string;
  spHttpClient: SPHttpClient;
  context: WebPartContext; // Add this for SocialComponent
  userId: number; // Added userId property
}


export interface INewsListingState {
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
  showFilterBox: boolean,
  itemsPerPage:number,
  currentPage:number
}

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