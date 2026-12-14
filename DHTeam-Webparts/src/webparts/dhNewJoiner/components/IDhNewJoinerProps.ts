import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface INewJoinerProps {
  siteUrl: string;
  listName: string;
  spHttpClient: SPHttpClient;
  context: WebPartContext; // Add this for SocialComponent
  userId: number; // Added userId property
  enablepagination?: boolean; // Add enablepagination prop
  numberOfItems?: number;
  pageSize?: number;
  customCss?: string; // Add customCss prop
}


export interface INewJoinerItem {
 ID: number;
  Title: string;
  Category: {
    Id: number;
    English_Title: string;
    Arabic_Title?: string;
  };
  Date: string;
  ImagePath?: string;
  Message?: string;
  Role?: string;
  Email?: string;
  Department?: string;
}

export interface INewJoinerAPIItem {
  personId: string;
  employeeNumber: string;
  fullNameEng: string;
  fullNameArabic: string;
  emailAddress: string;
  dateOfLastHire: string;
  department: string;
  positionName: string;
  nationality: string;
  nationalityArabic: string;
  division: string;
  supervisorNameEng: string;
  supervisorNameArabic: string;
  gender: string;
}

export interface INewJoinerState {
items: INewJoinerAPIItem[];
  loading: boolean;
  isArabic: boolean;
  currentPage: number;
  itemsPerPage: number;
  totalCount: number;
  searchQuery: string;
  employeeImageUrls: Record<string, string>;
  systemMessagesLoaded: boolean;
}
