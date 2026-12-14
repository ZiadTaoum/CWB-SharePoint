import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IDhUpcomingLeaveProps {
  context: WebPartContext;
  applyUrl: string;
  titleEn: string;
  titleAr: string;
  allLeavesEnUrl: string;
  allLeavesArUrl: string;
}
