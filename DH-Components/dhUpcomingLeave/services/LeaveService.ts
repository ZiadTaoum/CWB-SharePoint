import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ILeaveItem {
  Title: string;
  ArabicTitle: string;
  LeaveDate: string;
  EndDate: string;
  Show: boolean;
}

export interface ICalendarEvent {
  date: string;
  title: string;
  arabicTitle: string;
}

export default class LeaveService {
  private context: WebPartContext;
  private englishSiteUrl: string;

  constructor(context: WebPartContext, englishSiteUrl: string) {
    this.context = context;
    this.englishSiteUrl = englishSiteUrl;
  }

  public async getLeaves(): Promise<ILeaveItem[]> {
  
    const url =
      `${this.englishSiteUrl}/_api/web/lists/getbytitle('Upcoming Leaves')/items` +
      `?$select=Title,LeaveDate,EndDate,ArabicTitle,Show` +
      `&$filter=Show eq 1` +
      `&$orderby=LeaveDate asc` +
      `&$format=application/json;odata=nometadata`;

    try {
      const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const json = await response.json();
      return json.value || [];
    } catch (error) {
      console.error("❌ Error fetching leaves:", error);
      return [];
    }
  }

  public expandToDailyEvents(items: ILeaveItem[]): ICalendarEvent[] {
    const events: ICalendarEvent[] = [];

    items.forEach(item => {
      const start = new Date(item.LeaveDate);
      const end = new Date(item.EndDate);

      for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {

        const yyyy = d.getFullYear();
        const mm = String(d.getMonth() + 1).padStart(2, "0");
        const dd = String(d.getDate()).padStart(2, "0");

        events.push({
          date: `${yyyy}-${mm}-${dd}`,
          title: item.Title,
          arabicTitle: item.ArabicTitle
        });
      }
    });

    return events;
  }
}
