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
      const start = this.toDubaiDate(item.LeaveDate);
      const end = this.toDubaiDate(item.EndDate);
      
      for (let day = start.getTime(); day <= end.getTime(); day += 24 * 60 * 60 * 1000) {
        const d = new Date(day);
        const yyyy = d.getUTCFullYear();
        const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
        const dd = String(d.getUTCDate()).padStart(2, "0");
        const date = `${yyyy}-${mm}-${dd}`;

        events.push({
          date,
          title: item.Title,
          arabicTitle: item.ArabicTitle
        });
      }
    });

    return events;
  }

  private toDubaiDate(value: string): Date {
    const dubaiDate = new Intl.DateTimeFormat("en-US", {
      timeZone: "Asia/Dubai",
      year: "numeric",
      month: "numeric",
      day: "numeric"
    }).format(new Date(value));
    const [month, day, year] = dubaiDate.split("/").map(Number);

    return new Date(Date.UTC(year, month - 1, day));
  }
}
