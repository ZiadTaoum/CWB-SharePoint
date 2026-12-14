import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IVacancyStatusChoice {
  value: string;
  label: string;
}

export interface IVacancyItem {
  Id: number;
  Status?: {
    Id: number;
    Title: string;
  };
  [key: string]: any;
}

export class VacancyStatusService {
  private spHttpClient: SPHttpClient;
  private siteUrl: string;

  constructor(spHttpClient: SPHttpClient, siteUrl: string) {
    this.spHttpClient = spHttpClient;
    this.siteUrl = siteUrl;
  }

  public async getVacancyStatusChoices(): Promise<IVacancyStatusChoice[]> {
    try {
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('Vacancy Status')/items?$select=Id,Title&$orderby=Title`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`Failed to fetch Vacancy Status choices: ${response.statusText}`);
      }

      const data = await response.json();
      const items = data.value || [];

      return items.map((item: any) => ({
        value: String(item.Id),
        label: item.Title || `Status ${item.Id}`
      }));
    } catch (error: any) {
      console.error('[VacancyStatusService] Error fetching status choices:', error);
      throw error;
    }
  }

  public async getCurrentVacancyStatus(vacancyId: number): Promise<number | null> {
    try {
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('Vacancies')/items(${vacancyId})?$select=Id,StatusId&$expand=Status`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`Failed to fetch vacancy: ${response.statusText}`);
      }

      const data = await response.json();
      return data.StatusId || null;
    } catch (error: any) {
      console.error('[VacancyStatusService] Error fetching current status:', error);
      throw error;
    }
  }

  public async updateVacancyStatus(vacancyId: number, statusId: number): Promise<void> {
    try {
      const response: SPHttpClientResponse = await this.spHttpClient.post(
        `${this.siteUrl}/_api/web/lists/getbytitle('Vacancies')/items(${vacancyId})`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': '',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify({
            StatusId: statusId
          })
        }
      );

      if (!response.ok) {
        throw new Error(`Failed to update vacancy status: ${response.statusText}`);
      }
    } catch (error: any) {
      console.error('[VacancyStatusService] Error updating status:', error);
      throw error;
    }
  }
}
