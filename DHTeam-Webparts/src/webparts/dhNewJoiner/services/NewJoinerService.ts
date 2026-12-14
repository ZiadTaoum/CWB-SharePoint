import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface ISiteSetting {
  Id: number;
  Key: string;
  Value: string;
}

export class NewJoinerService {
  private spHttpClient: SPHttpClient;
  private siteUrl: string;

  constructor(spHttpClient: SPHttpClient, siteUrl: string) {
    this.spHttpClient = spHttpClient;
    this.siteUrl = siteUrl;
  }

  /**
   * Fetches the NewJoinerPeriod setting from SiteSettings list
   * @returns Promise<string | undefined> - The period value (e.g., "2", "14", "30") or undefined if not set
   */
  public async getNewJoinerPeriod(): Promise<string | undefined> {
    try {
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('SiteSettings')/items?$filter=Key eq 'NewJoinerPeriod'&$select=Value`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        const period = data.value[0].Value;
        console.log(`Found NewJoinerPeriod setting: "${period}"`);
        
        // Check for invalid values (null, undefined, empty string, or whitespace only)
        if (period === null || period === undefined || period === 'null' || period === 'undefined' || !period || period.trim() === '') {
          console.log('Invalid or empty NewJoinerPeriod setting found - treating as no setting');
          return undefined;
        }
        
        return period;
      }
      
      // No setting found - items will stay
      console.log('No NewJoinerPeriod setting found - items will not be automatically deleted');
      return undefined;
    } catch (error) {
      console.error('Error fetching NewJoinerPeriod setting:', error);
      // If there's an error, don't delete items - return undefined
      console.log('Error occurred while fetching setting - items will not be automatically deleted');
      return undefined;
    }
  }

  /**
   * Converts period string to milliseconds (days only)
   * @param period - Period string (e.g., "2", "14", "30") representing days
   * @returns number - Period in milliseconds
   */
  private parsePeriodToMilliseconds(period: string): number {
    // Check for invalid input (null, undefined, empty string, or whitespace only)
    if (!period || period === null || period === undefined || period === 'null' || period === 'undefined' || period.trim() === '') {
      console.warn(`Invalid or empty period input: "${period}". Defaulting to 14 days.`);
      return 14 * 24 * 60 * 60 * 1000;
    }
    
    // Normalize the input: trim whitespace
    const periodTrimmed = period.trim();
    
    console.log(`Parsing period: "${period}" -> normalized: "${periodTrimmed}"`);
    
    // Extract number (should be just a number representing days)
    const numberMatch = periodTrimmed.match(/^(\d+)$/);
    
    if (numberMatch) {
      const days = parseInt(numberMatch[1]);
      const milliseconds = days * 24 * 60 * 60 * 1000;
      console.log(`Converted ${days} day(s) to ${milliseconds} milliseconds`);
      return milliseconds;
    }
    
    // Default to 14 days if format is not recognized
    console.warn(`Unrecognized period format: "${period}". Expected just a number (days). Defaulting to 14 days.`);
    return 14 * 24 * 60 * 60 * 1000;
  }

  /**
   * Gets filtered items from New Joiner list based on the Date field and configured period
   * @returns Promise<Array<{Id: number, Name: string, Arabic_Name?: string, Date: string, Image?: string, Message: string, Arabic_Message?: string, Role: string, Arabic_Role?: string, Email: string, Department: string, Arabic_Department?: string, CategoryId?: number}>>
   */
  public async getFilteredNewJoinerItems(top?: number): Promise<Array<{Id: number, Name: string, Arabic_Name?: string, Date: string, Image?: string, Message: string, Arabic_Message?: string, Role: string, Arabic_Role?: string, Email: string, Department: string, Arabic_Department?: string, CategoryId?: number}>> {
    try {
      const period = await this.getNewJoinerPeriod();
      
      // If no period is set or empty, default to 14 days
      if (period === undefined) {
        console.log('No NewJoinerPeriod setting found - defaulting to 14 days');
        const periodMs = 14 * 24 * 60 * 60 * 1000; // 14 days in milliseconds
        const cutoffDate = new Date(Date.now() - periodMs);
        const cutoffStartOfDay = new Date(cutoffDate);
        cutoffStartOfDay.setUTCHours(0, 0, 0, 0);
        const cutoffDateString = cutoffStartOfDay.toISOString();
        
        console.log(`Filtering items with Date field after: ${cutoffDateString}`);
        console.log(`Period: 14 days (default) (${periodMs} milliseconds)`);
        
        // Add optional $top to limit server-side results
        const topQuery = top && Number.isInteger(top) && top > 0 ? `&$top=${top}` : '';
        const response: SPHttpClientResponse = await this.spHttpClient.get(
          `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items?$filter=Date ge datetime'${cutoffDateString}'&$orderby=Date desc${topQuery}&$select=Id,Name,Arabic_Name,Date,Image,Message,Arabic_Message,Role,Arabic_Role,Email,Department,Arabic_Department,CategoryId`,
          SPHttpClient.configurations.v1
        );

        const data = await response.json();
        return data.value || [];
      }
      
      const periodMs = this.parsePeriodToMilliseconds(period);
      const cutoffDate = new Date(Date.now() - periodMs);
      
      // Format date for SharePoint REST API (normalize to start of day UTC)
      const cutoffStartOfDay = new Date(cutoffDate);
      cutoffStartOfDay.setUTCHours(0, 0, 0, 0);
      const cutoffDateString = cutoffStartOfDay.toISOString();
      
      console.log(`Filtering items with Date field after: ${cutoffDateString}`);
      console.log(`Period: ${period} days (${periodMs} milliseconds)`);
      
      const topQuery = top && Number.isInteger(top) && top > 0 ? `&$top=${top}` : '';
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items?$filter=Date ge datetime'${cutoffDateString}'&$orderby=Date desc${topQuery}&$select=Id,Name,Arabic_Name,Date,Image,Message,Arabic_Message,Role,Arabic_Role,Email,Department,Arabic_Department,CategoryId`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        console.log(`Found ${data.value.length} items within the period`);
        return data.value;
      }
      
      console.log('No items found within the period');
      return [];
    } catch (error) {
      console.error('Error fetching filtered NewJoiner items:', error);
      return [];
    }
  }

  /**
   * Gets all items from New Joiner list (for fallback when no period is set)
   * @returns Promise<Array<{Id: number, Name: string, Arabic_Name?: string, Date: string, Image?: string, Message: string, Arabic_Message?: string, Role: string, Arabic_Role?: string, Email: string, Department: string, Arabic_Department?: string, CategoryId?: number}>>
   */
  public async getAllNewJoinerItems(): Promise<Array<{Id: number, Name: string, Arabic_Name?: string, Date: string, Image?: string, Message: string, Arabic_Message?: string, Role: string, Arabic_Role?: string, Email: string, Department: string, Arabic_Department?: string, CategoryId?: number}>> {
    try {
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items?$orderby=Date desc&$select=Id,Name,Arabic_Name,Date,Image,Message,Arabic_Message,Role,Arabic_Role,Email,Department,Arabic_Department,CategoryId`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      return data.value || [];
    } catch (error) {
      console.error('Error fetching all NewJoiner items:', error);
      return [];
    }
  }

  /**
   * Gets all items from New Joiner list that are older than the configured period
   * Uses the Created field to determine when the item was actually added to the list
   * @returns Promise<number[]> - Array of item IDs to be deleted
   */
  public async getExpiredNewJoinerItems(): Promise<number[]> {
    try {
      const period = await this.getNewJoinerPeriod();
      
      // If no period is set, no items will be deleted
      if (period === undefined) {
        console.log('No NewJoinerPeriod setting found - no items will be deleted');
        return [];
      }
      
      const periodMs = this.parsePeriodToMilliseconds(period);
      const cutoffDate = new Date(Date.now() - periodMs);
      
      // Format date for SharePoint REST API (normalize to start of day UTC)
      const cutoffStartOfDay = new Date(cutoffDate);
      cutoffStartOfDay.setUTCHours(0, 0, 0, 0);
      const cutoffDateString = cutoffStartOfDay.toISOString();
      
      console.log(`Looking for items created before: ${cutoffDateString}`);
      console.log(`Period: ${period} (${periodMs} milliseconds)`);
      
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items?$filter=Created lt datetime'${cutoffDateString}'&$select=Id,Created,Title`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        console.log(`Found ${data.value.length} expired items to delete:`);
        data.value.forEach((item: { Id: number; Title: string; Created: string }) => {
          console.log(`- Item ${item.Id}: "${item.Title}" (Created: ${item.Created})`);
        });
        return data.value.map((item: { Id: number; Title: string; Created: string }) => item.Id);
      }
      
      console.log('No expired items found');
      return [];
    } catch (error) {
      console.error('Error fetching expired NewJoiner items:', error);
      return [];
    }
  }

  /**
   * Deletes items from New Joiner list by their IDs
   * @param itemIds - Array of item IDs to delete
   * @returns Promise<boolean> - Success status
   */
  public async deleteNewJoinerItems(itemIds: number[]): Promise<boolean> {
    if (itemIds.length === 0) {
      return true;
    }

    try {
      // Delete items one by one (SharePoint REST API limitation)
      const deletePromises = itemIds.map(async (id) => {
        const response = await this.spHttpClient.post(
          `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items(${id})`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'IF-MATCH': '*',
              'X-HTTP-Method': 'DELETE'
            }
          }
        );
        
        if (!response.ok) {
          console.error(`Failed to delete item ${id}:`, response.statusText);
          return false;
        }
        
        return true;
      });

      const results = await Promise.all(deletePromises);
      const successCount = results.filter(result => result).length;
      
      console.log(`Successfully deleted ${successCount} out of ${itemIds.length} expired NewJoiner items`);
      return successCount === itemIds.length;
    } catch (error) {
      console.error('Error deleting NewJoiner items:', error);
      return false;
    }
  }

  /**
   * Preview what items would be deleted without actually deleting them
   * @returns Promise<Array<{Id: number, Title: string, Created: string}>> - Items that would be deleted
   */
  public async previewExpiredItems(): Promise<Array<{Id: number, Title: string, Created: string}>> {
    try {
      const period = await this.getNewJoinerPeriod();
      
      // If no period is set, no items will be deleted
      if (period === undefined) {
        console.log('🔍 Preview: No NewJoinerPeriod setting found - no items will be deleted');
        return [];
      }
      
      const periodMs = this.parsePeriodToMilliseconds(period);
      const cutoffDate = new Date(Date.now() - periodMs);
      const cutoffStartOfDay = new Date(cutoffDate);
      cutoffStartOfDay.setUTCHours(0, 0, 0, 0);
      const cutoffDateString = cutoffStartOfDay.toISOString();
      
      console.log(`🔍 Preview: Looking for items created before: ${cutoffDateString}`);
      console.log(`🔍 Preview: Period: ${period} (${periodMs} milliseconds)`);
      
      const response: SPHttpClientResponse = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('New Joiner')/items?$filter=Created lt datetime'${cutoffDateString}'&$select=Id,Created,Title&$orderby=Created desc`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        console.log(`🔍 Preview: Found ${data.value.length} items that would be deleted:`);
        data.value.forEach((item: { Id: number; Title: string; Created: string }) => {
          const createdDate = new Date(item.Created);
          const daysAgo = Math.floor((Date.now() - createdDate.getTime()) / (24 * 60 * 60 * 1000));
          console.log(`🔍 Preview: - Item ${item.Id}: "${item.Title}" (Created: ${item.Created}, ${daysAgo} days ago)`);
        });
        return data.value.map((item: { Id: number; Title: string; Created: string }) => ({
          Id: item.Id,
          Title: item.Title,
          Created: item.Created
        }));
      }
      
      console.log('🔍 Preview: No expired items found');
      return [];
    } catch (error) {
      console.error('Error previewing expired NewJoiner items:', error);
      return [];
    }
  }

  /**
   * Main method to clean up expired NewJoiner items
   * This should be called periodically or on component mount
   * @returns Promise<boolean> - Success status
   */
  public async cleanupExpiredItems(): Promise<boolean> {
    try {
      console.log('Starting cleanup of expired NewJoiner items...');
      
      const expiredItemIds = await this.getExpiredNewJoinerItems();
      
      if (expiredItemIds.length === 0) {
        console.log('No expired NewJoiner items found');
        return true;
      }
      
      console.log(`Found ${expiredItemIds.length} expired NewJoiner items to delete`);
      
      const success = await this.deleteNewJoinerItems(expiredItemIds);
      
      if (success) {
        console.log('Successfully cleaned up expired NewJoiner items');
      } else {
        console.warn('Some NewJoiner items could not be deleted');
      }
      
      return success;
    } catch (error) {
      console.error('Error during NewJoiner cleanup:', error);
      return false;
    }
  }

  /**
   * Tests the period parsing functionality
   * @param testPeriods - Array of period strings to test (days only)
   * @returns void - Logs results to console
   */
  public testPeriodParsing(testPeriods: string[] = [
    '1', '2', '3', '7', '14', '30', '60',
    '  2  ', '  14  ', '  30  ',
    'invalid format', '', '   ', 'null', 'undefined', 'abc', '2.5', '2 weeks', '3 days'
  ]): void {
    console.log('🧪 Testing Period Parsing (Days Only):');
    console.log('=====================================');
    
    testPeriods.forEach(period => {
      const milliseconds = this.parsePeriodToMilliseconds(period);
      const days = Math.round(milliseconds / (24 * 60 * 60 * 1000));
      
      console.log(`"${period}" -> ${milliseconds}ms (${days} days)`);
    });
    
    console.log('=====================================');
  }

  /**
   * Creates or updates the NewJoinerPeriod setting in SiteSettings list
   * @param period - The period value (e.g., "2", "14", "30") representing days
   * @returns Promise<boolean> - Success status
   */
  public async setNewJoinerPeriod(period: string): Promise<boolean> {
    try {
      // First, try to find existing setting
      const response = await this.spHttpClient.get(
        `${this.siteUrl}/_api/web/lists/getbytitle('SiteSettings')/items?$filter=Key eq 'NewJoinerPeriod'&$select=Id`,
        SPHttpClient.configurations.v1
      );

      const data = await response.json();
      
      if (data.value && data.value.length > 0) {
        // Update existing setting
        const itemId = data.value[0].Id;
        const updateResponse = await this.spHttpClient.post(
          `${this.siteUrl}/_api/web/lists/getbytitle('SiteSettings')/items(${itemId})`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=verbose',
              'Content-Type': 'application/json;odata=verbose',
              'IF-MATCH': '*',
              'X-HTTP-Method': 'MERGE'
            },
            body: JSON.stringify({
              Value: period
            })
          }
        );
        
        return updateResponse.ok;
      } else {
        // Create new setting
        const createResponse = await this.spHttpClient.post(
          `${this.siteUrl}/_api/web/lists/getbytitle('SiteSettings')/items`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=verbose',
              'Content-Type': 'application/json;odata=verbose'
            },
            body: JSON.stringify({
              Key: 'NewJoinerPeriod',
              Value: period
            })
          }
        );
        
        return createResponse.ok;
      }
    } catch (error) {
      console.error('Error setting NewJoinerPeriod:', error);
      return false;
    }
  }
}
