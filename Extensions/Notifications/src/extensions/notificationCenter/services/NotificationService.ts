import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ApplicationCustomizerContext } from '@microsoft/sp-application-base';
import { io, Socket } from 'socket.io-client';
import { LoggerService } from './logService';
// import { SPFI } from "@pnp/sp";

let socket: Socket | undefined;

export async function initializeSocketConnection(
  context: ApplicationCustomizerContext,
  onNotificationReceived: (count: number) => void
): Promise<void> {
  try {
    const notificationUrl = await getNotificationUrl(context);

    socket = io(notificationUrl, {
      transports: ['websocket'],
      reconnection: true,
      reconnectionAttempts: 5
    });

    socket.on('connect', () => {
      // console.log('Socket connected');
    });

    socket.on('notification', (data) => {
      // console.log('Notification received:', data);
      // Example: data.unreadCount or fallback to 1
      onNotificationReceived(data.unreadCount || 1);
    });

    socket.on('disconnect', () => {
      // console.log('Socket disconnected');
    });
  } catch (error) {
    await LoggerService.logError(error, "Notification Extension");

    // console.error('Error initializing socket connection:', error);
  }
}

export function disconnectSocket(): void {
  if (socket) {
    socket.disconnect();
    socket = undefined;
  }
}

async function getNotificationUrl(context: ApplicationCustomizerContext): Promise<string> {
  try {
    const siteId: string = context.pageContext.site.id.toString();

    // Get list ID by list title "Notifications"
    const listResponse: SPHttpClientResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('Notifications')?$select=Id`,
      SPHttpClient.configurations.v1
    );

    if (!listResponse.ok) {
      
      throw new Error(`Failed to get list ID: ${listResponse.statusText}`);
    }

    const listJson = await listResponse.json();
    const listId: string = listJson.Id;

    // Call Microsoft Graph Socket.IO subscription endpoint
    const socketResponse: SPHttpClientResponse = await context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/v2.0/sites/${siteId}/lists/${listId}/drive/root/subscriptions/socketIo`,
      SPHttpClient.configurations.v1
    );

    if (!socketResponse.ok) {
      throw new Error(`Failed to get Socket.IO URL: ${socketResponse.statusText}`);
    }

    const socketJson = await socketResponse.json();

    // Strip callback query string per MS Graph docs
    const notificationUrl: string = socketJson.notificationUrl.split('/callback?')[0];

    return notificationUrl;

  } catch (error) {
    await LoggerService.logError(error, "Notification Extension");

    // console.error('Error in getNotificationUrl:', error);
    throw error;
  }
}
