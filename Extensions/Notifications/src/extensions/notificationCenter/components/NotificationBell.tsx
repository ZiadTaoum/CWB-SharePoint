import * as React from 'react';
import { useEffect, useState } from 'react';
import { SPFI } from '@pnp/sp';
import styles from './NotificationBell.module.scss';

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";


interface NotificationBellProps {
  sp: SPFI;
}

const NotificationBell: React.FC<NotificationBellProps> = ({ sp }) => {
  const [unreadCount, setUnreadCount] = useState(0);
  const [userId, setUserId] = useState<number | null>(null);

  // ✅ Shared fetch function
  const fetchUnreadNotifications = async (currentUserId: number): Promise<number> => {
    try {
      const items = await sp.web.lists.getByTitle("Notifications").items
        .filter(`IsRead eq 0 and TargetUsers/Id eq ${currentUserId}`)
        .expand("TargetUsers")
        .top(100)();
      return items.length;
    } catch (error) {
      // console.error("Error fetching unread notifications:", error);
      return 0;
    }
  };

  // ✅ Mark all as read for this user
  const markAllAsRead = async () => {
    if (userId === null) return;

    try {
      const items = await sp.web.lists.getByTitle("Notifications").items
        .filter(`IsRead eq 0 and TargetUsers/Id eq ${userId}`)
        .expand("TargetUsers")
        .top(100)();

      if (items.length === 0) {
        // console.log("✅ No unread notifications to mark.");
        return;
      }

      // console.log("📝 Marking items as read:", items);

      await Promise.all(items.map(item =>
        sp.web.lists.getByTitle("Notifications").items.getById(item.Id).update({ IsRead: true })
      ));

      setUnreadCount(0);
      // console.log("✅ All marked as read.");
    } catch (error) {
      // console.error("Error marking notifications as read:", error);
    }
  };

  // ✅ Init once: get user ID and start polling
  useEffect(() => {
    const init = async () => {
      try {
        const currentUser = await sp.web.currentUser();
        setUserId(currentUser.Id);

        const initialCount = await fetchUnreadNotifications(currentUser.Id);
        setUnreadCount(initialCount);

        const interval = setInterval(async () => {
          const count = await fetchUnreadNotifications(currentUser.Id);
          setUnreadCount(count);
        }, 10000);

        return () => clearInterval(interval);
      } catch (e) {
        // console.error("Failed to initialize user notification logic:", e);
      }
    };

    init();
  }, []);

  // ✅ Click handler: mark as read
  const handleClick = () => {
    if (userId !== null) {
      // console.log("🔔 Bell clicked - attempting to mark all as read");
      markAllAsRead();
    }
  };

  return (
    <div className={styles.notificationBell} title="Notifications" onClick={handleClick}>
      <svg width="19" height="18" viewBox="0 0 19 18" fill="none" xmlns="http://www.w3.org/2000/svg">
        <path d="M15.5185 13.4881L14.2491 9.87867V6.95858C14.2491 4.34645 12.1121 2.20948 9.5 2.20948C6.88786 2.20948 4.7509 4.34645 4.7509 6.95858V9.87867L3.48151 13.4881C3.28616 14.0443 3.69905 14.6269 4.28853 14.6269H14.7115C15.3009 14.6269 15.7138 14.0443 15.5185 13.4881Z" stroke="white" stroke-width="1.2" stroke-miterlimit="10"/>
        <path d="M11.6029 14.9494C11.6029 16.1113 10.6611 17.0522 9.50006 17.0522C8.33902 17.0522 7.39722 16.1104 7.39722 14.9494" stroke="white" stroke-width="1.2" stroke-miterlimit="10"/>
        <path d="M8.27759 2.16938C8.27759 1.4946 8.82441 0.946919 9.50005 0.946919C10.1757 0.946919 10.7225 1.49374 10.7225 2.16938" stroke="white" stroke-width="1.2" stroke-miterlimit="10"/>
      </svg>
      {unreadCount > 0 && (
        <span className={styles.badge}>
          {unreadCount}
        </span>
      )}
    </div>
  );
};

export default NotificationBell;
