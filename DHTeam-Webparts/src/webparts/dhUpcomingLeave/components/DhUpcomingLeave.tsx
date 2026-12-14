import * as React from 'react';
import styles from './DhUpcomingLeave.module.scss';
import LeaveService, { ICalendarEvent, ILeaveItem } from '../services/LeaveService';
import { IDhUpcomingLeaveProps } from './IDhUpcomingLeaveProps';

const toDubaiDate = (date: Date): Date =>
  new Date(date.toLocaleString("en-US", { timeZone: "Asia/Dubai" }));

const DhUpcomingLeave: React.FC<IDhUpcomingLeaveProps> = (props) => {

  const [currentDate, setCurrentDate] = React.useState(() => toDubaiDate(new Date()));
  const [events, setEvents] = React.useState<ICalendarEvent[]>([]);
  const [leaveList, setLeaveList] = React.useState<ILeaveItem[]>([]);

  const isArabic =
    props.context.pageContext.cultureInfo.currentUICultureName.startsWith("ar") ||
    (typeof window !== "undefined" && window.location.href.toLowerCase().includes("/arabic/"));

  const getDubaiDateKey = (value: string): number => {
    const dateOnlyMatch = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
    if (dateOnlyMatch) {
      return Number(dateOnlyMatch[1]) * 10000
        + Number(dateOnlyMatch[2]) * 100
        + Number(dateOnlyMatch[3]);
    }

    const dubaiDate = toDubaiDate(new Date(value));

    return dubaiDate.getFullYear() * 10000 + (dubaiDate.getMonth() + 1) * 100 + dubaiDate.getDate();
  };

  const getEnglishSiteUrl = (): string => {
    const currentUrl = props.context.pageContext.web.absoluteUrl;

    const siteBase = currentUrl
      .replace(/\/Arabic.*/i, "")
      .replace(/\/English.*/i, "");

    return `${siteBase}/English`;
  };

  React.useEffect(() => {
    loadLeaves();
  }, []);

  const loadLeaves = async () => {
    const englishSiteUrl = getEnglishSiteUrl();
    const service = new LeaveService(props.context, englishSiteUrl);
    const items = await service.getLeaves();

    


    const sorted = items.sort((a, b) =>
      getDubaiDateKey(a.LeaveDate) - getDubaiDateKey(b.LeaveDate)
    );

    const expanded = service.expandToDailyEvents(sorted);
    setEvents(expanded);

    const todayKey = getDubaiDateKey(new Date().toISOString());

    const upcomingLeaves = sorted.filter(i => {
      return getDubaiDateKey(i.LeaveDate) >= todayKey;
    });

    setLeaveList(upcomingLeaves.slice(0, 2));
  };

  const renderCalendar = () => {
    const year = currentDate.getFullYear();
    const month = currentDate.getMonth();
    const todayKey = getDubaiDateKey(new Date().toISOString());
    const firstDay = new Date(year, month, 1).getDay();
    const lastDate = new Date(year, month + 1, 0).getDate();

    const days: JSX.Element[] = [];

    const highlightColor = "#FFDADA";
    const highlightText = "red";

    for (let i = 0; i < firstDay; i++) {
      days.push(<div key={`empty-${i}`}></div>);
    }

    for (let i = 1; i <= lastDate; i++) {
      const calendarDateKey = year * 10000 + (month + 1) * 100 + i;

      const isToday = todayKey === calendarDateKey;

      const leaveEvent = events.find(e => getDubaiDateKey(e.date) === calendarDateKey);

      let style: React.CSSProperties = {};

      if (leaveEvent) {
        style = {
          background: highlightColor,
          color: highlightText,
          borderRadius: "6px"
        };
      }

      if (isToday) {
        style = {
          ...style,
          border: "2px solid #0B3A75"
        };
      }

      days.push(
        <div
          key={i}
          style={style}
          title={leaveEvent ? (isArabic ? leaveEvent.arabicTitle : leaveEvent.title) : ""}
        >
          {i}
        </div>
      );
    }

    return days;
  };

  const calendarDays = React.useMemo(() => renderCalendar(), [currentDate, events]);

  return (
    <div className={styles.upcomingLeaves}>

      <div className={styles.newsHeader}>
        <div className={styles.mainTitle}>
          <h1>{isArabic ? props.titleAr : props.titleEn}</h1>

          <div className={styles.viewAllSection}>
            <a
              href={props.allLeavesEnUrl}
              className="view-all-btn d-flex align-items-center hide-ar"
            >
              View All
            </a>

            <a
              href={props.allLeavesArUrl}
              className="view-all-btn d-flex align-items-center hide-en"
            >
              عرض الكل
            </a>
          </div>
        </div>
      </div>

      <div className={styles.calendar}>
        <div className={styles.calendarHeader}>

          <button
            className={styles.navButton}
            onClick={() => {
              const newDate = new Date(currentDate);
              newDate.setDate(1);
              newDate.setMonth(currentDate.getMonth() - 1);
              setCurrentDate(newDate);
            }}
          >
            ◀
          </button>

          <h3 className={styles.calendarTitle}>
            {currentDate.toLocaleString(isArabic ? "ar" : "en", {
              month: "long",
              year: "numeric"
            })}
          </h3>

          <button
            className={styles.navButton}
            onClick={() => {
              const newDate = new Date(currentDate);
              newDate.setDate(1);
              newDate.setMonth(currentDate.getMonth() + 1);
              setCurrentDate(newDate);
            }}
          >
            ▶
          </button>

        </div>

        <div className={styles.calendarDays}>
          {isArabic
            ? <>
                <div>الأحد</div><div>الإثنين</div><div>الثلاثاء</div>
                <div>الأربعاء</div><div>الخميس</div><div>الجمعة</div><div>السبت</div>
              </>
            : <>
                <div>Sun</div><div>Mon</div><div>Tue</div>
                <div>Wed</div><div>Thu</div><div>Fri</div><div>Sat</div>
              </>
          }
        </div>

        <div className={styles.calendarDates}>
          {calendarDays}
        </div>
      </div>

      <div className={styles.leavesList}>
        {leaveList.map((item, idx) => {
          const d = toDubaiDate(new Date(item.LeaveDate));
          const month = d.toLocaleString(isArabic ? "ar" : "en", { month: "short" });
          const day = d.getDate();

          return (
            <div key={idx} className={styles.leavesItem} title={isArabic ? item.ArabicTitle : item.Title}>
              <div className={styles.leavesStart}>
                {day}
                <span>{month}</span>
              </div>
              <div className={styles.leavesContent}>
                <div className={styles.leavesTitle} >
                  {isArabic ? item.ArabicTitle : item.Title}
                </div>
              </div>
            </div>
          );
        })}
      </div>

      <div className={styles.applyLeaves}>
        <a className={styles.applyBtn} href={props.applyUrl} target="_blank">
          {isArabic ? "تقديم طلب إجازة" : "Apply Leaves"}
        </a>
      </div>

    </div>
  );
};

export default DhUpcomingLeave;
