import * as React from 'react';
import styles from './DhUpcomingLeave.module.scss';
import LeaveService, { ICalendarEvent, ILeaveItem } from '../services/LeaveService';
import { IDhUpcomingLeaveProps } from './IDhUpcomingLeaveProps';

const DhUpcomingLeave: React.FC<IDhUpcomingLeaveProps> = (props) => {

  const [currentDate, setCurrentDate] = React.useState(new Date());
  const [events, setEvents] = React.useState<ICalendarEvent[]>([]);
  const [leaveList, setLeaveList] = React.useState<ILeaveItem[]>([]);

  const isArabic =
    props.context.pageContext.cultureInfo.currentUICultureName.startsWith("ar") ||
    (typeof window !== "undefined" && window.location.href.toLowerCase().includes("/arabic/"));

  const normalize = (d: Date) =>
    new Date(d.getFullYear(), d.getMonth(), d.getDate());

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

    const expanded = service.expandToDailyEvents(items);
    setEvents(expanded);

    const sorted = items.sort((a, b) =>
      new Date(a.LeaveDate).getTime() - new Date(b.LeaveDate).getTime()
    );

    const today = normalize(new Date());

    const upcomingLeaves = sorted.filter(i => {
      const leaveDate = normalize(new Date(i.LeaveDate));
      return leaveDate >= today;
    });

    setLeaveList(upcomingLeaves.slice(0, 2));
  };

  const renderCalendar = () => {
    const year = currentDate.getFullYear();
    const month = currentDate.getMonth();

    const firstDay = new Date(year, month, 1).getDay();
    const lastDate = new Date(year, month + 1, 0).getDate();

    const days: JSX.Element[] = [];

    const highlightColor = "#FFDADA";
    const highlightText = "red";

    for (let i = 0; i < firstDay; i++) {
      days.push(<div key={`empty-${i}`}></div>);
    }

    for (let i = 1; i <= lastDate; i++) {
      const fullDate = `${year}-${String(month + 1).padStart(2, "0")}-${String(i).padStart(2, "0")}`;

      const isToday =
        normalize(new Date()).toDateString() === normalize(new Date(year, month, i)).toDateString();

      const leaveEvent = events.find(e => e.date === fullDate);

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
          const d = new Date(item.LeaveDate);
          const month = d.toLocaleString(isArabic ? "ar" : "en", { month: "short" });
          const day = d.getDate();

          return (
            <div key={idx} className={styles.leavesItem}>
              <div className={styles.leavesStart}>
                {day}
                <span>{month}</span>
              </div>
              <div className={styles.leavesContent}>
                <div className={styles.leavesTitle}>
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
