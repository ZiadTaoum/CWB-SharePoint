import * as React from 'react';
import * as ReactDOM from 'react-dom';
import styles from './SurveyCreation.module.scss';
import type { ISurveyCreationProps } from './ISurveyCreationProps';
// import { escape } from '@microsoft/sp-lodash-subset';
import { SurveyService } from '../../../services/SurveyService';
import { PageContext } from '@microsoft/sp-page-context';
import SurveyQuestionEditor from './SurveyQuestionEditor';
import { ISurveyQuestion } from './SurveyQuestion';
// import { FilePicker, IFilePickerResult } from '@pnp/spfx-controls-react/lib/FilePicker';

// import Swal from 'sweetalert2';
// import styles from './SurveyCreation.module.scss';
// import { PageContext } from '@microsoft/sp-page-context';


// type CalendarValue = Date | [Date | null, Date | null] | null;

interface ISurveyCreationState {
  surveyName: string;
  surveyDescription: string;
  surveyPoints: number;
  visibility: boolean;
  isCreating: boolean;
  message: string;
  messageType: 'success' | 'error' | '';
  surveyShownOnHomepage: boolean;
  isExternal: boolean;
  surveyOrder: number;
  externalLink: string;
  arabicSurveyTitle: string;
  surveyExpiryDate: string;
  calendarViewDate: Date;
  selectedDay: Date | null;
  isArabic: boolean;
  pickerValue: string;
  currentPage: number;
  showCalendar: boolean;
  surveyQuestions: ISurveyQuestion[];
  createdSurveyListId: string | undefined;
  createdQuestionCount: number;
  // filePickerResult: IFilePickerResult[] | null;

}


export default class SurveyCreation extends React.Component<ISurveyCreationProps, ISurveyCreationState> {
  private surveyService: SurveyService;
  private pageContext: PageContext;
  private calendarRef = React.createRef<HTMLDivElement>();
  private calendarTriggerRef = React.createRef<HTMLDivElement>();
  //private pageConteext2: PageContext;


  constructor(props: ISurveyCreationProps) {

    super(props);
    this.surveyService = new SurveyService(props.pageContext, props.spHttpClient);
    this.pageContext = props.pageContext;
    this.state = {
      surveyName: props.surveyName || '',
      surveyDescription: props.surveyDescription || '',
      surveyPoints: props.surveyPoints || 1,
      visibility: props.showOnHomepage || false,
      isCreating: false,
      message: '',
      messageType: '',
      surveyShownOnHomepage: props.showOnHomepage || false,
      isExternal: props.isExternal || false,
      surveyOrder: props.surveyOrder || 0,
      externalLink: props.externalLink || '',
      arabicSurveyTitle: props.arabicSurveyTitle || '',
      surveyExpiryDate: props.surveyExpiryDate || '',
      calendarViewDate: new Date(),
      selectedDay: null,
      isArabic: false,
      pickerValue: new Date().toISOString().split("T")[0],
      currentPage: 1,
      showCalendar: false,
      surveyQuestions: props.surveyQuestions || [],
      createdSurveyListId: undefined,
      createdQuestionCount: 0,
      // filePickerResult: null
    };

    //this.pageConteext2 = pageConteext2;
  }

  componentDidMount(): void {
    this.detectLanguage();

    const initialDate = this.parseIsoDate(this.state.surveyExpiryDate);
    if (initialDate) {
      this.setState({
        selectedDay: initialDate,
        calendarViewDate: initialDate
      });
    }

    document.addEventListener('click', this.handleClickOutside, true);
    document.addEventListener('keydown', this.handleEscapeKey);
    window.addEventListener('resize', this.handleResizeOrScroll);
    window.addEventListener('scroll', this.handleResizeOrScroll, true);

    // this._onFilePickerSave
  }

  componentWillUnmount(): void {
    document.removeEventListener('click', this.handleClickOutside, true);
    document.removeEventListener('keydown', this.handleEscapeKey);
    window.removeEventListener('resize', this.handleResizeOrScroll);
    window.removeEventListener('scroll', this.handleResizeOrScroll, true);
  }

  componentDidUpdate(prevProps: ISurveyCreationProps): void {
    // Update state if props change from property pane
    if (prevProps.surveyName !== this.props.surveyName ||
      prevProps.surveyDescription !== this.props.surveyDescription ||
      prevProps.quickLaunchEnabled !== this.props.quickLaunchEnabled) {
      this.setState({
        surveyName: this.props.surveyName || '',
        surveyDescription: this.props.surveyDescription || '',
        arabicSurveyTitle: this.props.arabicSurveyTitle || '',
        surveyExpiryDate: this.props.surveyExpiryDate || ''
        // quickLaunchEnabled: this.props.quickLaunchEnabled !== undefined ? this.props.quickLaunchEnabled : true
      });
    }

    if (!prevProps.surveyExpiryDate && this.props.surveyExpiryDate) {
      const parsed = this.parseIsoDate(this.props.surveyExpiryDate);
      if (parsed) {
        this.setState({
          selectedDay: parsed,
          calendarViewDate: parsed
        });
      }
    }

    if (this.state.showCalendar && !this.state.isArabic) {
      this.detectLanguage();
    }

    if (this.state.showCalendar) {
      this.updateCalendarPosition();
    }
  }

  private detectLanguage = (): void => {
    const pageUrl =
      this.pageContext.site.absoluteUrl +
      this.pageContext.site.serverRequestPath;

    const isArabic =
      pageUrl.toLowerCase().includes('/arabic') ||
      pageUrl.toLowerCase().includes('/ar/');

    if (this.state.isArabic !== isArabic) {
      this.setState({ isArabic });
    }
  };

  private parseIsoDate = (value: string): Date | null => {
    if (!value) {
      return null;
    }

    const m = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) {
      return null;
    }

    const y = Number(m[1]);
    const mon = Number(m[2]) - 1;
    const d = Number(m[3]);
    const parsed = new Date(y, mon, d);
    return isNaN(parsed.getTime()) ? null : parsed;
  };

  private toArabicNumerals(value: string): string {
    const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
    return value.replace(/[0-9]/g, (d) => arabicDigits[parseInt(d, 10)]);
  }

  private formatDateForStorage = (date: Date): string => {
    const y = date.getFullYear();
    const m = `${date.getMonth() + 1}`.padStart(2, '0');
    const d = `${date.getDate()}`.padStart(2, '0');
    return `${y}-${m}-${d}`;
  };

  private formatDateForDisplay = (date: Date | null): string => {
    if (!date) {
      return this.state.isArabic ? 'اختر تاريخ الانتهاء' : 'Select expiry date';
    }
    const formattedDate = date.toLocaleDateString('en-GB', {
      day: '2-digit',
      month: 'short',
      year: 'numeric'
    });

    // const dd = `${date.getDate()}`.padStart(2, '0');
    // const mm = `${date.getMonth() + 1}`.padStart(2, '0');
    // const yyyy = `${date.getFullYear()}`;
    const value = formattedDate;

    return this.state.isArabic ? this.toArabicNumerals(value) : value;
  };

  private getTodayAtMidnight = (): Date => {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), now.getDate());
  };

  private isPastDate = (date: Date): boolean => {
    return date.getTime() < this.getTodayAtMidnight().getTime();
  };

  private handleResizeOrScroll = (): void => {
    if (this.state.showCalendar) {
      this.updateCalendarPosition();
    }
  };

  private toggleCalendar = (): void => {
    this.setState(
      (prev) => ({ showCalendar: !prev.showCalendar }),
      () => {
        if (this.state.showCalendar) {
          this.updateCalendarPosition();
        }
      }
    );
  };

  private handleClickOutside = (event: MouseEvent): void => {
    if (!this.state.showCalendar) {
      return;
    }

    const target = event.target as HTMLElement;
    if (!target) {
      return;
    }

    if (this.calendarTriggerRef.current && this.calendarTriggerRef.current.contains(target)) {
      return;
    }

    if (this.calendarRef.current && this.calendarRef.current.contains(target)) {
      return;
    }

    this.setState({ showCalendar: false });
  };

  private handleEscapeKey = (e: KeyboardEvent): void => {
    if (e.key === 'Escape' && this.state.showCalendar) {
      this.setState({ showCalendar: false });
    }
  };


  // private _onFilePickerSave = async (filePickerResult: IFilePickerResult[]) => {
  //   this.setState({ filePickerResult: filePickerResult });
  //   if (filePickerResult && filePickerResult.length > 0) {
  //     for (var i = 0; i < filePickerResult.length; i++) {
  //       const item = filePickerResult[i];
  //       const fileResultContent = await item.downloadFileContent();
  //       console.log(fileResultContent);
  //     }
  //   }
  // }

  private updateCalendarPosition = (): void => {
    if (!this.calendarRef.current || !this.calendarTriggerRef.current) {
      return;
    }

    const trigger = this.calendarTriggerRef.current;
    const rect = trigger.getBoundingClientRect();
    const calendar = this.calendarRef.current;

    const calendarWidth = 320;
    const calendarHeight = 340;
    const gap = 8;
    const padding = 12;

    const viewportWidth = window.innerWidth;
    const viewportHeight = window.innerHeight;

    let top = rect.bottom + gap;
    let left = rect.left;

    if (top + calendarHeight > viewportHeight - padding) {
      top = rect.top - calendarHeight - gap;
    }

    if (left + calendarWidth > viewportWidth - padding) {
      left = viewportWidth - calendarWidth - padding;
    }

    left = Math.max(padding, left);
    top = Math.max(padding, top);

    calendar.style.top = `${Math.round(top)}px`;
    calendar.style.left = `${Math.round(left)}px`;
    calendar.style.opacity = '1';
  };

  private navigateCalendarMonth = (direction: 'prev' | 'next'): void => {
    this.setState((prev) => {
      const nextDate = new Date(prev.calendarViewDate);
      if (direction === 'prev') {
        nextDate.setMonth(nextDate.getMonth() - 1);
      } else {
        nextDate.setMonth(nextDate.getMonth() + 1);
      }
      return { calendarViewDate: nextDate };
    });
  };

  private handleCalendarDayClick = (date: Date): void => {
    if (this.isPastDate(date)) {
      return;
    }

    const formatted = this.formatDateForStorage(date);
    this.setState({
      selectedDay: date,
      surveyExpiryDate: formatted,
      pickerValue: formatted,
      calendarViewDate: date,
      showCalendar: false
    });
  };

  private handleCalendarChange = (date: Date): void => {
    if (this.isPastDate(date)) {
      return;
    }

    console.log("Selected date:", date);

    const formatted = this.formatDateForStorage(date);
    console.log("Selected date:", formatted);

    this.setState({
      selectedDay: date,
      surveyExpiryDate: formatted,
      pickerValue: formatted,
      calendarViewDate: date
    });
  };

  private renderCustomCalendar = (): React.ReactElement => {
    const { selectedDay, calendarViewDate, isArabic } = this.state;
    const viewDate = calendarViewDate || new Date();

    const year = viewDate.getFullYear();
    const month = viewDate.getMonth();
    const firstDay = new Date(year, month, 1);
    const lastDay = new Date(year, month + 1, 0);
    const daysInMonth = lastDay.getDate();
    const startingDayOfWeek = firstDay.getDay();

    const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

    const prevMonth = new Date(year, month - 1, 0);
    const daysInPrevMonth = prevMonth.getDate();
    const trailingDays: number[] = [];
    for (let i = adjustedStartingDay - 1; i >= 0; i--) {
      trailingDays.push(daysInPrevMonth - i);
    }

    const currentMonthDays: number[] = [];
    for (let i = 1; i <= daysInMonth; i++) {
      currentMonthDays.push(i);
    }

    const remainingCells = 42 - (trailingDays.length + currentMonthDays.length);
    const leadingDays: number[] = [];
    for (let i = 1; i <= remainingCells; i++) {
      leadingDays.push(i);
    }

    const dayNames = isArabic
      ? ['الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت', 'الأحد']
      : ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sat', 'Su'];

    const monthNames = isArabic
      ? ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']
      : ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

    const monthName = monthNames[month];
    const displayYear = isArabic ? this.toArabicNumerals(String(year)) : year;

    const isSelected = (day: number, isPrevMonth: boolean, isNextMonth: boolean): boolean => {
      if (isPrevMonth || isNextMonth || !selectedDay) {
        return false;
      }

      return (
        selectedDay.getFullYear() === year &&
        selectedDay.getMonth() === month &&
        selectedDay.getDate() === day
      );
    };

    const isToday = (day: number, isPrevMonth: boolean, isNextMonth: boolean): boolean => {
      if (isPrevMonth || isNextMonth) {
        return false;
      }

      const today = new Date();
      return today.getFullYear() === year && today.getMonth() === month && today.getDate() === day;
    };

    return (
      <div className="dahc-custom-calendar-card">
        <div className="dahc-calendar-header">
          <button
            type="button"
            className="dahc-calendar-nav-btn dahc-calendar-nav-prev"
            onClick={() => this.navigateCalendarMonth('prev')}
            aria-label={isArabic ? 'الشهر السابق' : 'Previous month'}

          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M10 12L6 8L10 4" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
          <div className="dahc-calendar-month-year">
            {monthName} {displayYear}
          </div>
          <button
            type="button"
            className="dahc-calendar-nav-btn dahc-calendar-nav-next"
            onClick={() => this.navigateCalendarMonth('next')}
            aria-label={isArabic ? 'الشهر التالي' : 'Next month'}
          >
            <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M6 4L10 8L6 12" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
          </button>
        </div>

        <div className="dahc-calendar-weekdays">
          {dayNames.map((day, index) => (
            <div key={index} className="dahc-calendar-weekday">
              {day}
            </div>
          ))}
        </div>

        <div className="dahc-calendar-grid">
          {trailingDays.map((day) => {
            const date = new Date(year, month - 1, day);
            return (
              <div
                key={`prev-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-prev"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(String(day)) : day}</span>
              </div>
            );
          })}

          {currentMonthDays.map((day) => {
            const date = new Date(year, month, day);
            const selected = isSelected(day, false, false);
            const today = isToday(day, false, false);
            const isPast = this.isPastDate(date);

            return (
              <div
                key={`current-${day}`}
                className={`dahc-calendar-day ${selected ? 'dahc-calendar-day-selected' : ''} ${today ? 'dahc-calendar-day-today' : ''} ${isPast ? 'dahc-calendar-day-adjacent dahc-calendar-day-prev' : ''}`}
                onClick={() => this.handleCalendarDayClick(date)}
              >
                <span className="dahc-calendar-day-number">
                  {isArabic ? this.toArabicNumerals(String(day)) : day}
                </span>
                {today && <span className="dahc-calendar-day-today-dot"></span>}
              </div>
            );
          })}

          {leadingDays.map((day) => {
            const date = new Date(year, month + 1, day);
            return (
              <div
                key={`next-${day}`}
                className="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-next"
                onClick={() => this.handleCalendarChange(date)}
              >
                <span className="dahc-calendar-day-number">{isArabic ? this.toArabicNumerals(String(day)) : day}</span>
              </div>
            );
          })}
        </div>
      </div>
    );
  };

  private renderCalendarPortal = (): React.ReactNode => {
    if (!this.state.showCalendar) {
      return null;
    }

    return ReactDOM.createPortal(
      <div
        ref={this.calendarRef}
        style={{
          position: 'fixed',
          top: 0,
          left: 0,
          zIndex: 10000,
          opacity: 0
        }}
      >
        {this.renderCustomCalendar()}
      </div>,
      document.body
    );
  };

  private handleSurveyNameChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const value = event.target.value;
    const englishAndNumbersRegex = /^[a-zA-Z0-9\s]*$/;

    if (englishAndNumbersRegex.test(value)) {
      this.setState({ surveyName: value });
    }

    // this.setState({ surveyName: event.target.value });

  };


  private handleSurveyARNameChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const value = event.target.value;

    // Regex for Arabic characters including spaces
    // Range \u0600-\u06FF covers the main Arabic block
    // const arabicRegex = /^[\u0600-\u06FF\s0-9]*$/;
    const allowedCharsRegex = /^[\u0600-\u06FF0-9\s]*$/;

    if (allowedCharsRegex.test(value)) {
      this.setState({ arabicSurveyTitle: value });
    }

    // this.setState({ arabicSurveyTitle: event.target.value });
  };

  // private handleSurveyDescriptionChange = (event: React.ChangeEvent<HTMLTextAreaElement>): void => {
  //   this.setState({ surveyDescription: event.target.value });
  // };

  private handleSurveyPointsChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ surveyPoints: parseInt(event.target.value, 10) || 0 });
  };


  private handleSurveyOrderChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ surveyOrder: parseInt(event.target.value, 10) || 0 });
  };


  private handlesurveyShownOnHomepageChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ surveyShownOnHomepage: event.target.checked });
  };


  private handleIsExternalChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ isExternal: event.target.checked });


  };

  private handleExternalLinkChange = (event: React.ChangeEvent<HTMLInputElement>): void => {
    this.setState({ externalLink: event.target.value });
  };

  private handleNextToQuestions = (): void => {
    if (this.checkValidation()) {
      this.setState({ currentPage: 2, message: '', messageType: '' });
    }
  };

  private handleQuestionsChange = (surveyQuestions: ISurveyQuestion[]): void => {
    this.setState({ surveyQuestions });
  };

  private handleUpdateSurvey = async (): Promise<void> => {
    const { surveyName, surveyDescription, surveyPoints, surveyShownOnHomepage, isExternal, surveyOrder,
      externalLink, arabicSurveyTitle, surveyExpiryDate, surveyQuestions
    } = this.state;
    const { latestSurveyItemId, surveyListId } = this.props;

    if (!latestSurveyItemId) {
      this.setState({ message: 'The Latest Survey item ID is missing. Close the form and reopen it.', messageType: 'error' });
      return;
    }
    if (!isExternal && !surveyListId) {
      this.setState({ message: 'The survey list could not be identified. Close the form and reopen it.', messageType: 'error' });
      return;
    }
    if (!isExternal && surveyQuestions.length === 0) {
      this.setState({ message: 'Add at least one survey question before saving.', messageType: 'error' });
      return;
    }
    if (!this.checkValidation()) {
      return;
    }

    this.setState({ isCreating: true, message: '', messageType: '' });
    try {
      if (!isExternal && surveyListId) {
        await this.surveyService.updateSurveyQuestions(surveyListId, surveyQuestions, this.props.itemSource || '');
        await this.surveyService.updateSurveyList(
          surveyListId,
          surveyName,
          surveyDescription || `Survey: ${surveyName}`,
          this.props.itemSource || ''
        );
      }

      await this.surveyService.updateLatestSurveyItem(latestSurveyItemId, {
        listName: surveyName,
        description: surveyDescription,
        Points: surveyPoints,
        Visibility: surveyShownOnHomepage,
        SurveyShownOnHomepage: surveyShownOnHomepage,
        IsExternal: isExternal,
        SurveyOrder: surveyOrder,
        ExternalLink: externalLink,
        customSurveyPageLink: this.props.customSurveyPageLink || '',
        SurveyDisplayLink: this.props.surveyDisplayLink,
        arabicSurveyName: arabicSurveyTitle,
        surveyExpiryDate: surveyExpiryDate || ''
      }, this.props.itemSource || '');

      this.setState({ isCreating: false });
      const popupSuccess = document.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
      if (popupSuccess) {
        const title = popupSuccess.querySelector('#dialogTitle');
        if (title) {
          title.textContent = 'Your survey was updated successfully';
        }
        popupSuccess.style.display = 'flex';
        popupSuccess.querySelectorAll('.actionBTNSuccess').forEach((button) => {
          button.addEventListener('click', () => {
            popupSuccess.style.display = 'none';
            if (this.props.onSaveSuccess) {
              this.props.onSaveSuccess();
            } else {
              window.location.reload();
            }
          }, { once: true });
        });
      }
    } catch (error) {
      this.setState({
        message: `Could not save the survey. Earlier changes may already have been applied; reload the survey before retrying. ${error instanceof Error ? error.message : String(error)}`,
        messageType: 'error',
        isCreating: false
      });
    }
  };

  private handleCreateSurvey = async (): Promise<void> => {
    const { surveyName, surveyDescription, surveyPoints, surveyShownOnHomepage, isExternal, surveyOrder,
      externalLink, arabicSurveyTitle, surveyExpiryDate
    } = this.state;

    if (!surveyName || !surveyName.trim()) {
      this.setState({
        message: 'Please enter English survey name',
        messageType: 'error'
      });
      return;
    }

    if (!isExternal && this.state.surveyQuestions.length === 0) {
      this.setState({
        message: 'Add at least one survey question before creating the survey.',
        messageType: 'error'
      });
      return;
    }



    this.setState({ isCreating: true, message: '' });

    try {
      console.clear();
      var isValid = this.checkValidation();


      console.log("isValid", isValid);

      if (isValid) {
        if (isExternal) {

          const LatestSurveyItemResponse = await this.surveyService.CreateExternalLatestSurveyItem({
            listName: surveyName,
            Points: surveyPoints,
            Visibility: surveyShownOnHomepage,
            SurveyShownOnHomepage: surveyShownOnHomepage,
            IsExternal: isExternal,
            SurveyOrder: surveyOrder,
            ExternalLink: externalLink,
            customSurveyPageLink: this.props.customSurveyPageLink || '',
            arabicSurveyName: arabicSurveyTitle,
            surveyExpiryDate: surveyExpiryDate || ''

          });

          if (LatestSurveyItemResponse.success) {

            // await Swal.fire({
            //   title: 'Created Successfully!',
            //   text: 'Your item was created successfully.',
            //   icon: 'success',
            //   confirmButtonText: 'OK'
            // }).then(() => {
            //   if (isExternal) {
            //     window.location.reload();
            //   }
            // });

            const popupSuccess = document.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
            if (popupSuccess) {
              popupSuccess.style.display = "flex";
              const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
              actionBTNSuccess.forEach(btnSuccess => {
                btnSuccess.addEventListener('click', () => {
                  popupSuccess.style.display = "none";
                  if (this.props.onSaveSuccess) {
                    this.props.onSaveSuccess();
                  } else {
                    window.location.href = this.pageContext.web.absoluteUrl;
                  }
                }, { once: true });
              });
            }


            // await Swal.fire({
            //   title: 'Created Successfully!',
            //   text: 'Your survey was created successfully',
            //   icon: 'success',
            //   confirmButtonText: 'OK'
            // }).then(() => {
            //   window.location.href = `${this.pageContext.web.absoluteUrl}`;
            // });

            //alert(`Latest Survey item created successfully!`);
          }
          else {
            this.setState({
              message: `The external survey index entry failed: ${LatestSurveyItemResponse.error || 'Unknown SharePoint error.'}`,
              messageType: 'error',
              isCreating: false
            });

            const errorPopup = document.querySelector('#ErrorPopup') as HTMLElement | null;
            if (errorPopup) {
              const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
              if (errorDescription) {
                errorDescription.textContent = `Please fix the errors above ${LatestSurveyItemResponse.error}`;
              }
              errorPopup.style.display = "flex";

              const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
              const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

              [cancelBtn, closeBtn].forEach(btn => {
                btn?.addEventListener('click', () => {
                  errorPopup.style.display = "none";
                });
              });
            }

            // await Swal.fire({
            //   title: 'Error!',
            //   text: `Survey "${surveyName}" creation failed. Error: ${LatestSurveyItemResponse.error}`,
            //   icon: 'error',
            //   confirmButtonText: 'OK'
            // });
          }

        }
        else {

          let listId = this.state.createdSurveyListId;
          if (!listId) {
            const result = await this.surveyService.createSurveyList({
              listName: surveyName,
              description: surveyDescription || `Survey: ${surveyName}`,
              Points: surveyPoints,
              Visibility: surveyShownOnHomepage,
              SurveyShownOnHomepage: surveyShownOnHomepage,
              IsExternal: isExternal,
              SurveyOrder: surveyOrder,
              ExternalLink: externalLink,
              customSurveyPageLink: this.props.customSurveyPageLink || '',
              arabicSurveyName: arabicSurveyTitle,
              surveyExpiryDate: surveyExpiryDate || ''
            });

            console.log("result from createSurveyList", result);
            if (!result.success || !result.listId) {
              this.setState({
                message: result.error || 'SharePoint created the survey list but did not return its ID.',
                messageType: 'error',
                isCreating: false
              });
              return;
            }
            listId = result.listId;
            this.setState({ createdSurveyListId: listId });
          }

          const questionsResult = await this.surveyService.createSurveyQuestions(
            listId,
            this.state.surveyQuestions,
            this.state.createdQuestionCount
          );
          this.setState({ createdQuestionCount: questionsResult.completedCount });
          if (!questionsResult.success) {
            this.setState({
              message: `The survey list has been created. Resolve this question error, then select Create Survey again to resume: ${questionsResult.error || ''}`,
              messageType: 'error',
              isCreating: false
            });
            return;
          }

            // alert(`Survey "${surveyName}" created successfully! List URL: ${result.listUrl}`);
            // this.setState({
            //   surveyName: '',
            //   surveyDescription: '',
            //   message: `✓ Survey "${surveyName}" created successfully! List URL: ${result.listUrl}`,
            //   messageType: 'success',
            //   isCreating: false
            // });

            console.log("from success" + surveyExpiryDate)
            const LatestSurveyItemResponse = await this.surveyService.CreateLatestSurveyItem({
              listName: surveyName,
              Points: surveyPoints,
              Visibility: surveyShownOnHomepage,
              SurveyShownOnHomepage: surveyShownOnHomepage,
              IsExternal: isExternal,
              SurveyOrder: surveyOrder,
              ExternalLink: externalLink,
              customSurveyPageLink: this.props.customSurveyPageLink || '',
              arabicSurveyName: arabicSurveyTitle,
              surveyExpiryDate: surveyExpiryDate || '',
              InternalSurveyQuestions: this.pageContext.web.absoluteUrl + `/_layouts/15/survedit.aspx?List=%7B${listId}%7D`,
              InternalSurveyResponses: this.pageContext.web.absoluteUrl + `/Lists/${surveyName}/AllItems.aspx`

            });

            if (LatestSurveyItemResponse.success) {
              const popupSuccess = document.querySelector('#Popup-Successfully-Creation') as HTMLElement | null;
              if (popupSuccess) {
                popupSuccess.style.display = "flex";
                const actionBTNSuccess = popupSuccess.querySelectorAll('.actionBTNSuccess') as NodeListOf<HTMLElement>;
                actionBTNSuccess.forEach(btnSuccess => {
                  btnSuccess.addEventListener('click', () => {
                    popupSuccess.style.display = "none";
                    if (this.props.onSaveSuccess) {
                      this.props.onSaveSuccess();
                    } else if (!isExternal) {
                      window.location.href = `${this.pageContext.web.absoluteUrl}/SitePages/Dashboard.aspx`;
                    }

                    // window.location.reload();
                  }, { once: true });
                });
              }

              // await Swal.fire({
              //   title: 'Created Successfully!',
              //   text: 'Your survey was created successfully, and now we will redirect to the survey questions configuration page.',
              //   icon: 'success',
              //   confirmButtonText: 'OK'
              // }).then(() => {
              //   console.log("23")
              //   if (!isExternal) {

              //     console.log(`${this.pageContext.web.absoluteUrl}/_layouts/15/qstNew.aspx?List=%7B${result.listId}%7D`)

              //     window.location.href = `${this.pageContext.web.absoluteUrl}/_layouts/15/qstNew.aspx?List=%7B${result.listId}%7D`;
              //   }
              // });

            }
            else {
              this.setState({
                message: `The survey list and questions were created, but the survey index entry failed: ${LatestSurveyItemResponse.error || 'Unknown SharePoint error.'}`,
                messageType: 'error',
                isCreating: false
              });

              const errorPopup = document.querySelector('#ErrorPopup') as HTMLElement | null;
              if (errorPopup) {
                const errorDescription = errorPopup.querySelector('.scDeleteConfirmDescription') as HTMLElement | null;
                if (errorDescription) {
                  errorDescription.textContent = `Survey "${surveyName}" created successfully, but failed to create Latest Survey item. Error: ${LatestSurveyItemResponse.error}`;
                }
                errorPopup.style.display = "flex";

                const cancelBtn = errorPopup.querySelector('.scDeleteModalCancelBtn') as HTMLElement | null;
                const closeBtn = errorPopup.querySelector('#CloseBTNFaildPopup') as HTMLElement | null;

                [cancelBtn, closeBtn].forEach(btn => {
                  btn?.addEventListener('click', () => {
                    errorPopup.style.display = "none";
                  });
                });
              }

              // await Swal.fire({
              //   title: 'Error!',
              //   text: `Survey "${surveyName}" created successfully, but failed to create Latest Survey item. Error: ${LatestSurveyItemResponse.error}`,
              //   icon: 'error',
              //   confirmButtonText: 'OK'
              // });
              // alert(`Survey "${surveyName}" created successfully, but failed to create Latest Survey item. Error: ${LatestSurveyItemResponse.error}`);
            }

            // Create Survey Points Configuration in StarPointConfig list
            // const resultConfigPoints = await this.surveyService.createStarPointConfigRecord({
            //   listName: surveyName,
            //   Points: surveyPoints,
            //   Visibility: surveyShownOnHomepage,
            //   SurveyShownOnHomepage: surveyShownOnHomepage,
            //   IsExternal: isExternal,
            //   SurveyOrder: surveyOrder,
            //   ExternalLink: externalLink,
            //   customSurveyPageLink: this.props.customSurveyPageLink || '',
            //   arabicSurveyName: arabicSurveyTitle,
            //   surveyExpiryDate: surveyExpiryDate || '',


            // });

            // if (resultConfigPoints.success) {
            //   // console.log(`Points configuration for survey "${surveyName}" created successfully!`);

            //   // this.setState({
            //   //   message: `✓ Survey "${surveyName}" created successfully with points configuration! List URL: ${result.listUrl}`,
            //   //   messageType: 'success',
            //   //   isCreating: false
            //   // });



            // } else {
            //   this.setState({
            //     message: `Survey "${surveyName}" created successfully, but failed to create points configuration. Error: ${resultConfigPoints.error}`,
            //     messageType: 'error',
            //     isCreating: false
            //   });
            // }
        }
      }


    } catch (error) {
      this.setState({
        message: `Error: ${(error as Error).message}`,
        messageType: 'error',
        isCreating: false
      });
    }
  };

  private checkValidation(): boolean {

    //check English survey Name
    if (!this.state.surveyName || !this.state.surveyName.trim()) {
      this.setState({
        message: 'Please enter a survey name',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }

    //check Arabic survey Name
    if (!this.state.arabicSurveyTitle || !this.state.arabicSurveyTitle.trim()) {
      this.setState({
        message: 'Please enter a survey Arabic name',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }

    //check survey Expiry Date
    if (!this.state.surveyExpiryDate) {
      this.setState({
        message: 'Please enter a survey expiry date',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }

    if (!this.state.isExternal && (this.state.surveyPoints <= 0 || isNaN(this.state.surveyPoints))) {
      this.setState({
        message: 'Please enter Points more than 0 for internal surveys',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }


    //check if survey is external and external link is provided
    if (this.state.isExternal && (!this.state.externalLink || !this.state.externalLink.trim())) {
      this.setState({
        message: 'Please enter external survey link',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }

    if (this.state.isExternal && !this.isValidUrl(this.state.externalLink)) {
      this.setState({
        message: 'Please enter a valid external survey link',
        messageType: 'error',
        isCreating: false
      });
      return false;
    }

    return true;
  }


  private isValidUrl(urlPath: string): boolean {
    try {
      console.log("urlPath", urlPath);
      new URL(urlPath);
      return true;
    } catch (err) {
      return false;
    }
  }

  public render(): React.ReactElement<ISurveyCreationProps> {
    // const {
    //   // isDarkTheme,
    //   // environmentMessage,
    //   hasTeamsContext,
    //   // userDisplayName
    // } = this.props;

    const {
      surveyName,
      // surveyDescription,
      arabicSurveyTitle,
      surveyExpiryDate,
      //quickLaunchEnabled,
      isCreating,
      message,
      messageType,
      currentPage
    } = this.state;
    const isReadOnly = Boolean(this.props.isReadOnly);
    const questionsReadOnly = isReadOnly || Boolean(this.state.createdSurveyListId);

    // const url = window.location.href.toLowerCase();
    // const isDev = url.includes('dev-');
    // const isUAT = url.includes('uat-');

    return (
      <section className="row dahc-contactus-wrapper" style={{height: "100% !important"}} >
        {/* <div className={styles.welcome}>
              <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
              <h2>Welcome, {escape(userDisplayName)}!</h2>
              <div>{environmentMessage}</div>
            </div> */}


        <div id="Popup-Successfully-Creation" className={styles['Popup-Successfully']}>
          <div className={`p-5 ${styles['popup-scroll-inner']}`}>
            <div className={styles['dialog-container']}>
              <div className="d-flex w-100 justify-content-end px-3 pt-3">
                <button type="button" className="btn-close actionBTNSuccess" id="CloseBTNSuccessPopup">×</button>
              </div>

              <div className={styles['dialog-content']}>
                <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <g opacity="0.3">
                    <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" stroke-width="2"></rect>
                  </g>
                  <g opacity="0.1">
                    <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" stroke-width="2"></rect>
                  </g>
                  <path d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z" stroke="#32AFFC" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"></path>
                </svg>

                <div id="dialogTitle" className={`my-2 ${styles['success-title']}`}>Your survey was created successfully</div>
                <p id="dialogMessage" className={styles['success-subtitle']}></p>

                <button type="button" className={`${styles['btn-done']} actionBTNSuccess`}>Done</button>
              </div>
            </div>
          </div>

        </div>

        <div id="RejectPopup" className={styles['Popup-Successfully']}>
          <div className={`p-5 ${styles['popup-scroll-inner']}`}>
            <div className={styles['dialog-container']}>
              <div className="d-flex w-100 justify-content-end px-3 pt-3">
                <button type="button" className="btn-close actionBTNSuccess" aria-label="Close">×</button>
              </div>
              <div className={styles['dialog-content']}>
                <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <g opacity="0.3">
                    <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#F59E0B" strokeWidth="2" />
                  </g>
                  <g opacity="0.1">
                    <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#F59E0B" strokeWidth="2" />
                  </g>
                  <path d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z" fill="#F59E0B" />
                  <path d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z" stroke="#F59E0B" strokeWidth="1.5" />
                </svg>
                <div className={`my-2 ${styles['success-title']}`}>Item is Rejected</div>
                <button type="button" className={`${styles['btn-done']} actionBTNSuccess`}>OK</button>
              </div>
            </div>
          </div>
        </div>



        <div className={styles.scDeleteModalOverlay} aria-modal="true" role="dialog" id="ErrorPopup">
          <div className={styles.scDeleteModal}>
            <div style={{ width: '100%', display: 'flex', justifyContent: 'flex-end' }}>
              <button type="button" className={styles['btn-close']} id="CloseBTNFaildPopup"
                style={{ background: 'none', borderWidth: 'medium', borderStyle: 'none', borderColor: 'currentcolor', borderImage: 'initial', fontSize: '1.5rem', fontWeight: 'bold', cursor: 'pointer', padding: '0px', width: '30px', height: '30px', lineHeight: '1', opacity: 0.5 }}>×</button>
            </div>
            <div className={styles.scDeleteModalIcon}>
              <svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                <g opacity="0.3">
                  <rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#ff0d00"
                    stroke-width="2">
                  </rect>
                </g>
                <g opacity="0.1">
                  <rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#fd0d00" stroke-width="2">
                  </rect>
                </g>
                <path
                  d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z"
                  fill="#fc0d00">
                </path>
                <path
                  d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z"
                  stroke="#f70c00" stroke-width="1.5"></path>
              </svg>
            </div>
            <div className={styles.scDeleteModalMessage}>
              <span className={styles.scDeleteConfirmTitle}>Error!</span>
              <br />
              <span className={styles.scDeleteConfirmDescription}>Error message goes here</span>
            </div>
            <div className={styles.scDeleteModalButtons}>
              <button type="button" className={styles.scDeleteModalCancelBtn}>OK</button>
            </div>
          </div>
        </div>


        <div className='col-md-12' style={{ display: currentPage === 1 ? 'block' : 'none' }}>
         


          {/* <h3 className='contact-us-subtitle'>Create a New Survey List</h3> */}

          {/* surveyName */}
          <div className='mb-3' >

            <div className='row' >

              <div className='col-md-12 mb-3'>
                <label className="contact-label">Survey English Name <span className="required">*</span></label>
                {/* <label htmlFor="surveyName" style={{ display: 'block', marginBottom: '5px', fontWeight: 'bold' }}>
                      Survey Name *
                    </label> */}
                <input
                  id="surveyName"
                  type="text"
                  value={surveyName}
                  maxLength={100}
                  onChange={this.handleSurveyNameChange}
                  placeholder="Enter the English name of the survey list"
                  disabled={isCreating || isReadOnly}
                  className='form-control contact-input'
                />
              </div>


              {/* survey Arabic Name */}
              <div className='col-md-12 mb-3'>
                <label className="contact-label">Survey Arabic Name <span className="required">*</span></label>

                {/* <label htmlFor="surveyArabicName" style={{ display: 'block', marginBottom: '5px', fontWeight: 'bold' }}>
                      Survey Arabic Name *
                    </label> */}
                <input
                  id="surveyArabicName"
                  type="text"
                  dir="rtl"
                  value={arabicSurveyTitle}
                  maxLength={100}
                  onChange={this.handleSurveyARNameChange}
                  placeholder="أدخل اسم الاستطلاع باللغة العربية"
                  disabled={isCreating || isReadOnly}
                  className='form-control contact-input'

                />
              </div>

              {isReadOnly && (
                <div className='col-md-12 mb-3'>
                  <label className="contact-label">Survey Description</label>
                  <textarea
                    id="surveyDescription"
                    value={this.state.surveyDescription}
                    disabled
                    rows={4}
                    className='form-control contact-textarea'
                  />
                </div>
              )}

              {/* surveyDescription */}
              {/* <div className='col-md-12 mb-3'>
                    <label className="contact-label">Survey Description</label>

                
                    <textarea
                      id="surveyDescription"
                      value={surveyDescription}
                      onChange={this.handleSurveyDescriptionChange}
                      placeholder="Enter a description for the survey (optional)"
                      disabled={isCreating || isReadOnly}
                      rows={4}
                      className='form-control contact-textarea'
                    // style={{
                    //   width: '100%',
                    //   padding: '10px',
                    //   fontSize: '14px',
                    //   border: '1px solid #ccc',
                    //   borderRadius: '4px',
                    //   boxSizing: 'border-box',
                    //   fontFamily: 'Arial, sans-serif'
                    // }}
                    />
                  </div> */}

              <div className='col-md-12 mb-3'>
                <label className="contact-label">Survey Expiry Date <span className="required">*</span></label>
                <div ref={this.calendarTriggerRef}>
                  <button
                    id="surveyExpiryDate"
                    type="button"
                    onClick={this.toggleCalendar}
                    disabled={isCreating || isReadOnly}
                    className='form-control contact-input'
                    style={{
                      textAlign: 'left',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      background: '#fff',
                      color: '#002F70',
                      fontSize: '16px',
                      border: '0.5px solid #8099B2',
                      borderRadius: '1.2rem',
                      padding: ' 1rem 1.2rem',
                      cursor: 'pointer',
                      fontFamily: 'Dubai',
                      fontWeight: '400',
                      margin: '.5rem 0',
                      lineHeight: '20px'

                    }}
                    aria-haspopup="dialog"
                    aria-expanded={this.state.showCalendar}
                  >
                    <span style={{ color: this.state.selectedDay ? '#212529' : '#6c757d' }}>
                      <svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg" style={{ cursor: 'pointer', marginRight: '8px' }}><path d="M7.16663 2.16669V5.50002" stroke="#002F70" stroke-linecap="round" stroke-linejoin="round"></path><path d="M13.8334 2.16669V5.50002" stroke="#002F70" stroke-linecap="round" stroke-linejoin="round"></path><path d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z" stroke="#002F70" stroke-linecap="round" stroke-linejoin="round"></path><path d="M3 8.83331H18" stroke="#002F70" stroke-linecap="round" stroke-linejoin="round"></path><path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" stroke-linecap="round" stroke-linejoin="round"></path></svg>
                      {this.formatDateForDisplay(this.state.selectedDay || this.parseIsoDate(surveyExpiryDate))}
                    </span>
                    <span style={{ color: '#1b4778', fontSize: '14px' }}><i className="fa fa-chevron-down" style={{ fontSize: '12px', marginLeft: '6px', marginRight: '0px' }}></i></span>
                  </button>
                </div>
              </div>


              {/* surveyPoints */}
              <div className='col-md-12 mb-3'>
                <label className="contact-label">Survey Points <span className="required">*</span></label>

                {/* <label htmlFor="surveyPoints" style={{ display: 'block', marginBottom: '5px', fontWeight: 'bold' }}>
                      Survey Points
                    </label> */}
                <input
                  id="surveyPoints"
                  type="number"
                  value={this.state.isExternal ? 0 : this.state.surveyPoints}
                  onChange={this.handleSurveyPointsChange}
                  placeholder="Enter points for the survey"
                  disabled={this.state.isExternal || isReadOnly}
                  className='form-control contact-input'
                  min={1}
                // style={{
                //   width: '100%',
                //   padding: '10px',
                //   fontSize: '14px',
                //   border: '1px solid #ccc',
                //   borderRadius: '4px',
                //   boxSizing: 'border-box'
                // }}
                />
              </div>



              {/* Survey Order */}
              <div className='col-md-12 mb-3'>
                <label className="contact-label">Survey Order <span className="required">*</span></label>

                {/* <label htmlFor="surveyOrder" style={{ display: 'block', marginBottom: '5px', fontWeight: 'bold' }}>
                      Survey Order
                    </label> */}
                <input
                  id="surveyOrder"
                  type="number"
                  value={this.state.surveyOrder}
                  onChange={this.handleSurveyOrderChange}
                  placeholder="Enter order for the survey"
                  disabled={isCreating || isReadOnly}
                  className='form-control contact-input'
                  min={0}
                // style={{
                //   width: '100%',
                //   padding: '10px',
                //   fontSize: '14px',
                //   border: '1px solid #ccc',
                //   borderRadius: '4px',
                //   boxSizing: 'border-box'
                // }}
                />
              </div>



              {/* surveyShownOnHomepage */}
              <div className='col-md-12 mb-3' style={{ display: "flex" }}>
                <input
                  id="surveyShownOnHomepage"
                  type="checkbox"
                  checked={this.state.surveyShownOnHomepage}
                  onChange={this.handlesurveyShownOnHomepageChange}
                  disabled={isCreating || isReadOnly}
                  style={{ width: "18px", height: "18px", cursor: isCreating || isReadOnly ? 'not-allowed' : 'pointer', marginRight: "10px" }}
                />

                <label className="contact-label" htmlFor="surveyShownOnHomepage">Show on HomePage</label>

                {/* <label htmlFor="surveyShownOnHomepage" style={{ fontWeight: 'normal', cursor: isCreating ? 'not-allowed' : 'pointer' }}>
                      Show
                    </label> */}
              </div>


              {/* isExternal */}
              <div className='col-md-12 mb-3' style={{ display: "flex" }}>
                <input
                  id="isExternal"
                  type="checkbox"
                  checked={this.state.isExternal}
                  onChange={this.handleIsExternalChange}
                  disabled={isCreating || isReadOnly || !!this.props.isEditMode}
                  style={{ cursor: isCreating || isReadOnly ? 'not-allowed' : 'pointer', width: "18px", height: "18px", marginRight: "10px" }}
                />

                <label className="contact-label" htmlFor="isExternal">Is External</label>

                {/* <label htmlFor="isExternal" style={{ fontWeight: 'normal', cursor: isCreating ? 'not-allowed' : 'pointer' }}>
                      Is External?
                    </label> */}
              </div>


              {/* External Survey Link */}
              <div className='col-md-12 mb-3' style={{ display: this.state.isExternal ? 'block' : 'none' }}>
                <label className="contact-label">External Survey Link <span className="required">*</span></label>

                {/* <label htmlFor="externalLink" style={{ display: 'block', marginBottom: '5px', fontWeight: 'bold' }}>
                      External Survey Link
                    </label> */}
                <input
                  id="externalLink"
                  type="url"
                  value={this.state.isExternal ? this.state.externalLink : ''}
                  onChange={this.handleExternalLinkChange}
                  placeholder="Enter the external survey link"
                  disabled={isCreating || isReadOnly}
                  className='form-control contact-input'

                // style={{
                //   width: '100%',
                //   padding: '10px',
                //   fontSize: '14px',
                //   border: '1px solid #ccc',
                //   borderRadius: '4px',
                //   boxSizing: 'border-box'
                // }}
                />
              </div>



              {!isReadOnly && <div className="col-12 d-flex justify-content-end">
                <button
                  type="button"
                  className="contact-submit-btn"
                  disabled={isCreating}
                  onClick={this.state.isExternal
                    ? (this.props.isEditMode ? this.handleUpdateSurvey : this.handleCreateSurvey)
                    : this.handleNextToQuestions}
                >
                  {this.state.isExternal ? (this.props.isEditMode ? 'Save Survey' : 'Create') : 'Next'}
                  {/* <svg width="13" className="mx-3" height="13" viewBox="0 0 13 13" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M7.83259 5.16551L5.83259 7.16551M12.0246 0.519511C12.0879 0.49768 12.156 0.494088 12.2212 0.509144C12.2864 0.524199 12.346 0.557296 12.3933 0.604651C12.4406 0.652006 12.4736 0.711708 12.4886 0.776935C12.5035 0.842163 12.4998 0.910283 12.4779 0.973511L8.52859 12.2602C8.50496 12.3276 8.4616 12.3865 8.40413 12.429C8.34666 12.4715 8.27775 12.4958 8.20632 12.4986C8.13489 12.5015 8.06424 12.4829 8.00354 12.4451C7.94285 12.4073 7.8949 12.3522 7.86592 12.2868L5.71992 7.45884C5.68382 7.37856 5.61954 7.31428 5.53926 7.27818L0.711258 5.13151C0.646121 5.10243 0.591201 5.05448 0.553593 4.99387C0.515986 4.93325 0.497418 4.86275 0.500289 4.79148C0.50316 4.7202 0.527338 4.65142 0.5697 4.59403C0.612061 4.53663 0.670659 4.49326 0.737924 4.46951L12.0246 0.519511Z" stroke="white" stroke-linecap="round" stroke-linejoin="round"></path>
                      </svg> */}



                  {/* <svg width="13" className="mx-3" height="13" viewBox="0 0 13 13" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <rect width="13" height="13" rx="8" fill="#F3F3F3" />
                        <path d="M24 12V36" stroke="#F3F3F3" stroke-width="4" stroke-linecap="round" />
                        <path d="M12 24H36" stroke="#F3F3F3" stroke-width="4" stroke-linecap="round" />
                      </svg> */}

                </button>
              </div>}

              {/* <button
                    onClick={this.handleCreateSurvey}
                    // disabled={isCreating}
                    style={{
                      padding: '12px 32px',
                      fontSize: '16px',
                      fontWeight: 'bold',
                      backgroundColor: isCreating ? '#ccc' : '#0078d4',
                      color: 'white',
                      border: 'none',
                      borderRadius: '4px',
                      cursor: isCreating ? 'not-allowed' : 'pointer',
                      transition: 'background-color 0.2s'
                    }}
                  >
                    {isCreating ? 'Creating Survey...' : 'Create'}
                  </button> */}

              {message && (
                <div
                  style={{
                    marginTop: '20px',
                    padding: '15px',
                    borderRadius: '4px',
                    backgroundColor: messageType === 'success' ? '#d4edda' : '#f8d7da',
                    color: messageType === 'success' ? '#155724' : '#721c24',
                    border: `1px solid ${messageType === 'success' ? '#c3e6cb' : '#f5c6cb'}`,
                    fontWeight: '500'
                  }}
                >
                  {message}
                </div>
              )}

            </div>
          </div>
        </div >
        {!this.state.isExternal && (currentPage === 2 || isReadOnly) && (
          <div className={`col-md-12 ${styles.questionsPage}`}>
            <div className="CreateSurveyHeader">
              <div className="contact-us-subtitle"></div>
              <div className={styles.stepIndicator}>Step 2 of 2</div>
            </div>
            <div className="mt-3" style={{height: "100%"}}>
              <SurveyQuestionEditor
                questions={this.state.surveyQuestions}
                onChange={this.handleQuestionsChange}
                readOnly={questionsReadOnly}
                existingQuestionsReadOnly={Boolean(this.props.hasSurveyResponses)}
                viewOnly={isReadOnly}
                readOnlyMessage={this.props.hasSurveyResponses
                  ? 'This survey already has responses. Existing questions cannot be edited or removed.'
                  : undefined}
              />
              {message && (
                <div className={styles.questionError} role="alert">{message}</div>
              )}
              {!isReadOnly && <div className={styles.questionPageActions}>
                <button
                  type="button"
                  onClick={() => this.setState({ currentPage: 1, message: '', messageType: '' })}
                  disabled={isCreating || !!this.state.createdSurveyListId}
                >Back</button>
                <button
                  type="button"
                  className="contact-submit-btn"
                  onClick={this.props.isEditMode ? this.handleUpdateSurvey : this.handleCreateSurvey}
                  disabled={isCreating}
                >
                  {isCreating ? (this.props.isEditMode ? 'Saving...' : 'Creating...') : (this.props.isEditMode ? 'Save Survey' : 'Create Survey')}
                </button>
              </div>}
            </div>
          </div>
        )}
        {this.renderCalendarPortal()}


        {/* <div className="col-md-12 mt-4">
          <FilePicker
            bingAPIKey="<BING API KEY>"
            accepts={[".gif", ".jpg", ".jpeg", ".bmp", ".dib", ".tif", ".tiff", ".ico", ".png", ".jxr", ".svg"]}
            buttonIcon="FileImage"
            onSave={(filePickerResult: IFilePickerResult[]) => { this.setState({ filePickerResult }); console.log('Selected files:', filePickerResult); }}
            onChange={(filePickerResult: IFilePickerResult[]) => { this.setState({ filePickerResult }); console.log('Selected files:', filePickerResult);}}
            context={this.props.context}
            hideLinkUploadTab
            hideOneDriveTab
            hideWebSearchTab
            hideStockImages
            hideLocalUploadTab
            hideLocalMultipleUploadTab
            hideOrganisationalAssetTab
            hideRecentTab
            
          />
        </div> */}
      </section >
    );
  }

}
