import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import styles from './DhShareYourThoughts.module.scss';

export interface IDhShareYourThoughtsProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  currentUserDisplayName: string;
  defaultLanguage: 'en' | 'ar';
}

interface ILookupOption {
  id: number;
  title: string;
  arabicTitle?: string;
}

interface IState {
  language: 'en' | 'ar';
  firstName: string;
  lastName: string;
  ideaCategoryId: number | null;
  ideaTypeId: number | null;
  message: string;
  messageMaxLength: number;
  isAnonymous: boolean;
  isSubmitting: boolean;
  successMessage: string;
  errorMessage: string;
  ideaCategories: ILookupOption[];
  ideaTypes: ILookupOption[];
  typeChoices: Array<{ label: string; value: number }>;
  categoryChoices: Array<{ label: string; value: number }>;
  typeDropdownOpen: boolean;
  categoryDropdownOpen: boolean;
}

const LIST_MAIN = 'Share Your Thoughts';
const LIST_CATEGORIES = 'Idea Categories';
const LIST_TYPES = 'Idea Types';
// Unicode letters and combining marks support Arabic and accented names.
const NAME_PATTERN = new RegExp('^[\\p{L}\\p{M} ]+$', 'u');
const INVALID_NAME_CHARACTERS = new RegExp('[^\\p{L}\\p{M} ]', 'gu');

export default class DhShareYourThoughts
  extends React.Component<IDhShareYourThoughtsProps, IState> {

  private typeDropdownRef = React.createRef<HTMLDivElement>();
  private categoryDropdownRef = React.createRef<HTMLDivElement>();

  constructor(props: IDhShareYourThoughtsProps) {
    super(props);

    this.state = {
      language: props.defaultLanguage || 'en',
      firstName: '',
      lastName: '',
      ideaCategoryId: null,
      ideaTypeId: null,
      message: '',
      messageMaxLength: 550,
      isAnonymous: false,
      isSubmitting: false,
      successMessage: '',
      errorMessage: '',
      ideaCategories: [],
      ideaTypes: [],
      typeChoices: [],
      categoryChoices: [],
      typeDropdownOpen: false,
      categoryDropdownOpen: false
    };
  }

  private isArabicSite(): boolean {
    if (typeof window === 'undefined') return false;
    const url = window.location.href.toLowerCase();
    return url.includes('/arabic/') || url.includes('/ar/');
  }

  public componentDidMount(): void {
    const lang: 'en' | 'ar' = this.isArabicSite() ? 'ar' : this.props.defaultLanguage;
    this.setState({ language: lang }, () => {
      this.loadCategories();
      this.loadTypes();
    });

    document.addEventListener('click', this.handleDocumentClick);
  }

  public componentWillUnmount(): void {
    document.removeEventListener('click', this.handleDocumentClick);
  }

  private handleDocumentClick = (event: MouseEvent): void => {
    const target = event.target as Node;

    if (
      this.typeDropdownRef.current &&
      !this.typeDropdownRef.current.contains(target)
    ) {
      this.setState({ typeDropdownOpen: false });
    }

    if (
      this.categoryDropdownRef.current &&
      !this.categoryDropdownRef.current.contains(target)
    ) {
      this.setState({ categoryDropdownOpen: false });
    }
  };

  /** ALWAYS USE ENGLISH LIST URL */
  private getEnglishListUrl(listName: string): string {
    return `${this.props.siteUrl.replace('/Arabic', '/English')}/_api/web/lists/GetByTitle('${listName}')/items`;
  }

  private getOptionLabel(option: ILookupOption): string {
    const { language } = this.state;
    return language === 'ar' && option.arabicTitle ? option.arabicTitle : option.title;
  }

  private async loadCategories(): Promise<void> {
    try {
      const url = this.getEnglishListUrl(LIST_CATEGORIES);
      const res = await this.props.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await res.json();

      const ideaCategories: ILookupOption[] = (data.value || []).map((i: any) => ({
        id: i.Id,
        title: i.Title,
        arabicTitle: i.ArabicTitle
      }));

      var categoryChoices = this.isArabicSite() ? ideaCategories.sort((a, b) => (a.arabicTitle || '').localeCompare(b.arabicTitle || '')) : ideaCategories.sort((a, b) => a.title.localeCompare(b.title));
      this.setState({
        ideaCategories,
        categoryChoices: categoryChoices.map((category) => ({
          label: this.getOptionLabel(category),
          value: category.id
        }))
      });
    } catch {
      this.setState({ errorMessage: this.getLabel('errLoadCat') });
    }
  }

  private async loadTypes(): Promise<void> {
    try {
      const url = this.getEnglishListUrl(LIST_TYPES);
      const res = await this.props.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await res.json();

      const ideaTypes: ILookupOption[] = (data.value || []).map((i: any) => ({
        id: i.Id,
        title: i.Title,
        arabicTitle: i.ArabicTitle
      }));

      var typeChoices = this.isArabicSite() ? ideaTypes.sort((a, b) => (a.arabicTitle || '').localeCompare(b.arabicTitle || '')) : ideaTypes.sort((a, b) => a.title.localeCompare(b.title));

      this.setState({
        ideaTypes,
        typeChoices: typeChoices.map((type) => ({
          label: this.getOptionLabel(type),
          value: type.id
        }))
      });
    } catch {
      this.setState({ errorMessage: this.getLabel('errLoadType') });
    }
  }

  private _toggleTypeDropdown = (): void => {
    if (this.state.isSubmitting) return;
    this.setState((prevState) => ({
      typeDropdownOpen: !prevState.typeDropdownOpen,
      categoryDropdownOpen: false
    }));
  };

  private _toggleCategoryDropdown = (): void => {
    if (this.state.isSubmitting) return;
    this.setState((prevState) => ({
      categoryDropdownOpen: !prevState.categoryDropdownOpen,
      typeDropdownOpen: false
    }));
  };

  private _handleTypeChange = (choice: { label: string; value: number }): void => {
    this.setState({
      ideaTypeId: choice.value,
      typeDropdownOpen: false,
      errorMessage: ''
    });
  };

  private _handleCategoryChange = (choice: { label: string; value: number }): void => {
    this.setState({
      ideaCategoryId: choice.value,
      categoryDropdownOpen: false,
      errorMessage: ''
    });
  };

  private validateForm(): boolean {
    const {
      firstName,
      lastName,
      ideaCategoryId,
      ideaTypeId,
      message,
      isAnonymous,
      language,
      messageMaxLength
    } = this.state;

    if (!isAnonymous && !firstName.trim()) {
      this.setState({
        errorMessage:
          language === 'en'
            ? 'Please enter first name.'
            : 'يرجى إدخال الاسم الأول.'
      });
      return false;
    }

    if(!isAnonymous &&  !lastName.trim()) {
      this.setState({
        errorMessage:
          language === 'en'
            ? 'Please enter last name.'
            : 'يرجى إدخال اسم العائلة.'
      });
      return false;
    }

    if (!isAnonymous && (!NAME_PATTERN.test(firstName) || !NAME_PATTERN.test(lastName))) {
      this.setState({ errorMessage: this.getLabel('errNameCharacters') });
      return false;
    }

    if (!ideaTypeId) {
      this.setState({
        errorMessage:
          language === 'en'
            ? 'Please select a type.'
            : 'يرجى اختيار النوع.'
      });
      return false;
    }

    if (!ideaCategoryId) {
      this.setState({
        errorMessage:
          language === 'en'
            ? 'Please select a category.'
            : 'يرجى اختيار الفئة.'
      });
      return false;
    }

    if (!message.trim()) {
      this.setState({
        errorMessage:
          language === 'en'
            ? 'Please enter your message.'
            : 'يرجى إدخال رسالتك.'
      });
      return false;
    }

    if (message.length > messageMaxLength) {
      this.setState({
        errorMessage:
          language === 'en'
            ? `Message cannot exceed ${messageMaxLength} characters.`
            : `لا يمكن أن تتجاوز الرسالة ${messageMaxLength} حرفًا.`
      });
      return false;
    }

    this.setState({ errorMessage: '' });
    return true;
  }

  private async handleSubmit(e: React.FormEvent<HTMLFormElement>): Promise<void> {
    e.preventDefault();
    if (!this.validateForm()) return;

    this.setState({ isSubmitting: true, successMessage: '', errorMessage: '' });

    const {
      firstName,
      lastName,
      ideaCategoryId,
      ideaTypeId,
      message,
      isAnonymous
    } = this.state;

    const body: any = {
      Title: this.getLabel('title'),
      IdeaDescription: message,
      SubmissionDate: new Date().toISOString(),
      ProcessStatus: 'Pending',
      IsAnonymous: isAnonymous
    };

    if (!isAnonymous) {
      body.FirstName = firstName;
      body.LastName = lastName;
      body.SubmittedBy = this.props.currentUserDisplayName;
    } else {
      body.FirstName = '';
      body.LastName = '';
      body.SubmittedBy = 'Anonymous';
    }

    body.IdeaCategoryId = ideaCategoryId;
    body.IdeaTypeId = ideaTypeId;

    const url = this.getEnglishListUrl(LIST_MAIN);

    try {
      const res = await this.props.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata'
          },
          body: JSON.stringify(body)
        }
      );

      if (res.ok) {
        this.setState({
          successMessage: this.getLabel('success'),
          isSubmitting: false,
          firstName: '',
          lastName: '',
          ideaCategoryId: null,
          ideaTypeId: null,
          message: '',
          isAnonymous: false
        });

        setTimeout(() => this.setState({ successMessage: '' }), 5000);
      } else {
        this.setState({
          errorMessage: this.getLabel('errSubmit'),
          isSubmitting: false
        });
      }
    } catch {
      this.setState({
        errorMessage: this.getLabel('errSubmit'),
        isSubmitting: false
      });
    }
  }

  private getLabel(key: string): string {
    const { language } = this.state;

    const labels: any = {
      errNameCharacters: {
        en: 'First and last names may contain only letters and spaces. Numbers and special characters are not allowed.',
        ar: 'يجب أن يحتوي الاسم الأول واسم العائلة على حروف ومسافات فقط. لا يُسمح بالأرقام أو الرموز الخاصة.'
      },
      title: { en: 'Share Your Thoughts', ar: 'شارك أفكارك' },
      subtitle: {
        en: 'Post your thought today what seems small now could become the next big improvement for everyone.',
        ar: 'شارك فكرتك اليوم؛ ما يبدو صغيراً الآن قد يصبح التحسين الكبير التالي للجميع.'
      },
      firstName: { en: 'First Name', ar: 'الاسم الأول' },
      lastName: { en: 'Last Name', ar: 'اسم العائلة' },
      category: { en: 'Select a Category', ar: 'اختر الفئة' },
      type: { en: 'Select a Type', ar: 'اختر النوع' },
      categoryPlaceholder: { en: 'Choose a category', ar: 'اختر فئة' },
      typePlaceholder: { en: 'Choose a type', ar: 'اختر نوعاً' },
      message: { en: 'Share your thought…', ar: 'شارك فكرتك…' },
      messagePlaceholder: { en: 'Share your thought', ar: 'شارك فكرتك' },
      submit: { en: 'Submit', ar: 'إرسال' },
      anonymous: { en: 'Anonymous User', ar: 'مستخدم مجهول' },
      errLoadCat: { en: 'Failed to load categories.', ar: 'فشل في تحميل الفئات.' },
      errLoadType: { en: 'Failed to load types.', ar: 'فشل في تحميل الأنواع.' },
      errSubmit: { en: 'Error submitting your idea.', ar: 'حدث خطأ أثناء إرسال فكرتك.' },
      success: { en: 'Thank you! Your idea has been submitted.', ar: 'شكراً لك! تم إرسال فكرتك بنجاح.' }
    };

    return labels[key]?.[language] || key;
  }

  public render(): React.ReactElement<IDhShareYourThoughtsProps> {
    const {
      language,
      isAnonymous,
      ideaCategoryId,
      ideaTypeId,
      isSubmitting,
      message,
      messageMaxLength,
      successMessage,
      errorMessage,
      typeChoices,
      categoryChoices,
      typeDropdownOpen,
      categoryDropdownOpen
    } = this.state;

    

    const dir = language === 'ar' ? 'rtl' : 'ltr';
    const textAlign = language === 'ar' ? 'right' : 'left';
    const typePlaceholder = this.getLabel('typePlaceholder');
    const categoryPlaceholder = this.getLabel('categoryPlaceholder');
    const selectedType = ideaTypeId !== null
      ? typeChoices.find((choice) => choice.value === ideaTypeId)?.label ?? typePlaceholder
      : typePlaceholder;
    const selectedCategory = ideaCategoryId !== null
      ? categoryChoices.find((choice) => choice.value === ideaCategoryId)?.label ?? categoryPlaceholder
      : categoryPlaceholder;

    return (
      <section className={styles.sytBg} style={{ direction: dir }}>
        <div className={styles.sytGrid}>

          {/* LEFT SIDE */}
          <article className={styles.sytLeftCont}>
            <h2 className={styles.sytTitle} style={{ textAlign }}>
              {this.getLabel('title')}
            </h2>

            <p className={styles.sytPara} style={{ textAlign }}>
              {this.getLabel('subtitle')}
            </p>

            <img
            // "/Assets/DubaiHealth/images/syt_img%201.png?csf=1&web=1"
              src={`${this.props.siteUrl.replace("/English", "")}/Assets/DubaiHealth/images/syt_img%201.png?csf=1&web=1`}
              className={styles.sytImage}
            />
          </article>

          {/* RIGHT SIDE FORM */}
          <article className={styles.sytRightCont}>
            <form className={styles.sytForm} onSubmit={(e) => this.handleSubmit(e)}>

              {/* FIRST + LAST NAME */}
              {!isAnonymous && (
                <div className={styles.sytRowTwo}>
                  <div className={styles.sytField}>
                    <label className={styles.inputLabel}>{this.getLabel('firstName')}</label>
                    <input
                      className={styles.formInput}
                      type="text"
                      placeholder={language === 'ar' ? 'أدخل الاسم الأول' : 'Enter first name'}
                      value={this.state.firstName}
                      maxLength={50}
                      onChange={(e) => this.setState({ firstName: e.target.value.replace(INVALID_NAME_CHARACTERS, '') })}
                    />
                  </div>

                  <div className={styles.sytField}>
                    <label className={styles.inputLabel}>{this.getLabel('lastName')}</label>
                    <input
                      className={styles.formInput}
                      type="text"
                      placeholder={language === 'ar' ? 'أدخل اسم العائلة' : 'Enter last name'}
                      value={this.state.lastName}
                      maxLength={50}
                      onChange={(e) => this.setState({ lastName: e.target.value.replace(INVALID_NAME_CHARACTERS, '') })}
                    />
                  </div>
                </div>
              )}

              {/* TYPE + CATEGORY */}
              <div className={styles.formRow}>
                <div className={styles.selectWrapper} ref={this.typeDropdownRef}>
                  <label className="TypeLabel">
                    {this.isArabicSite() ? 'النوع' : 'Type'}
                  </label>
                  <div className={`custom-dropdown ${typeDropdownOpen ? 'custom-dropdown--open' : ''} ${isSubmitting ? 'custom-dropdown--disabled' : ''}`}>
                    <button
                      type="button"
                      className="custom-dropdown__button"
                      onClick={this._toggleTypeDropdown}
                      disabled={isSubmitting}
                      aria-expanded={typeDropdownOpen}
                      aria-haspopup="listbox"
                    >
                      <span className={`custom-dropdown__value ${selectedType === typePlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                        {selectedType}
                      </span>
                      <span className="custom-dropdown__arrow">
                        <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                        </svg>
                      </span>
                    </button>
                    {typeDropdownOpen && (
                      <div className="custom-dropdown__menu">
                        <ul className="custom-dropdown__list" role="listbox">

                          <li
                            key={0}
                            className={`custom-dropdown__item ${selectedType === typePlaceholder ? 'custom-dropdown__item--selected' : ''}`}
                            onClick={() => this._handleTypeChange({ label: typePlaceholder, value: 0 })}
                            role="option"
                            aria-selected={selectedType === typePlaceholder}
                          >
                            {typePlaceholder}
                          </li>
                          {typeChoices.map((choice, index) => (
                            <li
                              key={index + 1}
                              className={`custom-dropdown__item ${selectedType === choice.label ? 'custom-dropdown__item--selected' : ''}`}
                              onClick={() => this._handleTypeChange(choice)}
                              role="option"
                              aria-selected={selectedType === choice.label}
                            >
                              {choice.label}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}
                  </div>
                </div>

                <div className={styles.selectWrapper} ref={this.categoryDropdownRef}>
                  <label className="CategoryLabel">
                    {this.isArabicSite() ? 'الفئة' : 'Category'}
                  </label>
                  <div className={`custom-dropdown ${categoryDropdownOpen ? 'custom-dropdown--open' : ''} ${isSubmitting ? 'custom-dropdown--disabled' : ''}`}>
                    <button
                      type="button"
                      className="custom-dropdown__button"
                      onClick={this._toggleCategoryDropdown}
                      disabled={isSubmitting}
                      aria-expanded={categoryDropdownOpen}
                      aria-haspopup="listbox"
                    >
                      <span className={`custom-dropdown__value ${selectedCategory === categoryPlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                        {selectedCategory}
                      </span>
                      <span className="custom-dropdown__arrow">
                        <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                          <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                        </svg>
                      </span>
                    </button>
                    {categoryDropdownOpen && (
                      <div className="custom-dropdown__menu">
                        <ul className="custom-dropdown__list" role="listbox">
                          <li
                            key={0}
                            className={`custom-dropdown__item ${selectedCategory === categoryPlaceholder ? 'custom-dropdown__item--selected' : ''}`}
                            onClick={() => this._handleCategoryChange({ label: categoryPlaceholder, value: 0 })}
                            role="option"
                            aria-selected={selectedCategory === categoryPlaceholder}
                          >
                            {categoryPlaceholder}
                          </li>
                          {categoryChoices.map((choice, index) => (
                            <li
                              key={index + 1}
                              className={`custom-dropdown__item ${selectedCategory === choice.label ? 'custom-dropdown__item--selected' : ''}`}
                              onClick={() => this._handleCategoryChange(choice)}
                              role="option"
                              aria-selected={selectedCategory === choice.label}
                            >
                              {choice.label}
                            </li>
                          ))}
                        </ul>
                      </div>
                    )}
                  </div>
                </div>
              </div>

              {/* MESSAGE */}
              <div className={styles.sytField}>
                <label className={styles.inputLabel}>{this.getLabel('message')}</label>
                <textarea
                  className={`${styles.formInput} ${styles.inputTextarea}`}
                  maxLength={messageMaxLength}
                  value={message}
                  onInput={(e: React.ChangeEvent<HTMLTextAreaElement>) => {
                    const newValue = e.target.value.replace(/[^a-zA-Z0-9\u0600-\u06FF\s]/g, "");
                    this.setState({ message: newValue });
                  }}
                  //onChange={(e) => this.setState({ message: e.target.value })}
                  placeholder={this.getLabel('messagePlaceholder')}
                />
                <div className={styles.sytCharCount}>
                  {message.length} / {messageMaxLength} {this.isArabicSite() ? 'حرفًا' : 'Character'}
                </div>
              </div>

              {/* ANONYMOUS CHECKBOX */}
              <div className={styles.sytField}>
                <label className={styles.sytCheckboxLabel}>
                  <input
                    type="checkbox"
                    checked={isAnonymous}
                    onChange={(e) => this.setState({ isAnonymous: e.target.checked })}
                  />
                  {this.getLabel('anonymous')}
                </label>
              </div>

              {/* SUBMIT BUTTON — EN RIGHT / AR LEFT */}
              <div
                className={styles.sytSubmitRow}
                style={{ justifyContent: language === 'ar' ? 'flex-start' : 'flex-end' }}
              >
                <button
                  type="submit"
                  className={styles.inputSubmitBtn}
                  disabled={isSubmitting}
                >
                  {isSubmitting ? '...' : this.getLabel('submit')}
                </button>
              </div>
            </form>

            {/* SUCCESS + ERROR */}
            <div className={styles.sytMessageContainer}>
              {successMessage && (
                <div className={styles.sytSuccessAnimated}>
                  {/* <div className={styles.sytSuccessIcon}>✔</div> */}
                  <div className={styles.sytSuccessText}>{successMessage}</div>
                </div>
              )}

              {errorMessage && (
                <div className={styles.sytAlertError}>{errorMessage}</div>
              )}
            </div>
          </article>
        </div>
      </section>
    );
  }
}
