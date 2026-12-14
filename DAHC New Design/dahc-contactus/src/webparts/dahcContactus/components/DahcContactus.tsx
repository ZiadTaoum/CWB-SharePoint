import * as React from "react";
import type { IDahcContactusProps } from "./IDahcContactusProps";

import { SPFI } from "@pnp/sp";
import { getSP } from "../pnpjsConfig";
const RECAPTCHA_V2_SITE_KEY = "6LeR1BksAAAAAGpG0-htokjmpKYF13glLD9LTa-V";
const MAX_MESSAGE_LENGTH = 500;
const INVALID_NAME_CHARACTERS = new RegExp('[^\\p{L}\\p{M} ]', 'gu');
const INVALID_MESSAGE_CHARACTERS = new RegExp('[^\\p{L}\\p{M} \\r\\n]', 'gu');
const MAX_FILE_SIZE = 5 * 1024 * 1024;
const ALLOWED_FILE_EXTENSIONS = ["jpeg", "jpg", "pdf", "png"];
declare const grecaptcha: any;
interface IContactReason {
  Id: number;
  Title: string;
  ArabicTitle?: string;
}

interface IContactUsState {
  isArabic: boolean;
  mapUrl: string;
  contactReasonDropdownOpen: boolean;

  fullName: string;
  contactReasonId: number | null;
  phone: string;
  email: string;
  message: string;
  arabicMessage: string;

  file: File[];
  reasons: IContactReason[];

  recaptchaToken: string;

  isSubmitting: boolean;
  successMessage: string | null;
  errorMessage: string | null;
  fieldErrors: { [fieldName: string]: string };
}

export default class DahcContactus extends React.Component<
  IDahcContactusProps,
  IContactUsState
> {
  private _sp: SPFI;
  private fileInput: HTMLInputElement | null = null;
  private contactReasonDropdownRef = React.createRef<HTMLDivElement>();

  constructor(props: IDahcContactusProps) {
    super(props);

    this._sp = getSP(this.props.context, "/English");

    this.state = {
      isArabic: false,
      mapUrl: props.MapUrl,
      contactReasonDropdownOpen: false,

      fullName: "",
      contactReasonId: null,
      phone: "",
      email: "",
      message: "",
      arabicMessage: "",

      file: [],
      reasons: [],

      recaptchaToken: "",

      isSubmitting: false,
      successMessage: null,
      errorMessage: null,
      fieldErrors: {},
    };

    this.handleSubmit = this.handleSubmit.bind(this);
  }

  // ----------------------------------------------------
  // LIFECYCLE
  // ----------------------------------------------------
  public async componentDidMount(): Promise<void> {
    document.addEventListener("mousedown", this.handleDocumentMouseDown);
    this.detectLanguage();

    // Load independent startup data in parallel so a reCAPTCHA script cannot
    // prevent the Contact Us Reasons request from starting.
    if (this.props.showCaptcha) {
      void this.loadRecaptchaV2();
    }
    await Promise.all([this.loadCurrentUser(), this.loadContactReasons()]);
  }

  public componentDidUpdate(previousProps: IDahcContactusProps): void {
    if (!previousProps.showCaptcha && this.props.showCaptcha) {
      void this.loadRecaptchaV2();
    }
  }

  public componentWillUnmount(): void {
    document.removeEventListener("mousedown", this.handleDocumentMouseDown);
  }

  private handleDocumentMouseDown = (event: MouseEvent): void => {
    if (
      this.state.contactReasonDropdownOpen &&
      this.contactReasonDropdownRef.current &&
      !this.contactReasonDropdownRef.current.contains(event.target as Node)
    ) {
      this.setState({ contactReasonDropdownOpen: false });
    }
  };

  private toggleContactReasonDropdown = (): void => {
    if (!this.state.isSubmitting) {
      this.setState((previousState) => ({
        contactReasonDropdownOpen: !previousState.contactReasonDropdownOpen,
      }));
    }
  };

  private handleContactReasonChange = (reason: IContactReason): void => {
    this.setState(
      {
        contactReasonId: reason.Id,
        contactReasonDropdownOpen: false,
      },
      () => this.clearFieldError("contactReason")
    );
  };

  // ----------------------------------------------------
  // LANGUAGE
  // ----------------------------------------------------
  private detectLanguage(): void {
    const url =
      this.props.context.pageContext.site.absoluteUrl +
      this.props.context.pageContext.site.serverRequestPath;

    const isArabic =
      url.toLowerCase().includes("/arabic") ||
      url.toLowerCase().includes("/ar/");

    this.setState({ isArabic });
  }

  // ----------------------------------------------------
  // reCAPTCHA v2 (EXPLICIT)
  // ----------------------------------------------------
  private loadRecaptchaV2(): Promise<void> {
    return new Promise((resolve) => {
      if ((window as any).grecaptcha) {
        this.renderRecaptcha();
        resolve();
        return;
      }

      const renderWhenReady = () => {
        this.renderRecaptcha();
        resolve();
      };

      if (document.getElementById("recaptcha-v2-script")) {
        const checkRecaptcha = window.setInterval(() => {
          if ((window as any).grecaptcha) {
            window.clearInterval(checkRecaptcha);
            renderWhenReady();
          }
        }, 100);
        window.setTimeout(() => {
          window.clearInterval(checkRecaptcha);
          if (!(window as any).grecaptcha) {
            this.setFieldError(
              "recaptcha",
              "Unable to load verification. Please refresh the page and try again."
            );
          }
          resolve();
        }, 10000);
        return;
      }

      const script = document.createElement("script");
      script.id = "recaptcha-v2-script";
      script.src = "https://www.google.com/recaptcha/api.js?render=explicit";
      script.async = true;
      script.defer = true;
      script.onload = renderWhenReady;
      script.onerror = () => {
        this.setFieldError(
          "recaptcha",
          "Unable to load verification. Please refresh the page and try again."
        );
        resolve();
      };

      document.body.appendChild(script);
    });
  }

  private renderRecaptcha(): void {
    if (!(window as any).grecaptcha) return;

    const container = document.getElementById("recaptcha-container");
    if (!container) return;

    if (container.dataset.rendered === "true") return;

    container.innerHTML = "";

    try {
      grecaptcha.render(container, {
        sitekey: RECAPTCHA_V2_SITE_KEY,
        callback: (token: string) => {
          this.setState((previousState) => ({
            recaptchaToken: token,
            fieldErrors: { ...previousState.fieldErrors, recaptcha: "" },
          }));
        },
        "expired-callback": () => {
          this.setState({ recaptchaToken: "" });
        },
      });
      container.dataset.rendered = "true";
    } catch (error) {
      console.error("Error rendering reCAPTCHA", error);
      this.setFieldError(
        "recaptcha",
        "Unable to load verification. Please refresh the page and try again."
      );
    }
  }

  // ----------------------------------------------------
  // DATA LOAD
  // ----------------------------------------------------
  private async loadCurrentUser(): Promise<void> {
    const user = this.props.context.pageContext.user;
    this.setState({
      fullName: user.displayName || "",
      email: (user as any).email || "",
    });
  }

  // ----------------------------------------------------
  // RENDER
  // -----------------------------------
  private async loadContactReasons(): Promise<void> {
    try {
      const items: any[] = await this._sp.web.lists
        .getByTitle("Contact Us Reasons")
        .items.select("Id", "Title", "ArabicTitle")
        .orderBy("Title", true)();

      this.setState({ reasons: items });
    } catch (error) {
      console.error("Error loading contact reasons", error);
      this.setState({
        errorMessage: this.state.isArabic
          ? "حدث خطأ عند تحميل قائمة الأسباب."
          : "Error loading contact reasons.",
      });
    }
  }

  private getValidFiles(files: File[]): File[] {
    const invalidFile = files.find((file) => {
      const extension = file.name.split(".").pop()?.toLowerCase();
      return (
        !extension ||
        ALLOWED_FILE_EXTENSIONS.indexOf(extension) === -1 ||
        file.size > MAX_FILE_SIZE
      );
    });

    if (invalidFile) {
      const extension = invalidFile.name.split(".").pop()?.toLowerCase();
      const errorText =
        !extension || ALLOWED_FILE_EXTENSIONS.indexOf(extension) === -1
          ? this.state.isArabic ?
            "تحميل الملف: الرجاء تحميل ملف بامتداد صالح (jpeg، jpg، pdf، png)" :
            "File Upload: Please upload a file with a valid extension (jpeg, jpg, pdf, png)"
          : this.state.isArabic ?
            "تحميل الملف: الرجاء تحميل ملف أصغر من 5 ميجابايت" :
            "File Upload: Please enter a file smaller than 5MB";

      this.setFieldError("file", errorText);
      if (this.fileInput) {
        this.fileInput.value = "";
      }
      return [];
    }

    this.setFieldError("file", "");
    this.setState({ errorMessage: null });
    return files;
  }

  private handleFileChange = (files: File[]): void => {
    const validFiles = this.getValidFiles(files);
    const invalidFile = files.find((file) => {
      const extension = file.name.split(".").pop()?.toLowerCase();
      return (
        !extension ||
        ALLOWED_FILE_EXTENSIONS.indexOf(extension) === -1 ||
        file.size > MAX_FILE_SIZE
      );
    });
    const invalidExtension = invalidFile
      ? invalidFile.name.split(".").pop()?.toLowerCase()
      : "";
    const fileError = invalidFile
      ? !invalidExtension || ALLOWED_FILE_EXTENSIONS.indexOf(invalidExtension) === -1
        ? this.state.isArabic ?
          "تحميل الملف: الرجاء تحميل ملف بامتداد صالح (jpeg، jpg، pdf، png)" :
          "File Upload: Please upload a file with a valid extension (jpeg, jpg, pdf, png)"
        : this.state.isArabic ?
          "تحميل الملف: الرجاء تحميل ملف أصغر من 5 ميجابايت" :
          "File Upload: Please enter a file smaller than 5MB"
      : "";

    this.setState({
      file: validFiles,
      fieldErrors: {
        ...this.state.fieldErrors,
        file: fileError,
      },
    });
  };

  private setFieldError = (fieldName: string, message: string): void => {
    this.setState((previousState) => ({
      fieldErrors: { ...previousState.fieldErrors, [fieldName]: message },
    }));
  };

  private clearFieldError = (fieldName: string): void => {
    this.setState((previousState) => ({
      fieldErrors: { ...previousState.fieldErrors, [fieldName]: "" },
    }));
  };


  private validateMessage = (fieldName: "message", value: string): void => {
    if (value.length > MAX_MESSAGE_LENGTH) {
      this.setFieldError(fieldName, this.state.isArabic ? "الرسالة يجب ألا تتجاوز 500 حرف." : "Message must not exceed 500 characters.");
    } else if (!value.trim()) {
      this.setFieldError(fieldName, this.state.isArabic ? "الرجاء إدخال الرسالة." : "Please Enter Message.");
    }
    else {
      this.clearFieldError(fieldName);
    }
  };

  private validatePhone = (value: string): string => {
    const numericValue = value.replace(/[^0-9]/g, "");
    if (!numericValue) {
      this.setFieldError("phone", this.state.isArabic ? "الرجاء إدخال رقم الهاتف." : "Please enter phone number.");
    } else if (numericValue !== value) {
      this.setFieldError("phone", this.state.isArabic ? "الرجاء إدخال رقم الهاتف بشكل صحيح." : "Please enter a valid phone number.");
    } else {
      this.clearFieldError("phone");
    }
    return numericValue;
  };

  private validateRequiredText = (fieldName: string, value: string): void => {
    if (!value.trim()) {
      this.setFieldError(fieldName, this.state.isArabic ? "الرجاء إدخال الاسم." : "Please enter name.");
    }
    else if (/\d/.test(value)) {
      this.setFieldError(fieldName, this.state.isArabic ? "الرجاء إدخال الاسم صحيح بدون ارقام." : "Please enter a valid name without numbers.");
    }
    else {
      this.clearFieldError(fieldName);
    }
  };

  private validateEmail = (value: string): void => {
    const emailPattern = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!value.trim()) {
      this.setFieldError("email", this.state.isArabic ? "الرجاء إدخال البريد الإلكتروني" :
        "Please enter an email");
    }
    else if (!emailPattern.test(value.trim())) {
      this.setFieldError("email", this.state.isArabic ? "الرجاء إدخال البريد الإلكتروني بشكل صحيح على سبيل المثال name@domain.com" :
        "Please enter your valid email eg: name@domain.com.");
    }
    else {
      this.clearFieldError("email");
    }
  };

  /**
   * SUBMIT
   * - يعمل INSERT على ليست "Contact Us"
   * - يبعث إيميل بعد النجاح
   */
  private async handleSubmit(e: React.FormEvent<HTMLFormElement>): Promise<void> {
    e.preventDefault();

    this.setState({
      isSubmitting: true,
      successMessage: null,
      errorMessage: null,
      fieldErrors: {},
    });
    try {
      const { fullName, contactReasonId, phone, email, message } = this.state;
      let token = "";
      let isThereError = false;
      if (this.props.showCaptcha) {
        const tokenInput = document.querySelector(
          "#recaptcha-container textarea[name='g-recaptcha-response']"
        ) as HTMLTextAreaElement | null;
        token = tokenInput?.value || "";
      }

      if (!fullName.trim()) {
        this.setState({ isSubmitting: false });
        this.setFieldError("fullName",
          this.state.isArabic ? "الرجاء إدخال الاسم." :
            "Please enter name.");
        isThereError = true;
      }

      if (!email.trim()) {
        this.setState({ isSubmitting: false });
        this.setFieldError("email",
          this.state.isArabic ? "الرجاء إدخال البريد الإلكتروني" :
            "Please enter an email");
        isThereError = true;
      }

      if (message.length > MAX_MESSAGE_LENGTH) {
        this.setState({
          isSubmitting: false

        });
        this.setFieldError("message",
          this.state.isArabic
            ? "يجب ألا تتجاوز الرسالة 500 حرف."
            : "Message must not exceed 500 characters."
        );
        isThereError = true;

      }
      else if (!message.trim()) {
        this.setState({ isSubmitting: false });
        this.setFieldError("message",
          this.state.isArabic ? "الرجاء إدخال الرسالة." : "Please enter your message."
        );
        isThereError = true;
      }

      if (!phone || /[^0-9]/.test(phone)) {
        this.setState({
          isSubmitting: false

        });
        this.setFieldError("phone",
          this.state.isArabic
            ? "الرجاء إدخال رقم الهاتف."
            : "Please enter a phone number.");
        isThereError = true;
      }

      // if (this.state.file.some((file: File) => {
      //   const extension = file.name.split(".").pop()?.toLowerCase();
      //   return (!extension ||
      //     ALLOWED_FILE_EXTENSIONS.indexOf(extension) === -1 ||
      //     file.size > MAX_FILE_SIZE
      //   );
      // })
      // ) {
      //   this.setState({
      //     isSubmitting: false

      //   });
      //   this.setFieldError(
      //     "file",
      //     this.state.isArabic ?
      //       "تحميل الملف: الرجاء تحميل ملف بامتداد صالح (jpeg، jpg، pdf، png)" :
      //       "File Upload: Please upload a file with a valid extension (jpeg, jpg, pdf, png)"
      //   );
      //   isThereError = true;
      // }
      // else if (this.state.file.length === 0) {
      //   this.setState({
      //     isSubmitting: false
      //   });
      //   this.setFieldError("file",
      //     this.state.isArabic ?
      //       "الرجاء تحميل ملف." :
      //       "Please upload a file."
      //   );
      //   isThereError = true;
      // }

      if (this.props.showCaptcha && !token) {
        this.setState({
          isSubmitting: false

        });
        this.setFieldError("recaptcha",
          this.state.isArabic
            ? "الرجاء تأكيد أنك لست روبوتاً."
            : "Please verify that you are not a robot."
        );
        isThereError = true;
      }

      if (!contactReasonId) {
        this.setState({
          isSubmitting: false

        });
        this.setFieldError("contactReason",
          this.state.isArabic
            ? "الرجاء اختيار سبب التواصل."
            : "Please select a contact reason."
        );
        isThereError = true;
      }


      if (isThereError) {
        return;
      }

      // const reason = reasons.find((r) => r.Id === contactReasonId);
      // const reasonTitle = reason
      //   ? this.state.isArabic && reason.ArabicTitle
      //     ? reason.ArabicTitle
      //     : reason.Title
      //   : "";

      // ⚠️ عدّلي أسماء الحقول حسب الـ Internal Name بالليست عندك
      const addResult = await this._sp.web.lists
        .getByTitle("Contact Us")
        .items.add({
          // Title عادة منستعمله كـ Full Name
          Title: fullName || "Contact Request",

          // لوك أب على Contact Us Reasons
          ContactReasonId: contactReasonId, // اسم الحقل اللّوك أب

          FullName: fullName,
          Phone: phone,
          Email: email,
          Message: message,
          // ArabicMessage: arabicMessage,
        });

      const itemId = addResult?.Id;
      if (this.state.file.length > 0) {
        for (const file of this.state.file) {
          await this._sp.web.lists
            .getByTitle("Contact Us")
            .items.getById(itemId)
            .attachmentFiles.add(file.name, file);
        }
      }

      // await this.sendNotificationEmail({
      //   itemId,
      //   fullName,
      //   email,
      //   phone,
      //   reasonTitle,
      //   message,
      //   arabicMessage,
      // });

      this.setState({
        isSubmitting: false,
        successMessage: this.state.isArabic
          ? "تم إرسال الرسالة بنجاح."
          : "Your message has been submitted successfully.",
        errorMessage: null,
        // إذا بتحبي تتركي البيانات بعد السبمت، شيلي هالريست
        message: "",
        arabicMessage: "",
        contactReasonId: null,
        phone: "",
        file: [],
      });

    } catch (error) {
      console.error("Error submitting contact us form", error);
      this.setState({
        isSubmitting: false,
        errorMessage: this.state.isArabic
          ? "حدث خطأ أثناء الإرسال. الرجاء المحاولة لاحقاً."
          : "Something went wrong while submitting. Please try again later.",
      });
    }
  }

  public render(): React.ReactElement<IDahcContactusProps> {
    const {
      isArabic,
      mapUrl,
      fullName,
      phone,
      email,
      message,
      // arabicMessage,
      contactReasonId,
      reasons,
      contactReasonDropdownOpen,
      isSubmitting,
      successMessage,
      errorMessage,
      fieldErrors,
    } = this.state;

    const t = {
      contactUsTitle: isArabic ? "تواصل معنا" : "Contact Us",
      ourLocation: isArabic ? "الخريطة" : "Our Location",
      fullNameLabel: isArabic ? "الاسم الكامل" : "Full Name",
      contactReasonLabel: isArabic ? "سبب التواصل" : "Contact Reason",
      selectReasonPlaceholder: isArabic ? "اختر سبب التواصل" : "Select a contact reason",
      phoneLabel: isArabic ? "رقم الهاتف" : "Phone Number",
      emailLabel: isArabic ? "البريد الإلكتروني" : "Email Address",
      messageLabel: isArabic ? "الرسالة" : "Message",
      // arabicMessageLabel: isArabic ? "الرسالة بالعربية" : "Arabic Message",
      submit: isArabic ? "إرسال" : "Submit",

      // ✅ Upload section
      uploadLabel: isArabic ? "إرفاق ملف" : "Upload File",
      uploadText: isArabic
        ? "اسحب الملف وأفلته هنا، أو اضغط للتصفح"
        : "Drag and drop file here, or click to browse",
      uploadMax: isArabic
        ? "الحد الأقصى لحجم الملف: 5 ميغابايت"
        : "Maximum file size: 5MB",
      selectedFiles: isArabic ? "الملف المرفق" : "Selected file",
    };

    const selectedReason = reasons.find((reason) => reason.Id === contactReasonId);
    const selectedReasonLabel = selectedReason
      ? isArabic && selectedReason.ArabicTitle
        ? selectedReason.ArabicTitle
        : selectedReason.Title
      : t.selectReasonPlaceholder;

    return (
      <div className="row dahc-contactus-wrapper">
        {/* FORM COLUMN */}
        <div className="col-md-7">
          <div className="contact-us-subtitle">{t.contactUsTitle}</div>

          <div className="mt-3 contact-us-box">
            <div >
              <div className="row">
                {/* Full Name */}
                <div className="col-md-6 mb-3">
                  <label className="contact-label">
                    {t.fullNameLabel} <span className="required">*</span>
                  </label>
                  <input
                    className={`form-control contact-input${fieldErrors.fullName ? " field-has-error" : ""}`}
                    type="text"
                    value={fullName}
                    placeholder={t.fullNameLabel}
                    onChange={(e) => {
                      const value = e.target.value.replace(INVALID_NAME_CHARACTERS, "");
                      this.setState({ fullName: value }, () =>
                        this.validateRequiredText("fullName", value)
                      );
                    }}
                    required
                  />
                  {fieldErrors.fullName && <div className="dynamic-error">{fieldErrors.fullName}</div>}
                </div>

                {/* Contact Reason */}
                <div className="col-md-6 mb-3">
                  <div className="contact-reason-dropdown" ref={this.contactReasonDropdownRef}>
                    <label className="contact-label">
                      {t.contactReasonLabel} <span className="required">*</span>
                    </label>
                    <div className={`custom-dropdown${contactReasonDropdownOpen ? " custom-dropdown--open" : ""}${isSubmitting ? " custom-dropdown--disabled" : ""}`}>
                      <button
                        type="button"
                        className={`custom-dropdown__button${fieldErrors.contactReason ? " field-has-error" : ""}`}
                        onClick={this.toggleContactReasonDropdown}
                        disabled={isSubmitting}
                        aria-expanded={contactReasonDropdownOpen}
                        aria-haspopup="listbox"
                      >
                        <span className={`custom-dropdown__value${!selectedReason ? " custom-dropdown__value--placeholder" : ""}`}>
                          {selectedReasonLabel}
                        </span>
                        <span className="custom-dropdown__arrow" aria-hidden="true">
                          <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                            <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                          </svg>
                        </span>
                      </button>
                      {contactReasonDropdownOpen && (
                        <div className="custom-dropdown__menu">
                          <ul className="custom-dropdown__list" role="listbox">
                            {reasons.map((reason) => {
                              const reasonLabel = isArabic && reason.ArabicTitle
                                ? reason.ArabicTitle
                                : reason.Title;
                              return (
                                <li
                                  key={reason.Id}
                                  className={`custom-dropdown__item${contactReasonId === reason.Id ? " custom-dropdown__item--selected" : ""}`}
                                  onClick={() => this.handleContactReasonChange(reason)}
                                  role="option"
                                  aria-selected={contactReasonId === reason.Id}
                                >
                                  {reasonLabel}
                                </li>
                              );
                            })}
                          </ul>
                        </div>
                      )}
                    </div>
                    {fieldErrors.contactReason && (
                      <div className="dynamic-error">{fieldErrors.contactReason}</div>
                    )}
                  </div>
                </div>

                {/* Phone */}
                <div className="col-md-6 mb-3">
                  <label className="contact-label">
                    {t.phoneLabel} <span className="required">*</span>
                  </label>
                  <input
                    type="tel"
                    className={`form-control contact-input${fieldErrors.phone ? " field-has-error" : ""}`}
                    inputMode="numeric"
                    pattern="[0-9]*"
                    value={phone}
                    placeholder={t.phoneLabel}
                    onChange={(e) =>
                      this.setState({ phone: this.validatePhone(e.target.value) })
                    }
                    required
                  />
                  {fieldErrors.phone && <div className="dynamic-error">{fieldErrors.phone}</div>}
                </div>

                {/* Email */}
                <div className="col-md-6 mb-3">
                  <label className="contact-label">
                    {t.emailLabel} <span className="required">*</span>
                  </label>
                  <input
                    className={`form-control contact-input${fieldErrors.email ? " field-has-error" : ""}`}
                    type="email"
                    value={email}
                    maxLength={50}
                    placeholder="name@domain.com"
                    onChange={(e) =>
                      this.setState({ email: e.target.value }, () =>
                        this.validateEmail(e.target.value)
                      )
                    }
                    required
                  />
                  {fieldErrors.email && <div className="dynamic-error">{fieldErrors.email}</div>}
                </div>

                {/* Message */}
                <div className="col-12 mb-3">
                  <label className="contact-label">
                    {t.messageLabel} <span className="required">*</span>
                  </label>
                  <textarea
                    className={`form-control contact-textarea${fieldErrors.message ? " field-has-error" : ""}`}
                    rows={4}
                    maxLength={MAX_MESSAGE_LENGTH}
                    value={message}
                    placeholder={t.messageLabel}
                    onChange={(e) => {
                      const value = e.target.value.replace(INVALID_MESSAGE_CHARACTERS, "");
                      this.setState({ message: value }, () =>
                        this.validateMessage("message", value)
                      );
                    }}
                    required
                  />
                  {fieldErrors.message && <div className="dynamic-error">{fieldErrors.message}</div>}
                </div>

                {/* Arabic Message */}
                {/* <div className="col-12 mb-4">
                  <label className="contact-label">
                    {t.arabicMessageLabel}
                  </label>
                  <textarea
                    className={`form-control contact-textarea${fieldErrors.arabicMessage ? " field-has-error" : ""}`}
                    rows={4}
                    maxLength={MAX_MESSAGE_LENGTH}
                    value={arabicMessage}
                    onChange={(e) =>
                      this.setState({ arabicMessage: e.target.value }, () =>
                        this.validateMessage("arabicMessage", e.target.value)
                      )
                    }
                  />
                  {fieldErrors.arabicMessage && (
                    <div className="dynamic-error">{fieldErrors.arabicMessage}</div>
                  )}
                </div> */}
                {/* Upload File */}
                <div className="col-12 mb-4">
                  <label className="contact-label">
                    {t.uploadLabel}
                  </label>

                  <div
                    className={`upload-dropzone${fieldErrors.file ? " field-has-error" : ""}`}
                    onClick={() => this.fileInput?.click()}
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={(e) => {
                      e.preventDefault();
                      const droppedFiles = Array.from(e.dataTransfer.files);
                      if (droppedFiles.length > 1) {
                        this.setState({ isSubmitting: false });
                        this.setFieldError("file",
                          this.state.isArabic ? "الرجاء تحميل ملف واحد فقط." :
                            "Please upload only one file.");
                      }
                      else {

                        this.handleFileChange([
                          ...droppedFiles
                        ]);

                      }

                    }}
                  >
                    <div className="upload-icon">
                      <svg
                        width="20"
                        height="20"
                        viewBox="0 0 24 24"
                        fill="none"
                        aria-hidden="true"
                      >
                        <path
                          d="M21.44 11.05l-9.19 9.19a6 6 0 01-8.49-8.49l9.19-9.19a4 4 0 015.66 5.66l-9.2 9.19a2 2 0 01-2.83-2.83l8.49-8.48"
                          stroke="currentColor"
                          strokeWidth="2"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      </svg>
                    </div>

                    <div className="upload-text">{t.uploadText}</div>
                    <div className="upload-max">{t.uploadMax}</div>
                  </div>

                  {fieldErrors.file && <div className="dynamic-error fileUploadError">{fieldErrors.file}</div>}

                  <input
                    type="file"
                    accept=".jpeg,.jpg,.pdf,.png"
                    style={{ display: "none" }}
                    ref={(ref) => (this.fileInput = ref)}
                    onChange={(e) =>
                      this.handleFileChange(
                        e.target.files ? Array.from(e.target.files) : []
                      )
                    }
                    required
                  />

                  {this.state.file.length > 0 && (
                    <div className="selected-file-wrap">
                      <div className="selected-file-label">{t.selectedFiles}:</div>
                      <div className="selected-file-list">
                        {this.state.file.map((f, i) => {
                          const sizeText =
                            f.size >= 1024 * 1024
                              ? `${(f.size / (1024 * 1024)).toFixed(2)} MB`
                              : f.size >= 1024
                                ? `${Math.round(f.size / 1024)} KB`
                                : `${f.size} B`;

                          return (
                            <div key={i} className="cv-current cv-selected" id={`cvCurrentWrap-selected-${Date.now()}-${i}`} style={{ display: "block" }}>
                              <div className="d-flex">
                                <div className="cv-selected-left d-flex gap-3 align-items-center">
                                  <div className="cv-icon" aria-hidden="true">
                                    <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                                      <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                                      <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                                    </svg>
                                  </div>
                                  <div className="d-flex flex-column gap-2">
                                    <div className="cv-filename">{f.name}</div>
                                    <div className="cv-filesize">{sizeText}</div>
                                  </div>
                                </div>
                                <div className="justify-content-end align-items-center d-flex gap-2">
                                  {/* <a
                                    className="cv-tile"
                                    href="#"
                                    rel="noopener"
                                    target="_blank"
                                    download={f.name}
                                    onClick={(e) => e.preventDefault()}
                                  >
                                    <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                                      <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70" />
                                    </svg>
                                  </a> */}
                                  <button type="button" className="cv-selected-clear" aria-label="Remove file" onClick={() => this.setState({ file: this.state.file.filter((_, fileIndex) => fileIndex !== i) })}>
                                    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                                      <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" strokeWidth="1.5" />
                                      <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                                    </svg>
                                  </button>
                                </div>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </div>

                {/* Google reCAPTCHA */}

                {/* I'm not a robot checkbox */}
                {/* <div className="col-12 mb-3">
                  <label style={{ display: "flex", alignItems: "center", gap: "10px" }}>
                    <input
                      type="checkbox"
                      checked={this.state.notRobot}
                      onChange={(e) => this.setState({ notRobot: e.target.checked })}
                      style={{ width: "18px", height: "18px" }}
                    />
                    <span style={{ fontSize: "15px" }}>
                      {isArabic ? "لستُ روبوتاً" : "I'm not a robot"}
                    </span>
                  </label>
                </div> */}
                {this.props.showCaptcha && (
                  <div className="col-12 mb-3">
                    <div
                      id="recaptcha-container"
                      className={`g-recaptcha${fieldErrors.recaptcha ? " field-has-error" : ""}`}
                    ></div>
                    {fieldErrors.recaptcha && (
                      <div className="dynamic-error">{fieldErrors.recaptcha}</div>
                    )}
                  </div>
                )}

                {/* Messages */}
                {successMessage && (
                  <div className="col-12 mb-2 contact-success">
                    {successMessage}
                  </div>
                )}
                {errorMessage && (
                  <div className="col-12 mb-2 contact-error">
                    {errorMessage}
                  </div>
                )}

                {/* Submit button */}
                <div className="col-12 d-flex justify-content-end">
                  <button
                    type="button"
                    className="contact-submit-btn"
                    disabled={isSubmitting}
                    onClick={(e) => this.handleSubmit(e as any)}
                  >
                    {isSubmitting
                      ? isArabic
                        ? "تقديم..."
                        : "Submitting…"
                      : t.submit}
                    <svg
                      width="13"
                      className="mx-3"
                      height="13"
                      viewBox="0 0 13 13"
                      fill="none"
                      xmlns="http://www.w3.org/2000/svg"
                    >
                      <path
                        d="M7.83259 5.16551L5.83259 7.16551M12.0246 0.519511C12.0879 0.49768 12.156 0.494088 12.2212 0.509144C12.2864 0.524199 12.346 0.557296 12.3933 0.604651C12.4406 0.652006 12.4736 0.711708 12.4886 0.776935C12.5035 0.842163 12.4998 0.910283 12.4779 0.973511L8.52859 12.2602C8.50496 12.3276 8.4616 12.3865 8.40413 12.429C8.34666 12.4715 8.27775 12.4958 8.20632 12.4986C8.13489 12.5015 8.06424 12.4829 8.00354 12.4451C7.94285 12.4073 7.8949 12.3522 7.86592 12.2868L5.71992 7.45884C5.68382 7.37856 5.61954 7.31428 5.53926 7.27818L0.711258 5.13151C0.646121 5.10243 0.591201 5.05448 0.553593 4.99387C0.515986 4.93325 0.497418 4.86275 0.500289 4.79148C0.50316 4.7202 0.527338 4.65142 0.5697 4.59403C0.612061 4.53663 0.670659 4.49326 0.737924 4.46951L12.0246 0.519511Z"
                        stroke="white"
                        stroke-linecap="round"
                        stroke-linejoin="round"
                      />
                    </svg>
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* MAP COLUMN */}
        {/* MAP COLUMN */}
        <div className="col-md-5 map-column-container">
          <div className="contact-us-subtitle">{t.ourLocation}</div>
          <div className="contact-map-wrapper mt-4">
            <iframe
              src={mapUrl}
              sandbox="allow-scripts allow-popups allow-popups-to-escape-sandbox"
              width="100%"
              // height="750"  <-- Remove or set to "100%"
              style={{ height: "100%", minHeight: "400px" }}
              frameBorder={0}
              aria-hidden="false"
              title="location map"
              onLoad={() => {
                var selectedButton = document.querySelector(`a[aria-label="Open in Maps (opens in new tab)"]`) as HTMLAnchorElement | null;
                if (selectedButton) {
                  selectedButton.addEventListener('click', () => {
                    window.open(selectedButton?.href, '_blank');
                  })
                }
              }}
            ></iframe>
          </div>
        </div>
      </div >
    );
  }
}




