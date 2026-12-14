import { Log } from '@microsoft/sp-core-library';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import introJs from 'intro.js';
import 'intro.js/minified/introjs.min.css';
import styles from './QuickTourApplicationCustomizer.module.scss';


// type ScrollContainer = HTMLElement | Document;

// function isDocument(n: any): n is Document {
//   return n && typeof n === 'object' && n.nodeType === Node.DOCUMENT_NODE;
// }

const LOG_SOURCE: string = 'QuickTourApplicationCustomizer';

export interface IQuickTourApplicationCustomizerProperties {
  testMessage: string;
  buttonPosition?: string; // Optional property to control button position 
}

export interface IUserTourState {
  userEmail: string;
  userName: string;
  tourStatus: 'never_shown' | 'completed' | 'skipped'; // Choice field values
  lastUpdated: Date | string; // Date field - can be Date object or ISO string
}

export default class QuickTourApplicationCustomizer
  extends BaseApplicationCustomizer<IQuickTourApplicationCustomizerProperties> {


  private _tourButton: HTMLElement | null = null;
  public static _instance: QuickTourApplicationCustomizer | null = null;
  private _buttonCreated: boolean = false; // Flag to track if a button has been created
  private _tourStarted: boolean = false; // Flag to track if tour has been started
  private _tourInitialized: boolean = false; // NEW: Prevent multiple initialization attempts
  private _isArabic: boolean = false; // Flag to track if current page is Arabic
  private static readonly TOUR_USER_REGISTRY = 'Tour User Registry'; // Central storage for all user tour states
  private static readonly TOUR_LIST_NAME = 'Tour User Registry'; // SharePoint list name for tour user states
  private static readonly TOUR_STEPS_LIST_NAME = 'Tour Steps Configuration'; // SharePoint list name for steps config

  // Cache for step texts loaded from SharePoint list (one row per step per language)
  // Structure: { [stepKey]: { en: { title, text }, ar: { title, text }, order?: number, show?: boolean } }
  private _stepsContentCache: {
    [stepKey: string]: {
      en?: { title?: string; text?: string };
      ar?: { title?: string; text?: string };
      order?: number;
      show?: boolean;
    };
  } = {};

  private _currentIntroInstance: any = null;

  /**
   * Check if current viewport is mobile/tablet (<= 1120px)
   */
  private _isMobile(): boolean {
    return window.innerWidth <= 1120 || (typeof window.matchMedia === 'function' && window.matchMedia('(max-width: 1120px)').matches);
  }

  public onInit(): Promise<void> {
    // console.log('QuickTour: onInit called with properties', this.properties);
    Log.info(LOG_SOURCE, `Initialized Quick Tour Extension`);
    // console.log('QuickTour: Extension initialized');

    // Updated URL checking to work only on specific English and Arabic homepages
    // This handles URLs with query parameters (?web=1) and hash fragments (#)
    const currentUrl = window.location.pathname.toLowerCase();
    const baseUrl = currentUrl.split('?')[0].split('#')[0]; // Remove query params and hash fragments

    // Dynamic URL construction based on current site context
    const siteUrl = this.context.pageContext.site.absoluteUrl;
    const sitePath = new URL(siteUrl).pathname.toLowerCase();
    const allowedBaseUrls = [
      `${sitePath}/english/sitepages/home.aspx`,
      `${sitePath}/arabic/sitepages/home.aspx`
    ];

    // Check if current base URL exactly matches any of the allowed URLs
    let isAllowedUrl = false;
    for (let i = 0; i < allowedBaseUrls.length; i++) {
      const allowedUrl = allowedBaseUrls[i].toLowerCase();
      if (baseUrl === allowedUrl) {
        isAllowedUrl = true;
        // Set Arabic flag if on Arabic URL
        this._isArabic = allowedUrl.includes('/arabic/');
        break;
      }
    }

    if (!isAllowedUrl) {
      // console.log("Skip tour: Current page is not a target page for QuickTour. Extension will not run.");
      // console.log('QuickTour: Not on target pages, extension will not run.');
      // console.log('Current URL:', currentUrl);
      //return Promise.resolve();
    }

    // Store instance reference
    QuickTourApplicationCustomizer._instance = this;

    // Expose tour function globally with proper type assertion
    (window as any).startQuickTour = () => {
      if (QuickTourApplicationCustomizer._instance && !this._tourStarted) {
        // console.log('QuickTour: Manual tour start triggered');
        QuickTourApplicationCustomizer._instance._startTour();
      }
    };

    // Expose function to create tour button anywhere
    (window as any).createTourButton = (elementSelector: string) => {
      if (QuickTourApplicationCustomizer._instance && !this._buttonCreated) {
        // console.log(`QuickTour: Creating tour button in ${elementSelector}`);
        QuickTourApplicationCustomizer._instance._createCustomTourButton(elementSelector);
      }
    };

    // Handle initialization with improved timing for the new header structure
    setTimeout(async () => {
      // First ensure SharePoint list exists
      await this._ensureSharePointList();
      
      // Ensure the TourStepsConfig list has the Show field
      await this._ensureTourStepsConfigFields();
      
      // Load step texts from the configuration list. Do not start with hardcoded content.
      try {
        await this._loadStepsConfigFromList();
      } catch (error) {
        // console.error('QuickTour: Initialization stopped because Tour Steps Configuration could not be loaded.', error);
        return;
      }
      
      // Then initialize tour components
      await this._initializeTourComponents();
    }, 1500); // Increased delay for SharePoint page load

    // Listen for window resize to handle transitions between mobile and desktop
    window.addEventListener('resize', () => {
      if (this._isMobile()) {
        if (this._tourStarted) {
          this._cleanupTour();
          this._tourStarted = false;
        }
      } else if (!this._tourInitialized) {
        this._initializeTourComponents();
      }
    });

    return Promise.resolve();
  }

  /**
   * Get localized text based on current language
   */
  private _getLocalizedText(key: string): string {
    const translations: { [key: string]: { en: string; ar: string } } = {
      // Button titles
      'tourButtonTitle': {
        en: "Take a tour of the site",
        ar: "جولة في الموقع"
      },
      'tourButtonTitleShort': {
        en: "Take a tour",
        ar: "جولة"
      },
      'showTourAgain': {
        en: "Show tour again",
        ar: "عرض الجولة مرة أخرى"
      },
      
      // Tour step titles and content
      'welcomeTitle': {
        en: 'Welcome',
        ar: 'مرحبا'
      },
      'welcomeIntro': {
        en: "Welcome to the Dubai Health portal! Let us guide you through the main features and sections available to you.",
        ar: "مرحباً بك في بوابة صحة دبي! دعنا نرشدك عبر الميزات والأقسام الرئيسية المتاحة لك."
      },
      'logoTitle': {
        en: 'Dubai Health Logo',
        ar: 'شعار صحة دبي'
      },
      'logoIntro': {
        en: "This is the Dubai Health logo, your gateway home. Click it anytime to return to the main homepage from anywhere in the portal.",
        ar: "هذا هو شعار صحة دبي، بوابتك للصفحة الرئيسية. انقر عليه في أي وقت للعودة إلى الصفحة الرئيسية من أي مكان في البوابة."
      },
      'navigationTitle': {
        en: 'Navigation Menu',
        ar: 'قائمة التنقل'
      },
      'navigationIntro': {
        en: "Your main navigation menu with key sections: Home, Workspaces, My Workspace, and Dashboard. Use these to navigate between different areas of the portal.",
        ar: "قائمة التنقل الرئيسية مع الأقسام الرئيسية: الرئيسية، مساحات العمل، مساحة العمل الخاصة بي، ولوحة التحكم. استخدم هذه للتنقل بين المناطق المختلفة في البوابة."
      },
      'searchTitle': {
        en: 'Search',
        ar: 'البحث'
      },
      'searchIntro': {
        en: "Use this search box to quickly find content, documents, people, and information across the entire Dubai Health portal.",
        ar: "استخدم مربع البحث هذا للعثور بسرعة على المحتوى والوثائق والأشخاص والمعلومات عبر بوابة صحة دبي بأكملها."
      },
      'prayerTitle': {
        en: 'Prayer Times',
        ar: 'أوقات الصلاة'
      },
      'prayerIntro': {
        en: "Stay connected with your faith. View current and upcoming prayer times for Dubai, helping you plan your day around your spiritual commitments.",
        ar: "ابق متصلاً بإيمانك. اعرض أوقات الصلاة الحالية والقادمة لدبي، مما يساعدك على تخطيط يومك حول التزاماتك الروحية."
      },
      'weatherTitle': {
        en: 'Weather',
        ar: 'الطقس'
      },
      'weatherIntro': {
        en: "Check current weather conditions in Dubai including temperature, humidity, and wind information to plan your day accordingly.",
        ar: "تحقق من الأحوال الجوية الحالية في دبي بما في ذلك درجة الحرارة والرطوبة ومعلومات الرياح لتخطيط يومك وفقاً لذلك."
      },
      'quickTourTitle': {
        en: 'Quick Tour',
        ar: 'جولة سريعة'
      },
      'quickTourIntro': {
        en: "This is the Quick Tour button that you're using right now! You can always click it to restart this guided tour and explore the portal features again.",
        ar: "هذا هو زر الجولة السريعة الذي تستخدمه الآن! يمكنك دائماً النقر عليه لإعادة تشغيل هذه الجولة المرشدة واستكشاف ميزات البوابة مرة أخرى."
      },
      'starPointsTitle': {
        en: 'Star Points & Rewards',
        ar: 'النقاط النجمية والمكافآت'
      },
      'starPointsIntro': {
        en: "Track your star points and view available rewards. Earn points through various activities and redeem them for exciting rewards and benefits.",
        ar: "تتبع نقاطك النجمية واعرض المكافآت المتاحة. اكسب النقاط من خلال أنشطة مختلفة واستبدلها بمكافآت ومزايا مثيرة."
      },
      'translationTitle': {
        en: 'Language Switcher',
        ar: 'مبدل اللغة'
      },
      'translationIntro': {
        en: "Switch between Arabic and English languages instantly. The portal supports both languages to ensure you can access information in your preferred language.",
        ar: "تبديل بين اللغتين العربية والإنجليزية فوراً. تدعم البوابة كلا اللغتين لضمان وصولك للمعلومات باللغة المفضلة لديك."
      },
      'profileTitle': {
        en: 'Profile & Settings',
        ar: 'الملف الشخصي والإعدادات'
      },
      'profileIntro': {
        en: "Access your profile information and account settings. Here you can also securely logout when you're finished using the portal.",
        ar: "الوصول إلى معلومات ملفك الشخصي وإعدادات الحساب. يمكنك أيضاً تسجيل الخروج بأمان عند الانتهاء من استخدام البوابة."
      },
      'newsTitle': {
        en: 'Latest News',
        ar: 'آخر الأخبار'
      },
      'newsIntro': {
        en: "Stay informed with the latest news and updates from Dubai Health. This section features filtering options to sort news, a 'View All' button to see more articles, and interactive features like comments and likes to engage with the content.",
        ar: "ابق مطلعاً على آخر الأخبار والتحديثات من صحة دبي. يحتوي هذا القسم على خيارات تصفية لترتيب الأخبار، وزر 'عرض الكل' لرؤية المزيد من المقالات، وميزات تفاعلية مثل التعليقات والإعجابات للتفاعل مع المحتوى."
      },
      'quickLinksTitle': {
        en: 'Quick Links',
        ar: 'الروابط السريعة'
      },
      'quickLinksIntro': {
        en: "Your productivity hub! Quick links provide instant access to frequently used applications and tools. Features include a 'View All' option to see more links and the ability to favorite links for even quicker access to your most-used resources.",
        ar: "مركز الإنتاجية الخاص بك! توفر الروابط السريعة وصولاً فورياً للتطبيقات والأدوات المستخدمة بكثرة. تشمل الميزات خيار 'عرض الكل' لرؤية المزيد من الروابط وإمكانية إضافة الروابط للمفضلة للوصول الأسرع لمواردك الأكثر استخداماً."
      },
      'eventsTitle': {
        en: 'Upcoming Events',
        ar: 'الأحداث القادمة'
      },
      'eventsIntro': {
        en: "Discover upcoming events, conferences, training sessions, and important dates within Dubai Health. Stay engaged with professional development and team activities.",
        ar: "اكتشف الأحداث القادمة والمؤتمرات وجلسات التدريب والتواريخ المهمة في صحة دبي. ابق منخرطاً في التطوير المهني وأنشطة الفريق."
      },
      // Notifications
      'notificationsTitle': {
        en: 'Notifications',
        ar: 'الإشعارات'
      },
      'notificationsIntro': {
        en: 'See your latest notifications and alerts. Click here to review updates and actions that need your attention.',
        ar: 'اطّلع على أحدث الإشعارات والتنبيهات. انقر هنا لمراجعة التحديثات والإجراءات التي تتطلب انتباهك.'
      },
      
      // Intro.js labels
      'doneLabel': {
        en: "Got it!",
        ar: "فهمت!"
      },
      'nextLabel': {
        en: "Next",
        ar: "التالي"
      },
      'finishLabel': {
        en: "Finish",
        ar: "إنهاء"
      },
      'prevLabel': {
        en: "Back",
        ar: "السابق"
      },
      'skipLabel': {
        en: "Skip",
        ar: "تخطي"
      }
    };

    const translation = translations[key];
    if (!translation) {
      // console.warn(`Translation not found for key: ${key}`);
      return key;
    }

    return this._isArabic ? translation.ar : translation.en;
  }

  /**
   * Load step titles/texts from SharePoint list 'TourStepsConfig'.
   * Expected fields per item (one row per step):
   * - StepKey (Text): logical key like 'logo', 'navigation', 'welcome', etc. (also accepts 'Step')
   * - Title (Text), Description (Multiline)
   * - ArabicTitle (Text), ArabicDescription (Multiline)
   * - Order (Number) optional: sort hint (also accepts 'SortOrder')
   * - Show (Yes/No) optional: whether to include this step in the tour
   */
  private async _loadStepsConfigFromList(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;
      // Select only known, existing fields to avoid 400 errors caused by unknown columns
      const listUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_STEPS_LIST_NAME}')/items?` +
        `$select=${['Id','Title','StepKey','Title','Description','ArabicTitle','ArabicDescription','Order0','Show'].join(',')}&$top=200`;

      // console.log('QuickTour: Loading TourStepsConfig from', { parentSiteUrl, listUrl });

      const response = await this.context.spHttpClient.get(listUrl, SPHttpClient.configurations.v1);
      if (!response.ok) {
        throw new Error(`Failed to load TourStepsConfig: ${response.status} ${response.statusText}`);
      }
      const data = await response.json();
      // console.log('QuickTour: TourStepsConfig response meta', { itemCount: data && data.value ? data.value.length : 0 });
      if (!data || !Array.isArray(data.value)) {
        throw new Error('Tour Steps Configuration returned an invalid response.');
      }

  const cache: { [stepKey: string]: { en?: { title?: string; text?: string }; ar?: { title?: string; text?: string }; order?: number; show?: boolean } } = {};

      for (const item of data.value) {
  const stepKeyRaw: string | undefined = item.StepKey;
        if (!stepKeyRaw) {
          // Skip rows without a key
          continue;
        }
        const stepKey = this._resolveStepKey(String(stepKeyRaw));
        if (!cache[stepKey]) cache[stepKey] = {};

        // Read bilingual fields in one row; fall back to Title/Description for English when Title missing
  const enTitle: string | undefined = item.Title;
  const enText: string | undefined = item.Description;
  const arTitle: string | undefined = item.ArabicTitle;
  const arText: string | undefined = item.ArabicDescription;

        if (enTitle !== undefined || enText !== undefined) {
          cache[stepKey].en = { title: enTitle, text: enText };
        }
        if (arTitle !== undefined || arText !== undefined) {
          cache[stepKey].ar = { title: arTitle, text: arText };
        }

        // Capture optional order from Order0
        const orderVal: any = item.Order0;
        if (orderVal !== undefined && orderVal !== null && orderVal !== '') {
          const num = Number(orderVal);
          if (!isNaN(num)) {
            cache[stepKey].order = num;
          }
        }

        // Capture Show field (boolean)
        const showVal: any = item.Show;
        if (showVal !== undefined && showVal !== null) {
          cache[stepKey].show = !!showVal;
        }

        // console.log('QuickTour: Loaded step row', {
        //   rawStepKey: stepKeyRaw,
        //   stepKey,
        //   enTitle,
        //   enTextPreview: enText ? (enText.length > 50 ? enText.substring(0, 50) + '…' : enText) : undefined,
        //   arTitle,
        //   arTextPreview: arText ? (arText.length > 50 ? arText.substring(0, 50) + '…' : arText) : undefined,
        //   order: cache[stepKey].order
        // });
      }

      this._stepsContentCache = cache;
      const keys = Object.keys(cache);
      if (keys.length === 0) {
        throw new Error('Tour Steps Configuration contains no step items.');
      }
      // console.log(`QuickTour: Loaded ${keys.length} step key(s) from TourStepsConfig`);
    } catch (err) {
      // console.warn('QuickTour: Error loading TourStepsConfig list:', err);
      throw err;
    }
  }

  // Normalize raw keys (from dropdown/choice) to canonical keys used in code
  private _resolveStepKey(raw: string): string {
    const k = (raw || '').toString().trim().toLowerCase();
    const norm = k.replace(/[^a-z0-9]/g, '');
    switch (norm) {
      case 'quicktour':
      case 'tour':
        return 'quickTour';
      case 'starpoints':
      case 'rewards':
        return 'starPoints';
      case 'quicklinks':
      case 'links':
        return 'quickLinks';
      case 'prayertimes':
      case 'prayer':
        return 'prayer';
      case 'languageswitcher':
      case 'language':
      case 'translation':
        return 'translation';
      case 'upcomingevents':
      case 'events':
        return 'events';
      case 'notifications':
      case 'notification':
      case 'bell':
        return 'notifications';
      default:
        // keys without camel-casing differences
        return k;
    }
  }

  /**
   * Get all users tour states from SharePoint list (with localStorage fallback)
   */
  private async _getAllTourUserStates(): Promise<{ [userEmail: string]: IUserTourState }> {
    try {
      // First try to get from SharePoint list
      const sharePointStates = await this._getSharePointTourStates();
      if (sharePointStates && Object.keys(sharePointStates).length > 0) {
        return sharePointStates;
      }
    } catch (error) {
      // console.warn('QuickTour: Error reading from SharePoint list, falling back to localStorage:', error);
    }

    // Fallback to localStorage
    try {
      const storedData = localStorage.getItem(QuickTourApplicationCustomizer.TOUR_USER_REGISTRY);
      return storedData ? JSON.parse(storedData) : {};
    } catch (error) {
      // console.error('QuickTour: Error reading user states from localStorage:', error);
      return {};
    }
  }

  /**
   * Create the SharePoint list for tour user registry if it doesn't exist
   */
  private async _ensureSharePointList(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
      const parentSiteUrl = `${tenantUrl}/English`;
      
      // First check if list exists
      const checkUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')`;
      
      const checkResponse = await this.context.spHttpClient.get(
        checkUrl,
        SPHttpClient.configurations.v1
      );

      if (checkResponse.ok) {
        // console.log('QuickTour: SharePoint list already exists with required fields');
        // List exists and fields are already set up correctly, no need to add fields
        return;
      }

      // List doesn't exist, create it
      // console.log('QuickTour: Creating SharePoint list for tour user registry');
      
      const createListUrl = `${parentSiteUrl}/_api/web/lists`;
      
      const listData = {
        '__metadata': { 'type': 'SP.List' },
        'Title': QuickTourApplicationCustomizer.TOUR_LIST_NAME,
        'Description': 'Registry to track user tour completion status',
        'BaseTemplate': 100, // Generic List
        'AllowContentTypes': false
      };

      const createResponse = await this.context.spHttpClient.post(
        createListUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: JSON.stringify(listData)
        }
      );

      if (!createResponse.ok) {
        throw new Error(`Failed to create list: ${createResponse.status} ${createResponse.statusText}`);
      }

      // Add custom fields
      await this._addListFields();
      
      // console.log('QuickTour: Successfully created SharePoint list');
    } catch (error) {
      // console.error('QuickTour: Error creating SharePoint list:', error);
      throw error;
    }
  }

  /**
   * Add custom fields to the SharePoint list
   */
  private async _addListFields(): Promise<void> {
    const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
    const parentSiteUrl = `${tenantUrl}/English`;
    const baseUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/fields`;
    
    // Note: We use Title field for UserEmail (Title field already exists in SharePoint)
    // We only need to add the additional fields
    const fields = [
      {
        '__metadata': { 'type': 'SP.FieldText' },
        'FieldTypeKind': 2, // Text  
        'Title': 'UserName',
        'InternalName': 'userName', // SharePoint will likely rename this
        'Required': false,
        'MaxLength': 255
      },
      {
        '__metadata': { 'type': 'SP.FieldChoice' },
        'FieldTypeKind': 6, // Choice
        'Title': 'TourStatus',
        'InternalName': 'TourStatus',
        'Required': true,
        'Choices': ['never_shown', 'completed', 'skipped'],
        'DefaultValue': 'never_shown'
      },
      {
        '__metadata': { 'type': 'SP.FieldDateTime' },
        'FieldTypeKind': 4, // DateTime
        'Title': 'LastUpdated',
        'InternalName': 'LastUpdated',
        'Required': false
      }
    ];

    for (const field of fields) {
      try {
        // First check if field already exists
        const checkFieldUrl = `${baseUrl}?$filter=InternalName eq '${field.InternalName}'`;
        const checkResponse = await this.context.spHttpClient.get(
          checkFieldUrl,
          SPHttpClient.configurations.v1
        );
        
        if (checkResponse.ok) {
          const checkData = await checkResponse.json();
          if (checkData.value && checkData.value.length > 0) {
            // console.log(`QuickTour: Field ${field.Title} already exists, skipping...`);
            continue;
          }
        }

        // Field doesn't exist, create it
        // console.log(`QuickTour: Creating field ${field.Title}...`);
        const createResponse = await this.context.spHttpClient.post(
          baseUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-type': 'application/json;odata=nometadata',
              'odata-version': ''
            },
            body: JSON.stringify(field)
          }
        );
        
        if (createResponse.ok) {
          // console.log(`QuickTour: Successfully created field ${field.Title}`);
        } else {
          // const errorText = await createResponse.text();
          // console.error(`QuickTour: Failed to create field ${field.Title}: ${createResponse.status} - ${errorText}`);
        }
      } catch (error) {
        // console.warn(`QuickTour: Error creating field ${field.Title}:`, error);
        // Continue with other fields even if one fails
      }
    }
  }

  /**
   * Ensure the TourStepsConfig list has the Show field
   */
  private async _ensureTourStepsConfigFields(): Promise<void> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl;
      const parentSiteUrl = `${tenantUrl}/English`;
      const baseUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_STEPS_LIST_NAME}')/fields`;
      
      // Define the Show field
      const showField = {
        '__metadata': { 'type': 'SP.FieldBoolean' },
        'FieldTypeKind': 8, // Boolean
        'Title': 'Show',
        'InternalName': 'Show',
        'Required': false,
        'DefaultValue': '1' // Default to true (show the step)
      };

      try {
        // First check if Show field already exists
        const checkFieldUrl = `${baseUrl}?$filter=InternalName eq 'Show'`;
        const checkResponse = await this.context.spHttpClient.get(
          checkFieldUrl,
          SPHttpClient.configurations.v1
        );
        
        if (checkResponse.ok) {
          const checkData = await checkResponse.json();
          if (checkData.value && checkData.value.length > 0) {
            // console.log('QuickTour: Show field already exists in TourStepsConfig, skipping...');
            return;
          }
        }

        // Field doesn't exist, create it
        // console.log('QuickTour: Creating Show field in TourStepsConfig...');
        const createResponse = await this.context.spHttpClient.post(
          baseUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-type': 'application/json;odata=nometadata',
              'odata-version': ''
            },
            body: JSON.stringify(showField)
          }
        );
        
        if (createResponse.ok) {
          // console.log('QuickTour: Successfully created Show field in TourStepsConfig');
        } else {
          // const errorText = await createResponse.text();
          // console.error(`QuickTour: Failed to create Show field in TourStepsConfig: ${createResponse.status} - ${errorText}`);
        }
      } catch (error) {
        // console.warn('QuickTour: Error creating Show field in TourStepsConfig:', error);
      }
    } catch (error) {
      // console.error('QuickTour: Error ensuring TourStepsConfig fields:', error);
    }
  }

  /**
   * Get tour states from SharePoint list
   */
  private async _getSharePointTourStates(): Promise<{ [userEmail: string]: IUserTourState }> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
      const parentSiteUrl = `${tenantUrl}/English`;
      const listUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/items`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        listUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }

      const data = await response.json();
      const userStates: { [userEmail: string]: IUserTourState } = {};

      if (data.value && Array.isArray(data.value)) {
        data.value.forEach((item: any) => {
          if (item.userEmail) {
            userStates[item.userEmail] = {
              userEmail: item.userEmail,
              userName: item.userName || 'Unknown User',
              tourStatus: item.tourStatus || 'never_shown',
              lastUpdated: item.lastUpdated || new Date()
            };
          }
        });
      }

      return userStates;
    } catch (error) {
      // console.error('QuickTour: Error fetching from SharePoint list:', error);
      throw error;
    }
  }

  /**
   * Save user tour state to SharePoint list (with localStorage backup)
   */
  private async _saveUserTourStateToSharePoint(userState: IUserTourState): Promise<void> {
    try {
      // First try to check if user already exists in the list
      const existingItemId = await this._findExistingUserItem(userState.userEmail);
      
      if (existingItemId) {
        // Update existing item
        await this._updateSharePointTourState(existingItemId, userState);
      } else {
        // Create new item
        await this._createSharePointTourState(userState);
      }
      
      // console.log(`QuickTour: Successfully saved to SharePoint list for ${userState.userName}`);
    } catch (error) {
      // console.error('QuickTour: Error saving to SharePoint list, saving to localStorage as backup:', error);
      
      // Fallback to localStorage
      const allStates = await this._getAllTourUserStates();
      allStates[userState.userEmail] = userState;
      localStorage.setItem(QuickTourApplicationCustomizer.TOUR_USER_REGISTRY, JSON.stringify(allStates));
    }
  }

  /**
   * Find existing user item in SharePoint list
   */
  private async _findExistingUserItem(userEmail: string): Promise<number | null> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
      const parentSiteUrl = `${tenantUrl}/English`;
      const filterUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/items?$filter=userEmail eq '${encodeURIComponent(userEmail)}'&$select=Id`;
      
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        filterUrl,
        SPHttpClient.configurations.v1
      );

      if (response.ok) {
        const data = await response.json();
        if (data.value && data.value.length > 0) {
          return data.value[0].Id;
        }
      }
      return null;
    } catch (error) {
      // console.error('QuickTour: Error finding existing user item:', error);
      return null;
    }
  }

  /**
   * Create new tour state item in SharePoint list
   */
  private async _createSharePointTourState(userState: IUserTourState): Promise<void> {
    const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
    const parentSiteUrl = `${tenantUrl}/English`;
    const listUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/items`;
    
    const body = JSON.stringify({
      userEmail: userState.userEmail,
      userName: userState.userName,
      tourStatus: userState.tourStatus,
      lastUpdated: new Date().toISOString()
    });

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      listUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'odata-version': ''
        },
        body: body
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      // console.error('QuickTour: SharePoint create error details:', errorText);
      throw new Error(`HTTP error! status: ${response.status}, details: ${errorText}`);
    }
  }

  /**
   * Update existing tour state item in SharePoint list
   */
  private async _updateSharePointTourState(itemId: number, userState: IUserTourState): Promise<void> {
    const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
    const parentSiteUrl = `${tenantUrl}/English`;
    const updateUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/items(${itemId})`;
    
    const body = JSON.stringify({
      userEmail: userState.userEmail,
      userName: userState.userName,
      tourStatus: userState.tourStatus,
      lastUpdated: new Date().toISOString()
    });

    const response: SPHttpClientResponse = await this.context.spHttpClient.post(
      updateUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-type': 'application/json;odata=nometadata',
          'odata-version': '',
          'IF-MATCH': '*',
          'X-HTTP-Method': 'MERGE'
        },
        body: body
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      // console.error('QuickTour: SharePoint update error details:', errorText);
      throw new Error(`HTTP error! status: ${response.status}, details: ${errorText}`);
    }
  }

  /**
   * Get current user's tour state from the central list
   */
  private async _getCurrentUserState(): Promise<IUserTourState | null> {
    const userEmail = this.context.pageContext.user.email || 'anonymous';
    const allStates = await this._getAllTourUserStates();
    return allStates[userEmail] || null;
  }

  /**
   * Update current user's tour state in the central list
   */
  private async _updateUserTourState(status: 'never_shown' | 'completed' | 'skipped'): Promise<void> {
    const userEmail = this.context.pageContext.user.email || 'anonymous';
    const userName = this.context.pageContext.user.displayName || 'Unknown User';
    
    const userState: IUserTourState = {
      userEmail: userEmail,
      userName: userName,
      tourStatus: status, // Direct use of choice field values
      lastUpdated: new Date() // Date object for SharePoint date field
    };

    // Save directly to SharePoint
    await this._saveUserTourStateToSharePoint(userState);
    
    // console.log(`QuickTour: Updated user state for ${userName} (${userEmail}): ${status}`);
  }

  /**
   * Get simple tour statistics
   */
  public async getTourStatistics(): Promise<{ total: number; completed: number; skipped: number; pending: number }> {
    const allStates = await this._getAllTourUserStates();
    const users = Object.values(allStates) as IUserTourState[];
    
    const total = users.length;
    const completed = users.filter(u => u.tourStatus === 'completed').length;
    const skipped = users.filter(u => u.tourStatus === 'skipped').length;
    const pending = users.filter(u => u.tourStatus === 'never_shown').length;

    return { total, completed, skipped, pending };
  }



  private _getTourStorageKey(): string {
    const userEmail = this.context.pageContext.user.email || 'anonymous';
    const siteId = this.context.pageContext.site.id.toString();
    // Use a single, consistent key format
    return `quicktour_status_${siteId}_${userEmail}`;
  }

  private async _getTourStatus(): Promise<string> {
    // First check the centralized user state list
    const userState = await this._getCurrentUserState();
    if (userState) {
      // Direct use of choice field values
      // console.log(`QuickTour: Found user state in central list: ${userState.tourStatus}`);
      return userState.tourStatus;
    }

    // Fallback to old storage method for backward compatibility
    const storageKey = this._getTourStorageKey();
    
    // Check localStorage first (persistent across sessions)
    const persistentStatus = localStorage.getItem(storageKey);
    if (persistentStatus === 'completed' || persistentStatus === 'skipped') {
      // Migrate to new system
      await this._updateUserTourState(persistentStatus as any);
      return persistentStatus;
    }

    // Check sessionStorage for this session
    const sessionStatus = sessionStorage.getItem(storageKey + '_session');
    if (sessionStatus === 'shown_this_session') {
      // For simplicity, treat as never shown
      return 'never_shown';
    }

    // If no status found, this is the first time
    return 'never_shown';
  }


  private async _setTourStatus(status: 'completed' | 'skipped' | 'shown_this_session'): Promise<void> {
    // Update the centralized user state list (only for completed/skipped)
    if (status === 'completed' || status === 'skipped') {
      await this._updateUserTourState(status);
    }
    
    // Also maintain backward compatibility with old storage method
    const storageKey = this._getTourStorageKey();
    
    if (status === 'completed' || status === 'skipped') {
      // Permanent status - store in localStorage
      localStorage.setItem(storageKey, status);
      // Also clear any session indicators
      sessionStorage.removeItem(storageKey + '_session');
      // console.log(`QuickTour: Tour status set to ${status} for user`);
    } else if (status === 'shown_this_session') {
      // Temporary status - store in sessionStorage only
      sessionStorage.setItem(storageKey + '_session', status);
      // console.log('QuickTour: Tour marked as shown this session');
    }
  }




  /**
   * Separate method to initialize tour components with better timing
   */
  private async _initializeTourComponents(): Promise<void> {
    // If on mobile/tablet screen, do not initialize tour components or auto-start tour
    if (this._isMobile()) {
      return;
    }

    // Prevent multiple initialization attempts
    if (this._tourInitialized) {
      // console.log('QuickTour: Tour components already initialized');
      return;
    }

    // console.log('QuickTour: Initializing tour components');
    
    // Check tour status before doing any work
    const tourStatus = await this._getTourStatus();
    // console.log(`QuickTour: Current tour status: ${tourStatus}`);

    // If tour was completed or skipped permanently, only create button (no auto-start)
    if (tourStatus === 'completed' || tourStatus === 'skipped' || tourStatus === 'shown_this_session') {
      // console.log('QuickTour: Tour already handled, only creating button for manual access');
      this._createTourButton();
      this._tourInitialized = true;
      return;
    }

    // For first-time users, create button AND potentially auto-start
    this._createTourButton().then(async (buttonCreated) => {
      if (buttonCreated || tourStatus === 'never_shown') {
        // Mark as shown this session immediately to prevent multiple attempts
        await this._setTourStatus('shown_this_session');
        
        // Wait a bit more for page to stabilize, then start tour
        setTimeout(() => {
          this._checkAndStartTourForFirstVisit();
        }, 1000);
      }
      this._tourInitialized = true;
    });
  }

  private _createTourButton(): Promise<boolean> {
    if (this._isMobile()) {
      return Promise.resolve(false);
    }

    return new Promise((resolve) => {
      if (this._buttonCreated) {
        // console.log('QuickTour: Button already created');
        resolve(true);
        return;
      }

      // Try to recreate the placeholder ourselves if another extension removed it
      const ensuredPlaceholder = this._ensureTourButtonPlaceholder();
      if (ensuredPlaceholder && !this._buttonCreated) {
        this._createCustomTourButton('.tour-button-placeholder');
        resolve(true);
        return;
      }

      // Try placeholder first with increased wait time
      this._waitForElement('.tour-button-placeholder', 50, 200).then((placeholder) => {
        if (placeholder && !this._buttonCreated) {
          // console.log('QuickTour: Creating button in placeholder');
          this._createCustomTourButton('.tour-button-placeholder');
          resolve(true);
        } else if (!this._buttonCreated) {
          // Fallback to profile dropdown
          this._waitForElement('.profile-dropdown', 30, 300).then((profileElement) => {
            if (profileElement && !this._buttonCreated) {
              // console.log('QuickTour: Creating button in profile dropdown');
              this._createCustomTourButton('.profile-dropdown');
              resolve(true);
            } else {
              // console.log('QuickTour: No suitable location found for button');
              resolve(false);
            }
          });
        } else {
          resolve(true);
        }
      });
    });
  }



  /**
   * Creates a tour button inside a specified element
   * @param elementSelector CSS selector for the parent element
   */
  /**
 * Creates a tour button inside a specified element
 * @param elementSelector CSS selector for the parent element
 */
  private _createCustomTourButton(elementSelector: string): HTMLElement | null {
    try {
      // First check if the button already exists
      const existingButton = document.querySelector(elementSelector + ' .' + styles.profileTourButton) ||
        document.querySelector(elementSelector + ' .' + styles.customTourButton);

      if (existingButton) {
        // console.log('QuickTour: Tour button already exists, not creating a duplicate');
        this._buttonCreated = true;
        return existingButton as HTMLElement;
      }

      const parentElement = document.querySelector(elementSelector);

      if (!parentElement) {
        // console.error(`QuickTour: Element not found: ${elementSelector}`);
        return null;
      }

      // Create button with simplified design
      const customButton = document.createElement('button');

      if (elementSelector === '.tour-button-placeholder') {
        // Force the button to render in the placeholder with simple design
        customButton.className = styles.customTourButton;
        customButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg>';
        customButton.title = this._getLocalizedText('tourButtonTitle');
        customButton.style.cssText = `
        background: none !important;
        border: none !important;
        color: white !important;
        font-size: 16px !important;
        cursor: pointer;
        padding: 0 !important;
        margin: 0 !important;
        border-radius: 0 !important;
        transition: none !important;
        display: inline-flex !important;
        align-items: center;
        justify-content: center;
        outline: none !important;
        box-shadow: none !important;
        width: auto !important;
        height: auto !important;
        min-width: unset !important;
        min-height: unset !important;
        line-height: 1 !important;
      `;

        // Remove all hover effects for simple design
        customButton.onmouseover = null;
        customButton.onmouseout = null;

        // Force append to the specific placeholder
        parentElement.innerHTML = ''; // Clear any existing content
        parentElement.appendChild(customButton);

        // console.log('QuickTour: Button forced into placeholder');
      } else {
        // Standard button for other locations
        customButton.className = styles.customTourButton;
        customButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg>';
        customButton.title = this._getLocalizedText('tourButtonTitleShort');
        customButton.style.cssText = `
        background: none !important;
        border: none !important;
        color: inherit !important;
        font-size: 16px !important;
        cursor: pointer;
        padding: 0 !important;
        margin: 0 !important;
        outline: none !important;
        box-shadow: none !important;
      `;
        parentElement.appendChild(customButton);
      }

      customButton.onclick = this._startTour.bind(this);
      this._tourButton = customButton;
      this._buttonCreated = true;
      // console.log('QuickTour: Tour button created successfully in:', elementSelector);

      return customButton;
    } catch (error) {
      // console.error('QuickTour: Failed to create custom tour button:', error);
      return null;
    }
  }

  // document.querySelector("#yourTargetSection").scrollIntoView({ behavior: "smooth" });

  // function waitForElement(selector, callback) {
  //     const observer = new MutationObserver(() => {
  //         if (document.querySelector(selector)) {
  //             observer.disconnect();
  //             callback(document.querySelector(selector));
  //         }
  //     });
  //     observer.observe(document.body, { childList: true, subtree: true });
  // }

  // waitForElement("#yourTargetSection", (el) => {
  //     // safe to start tour step
  // });


  private _startTour(): void {
    if (this._isMobile()) {
      return;
    }

    // console.log('QuickTour: Starting tour');

    if (this._tourStarted) {
      // console.log('QuickTour: Tour already in progress');
      return;
    }

    this._tourStarted = true;
    
    // Wait for elements to be available before starting tour
    this._waitForElementsAndStartTour();
  }

  private _waitForElementsAndStartTour(): void {
    const checkElements = () => {
      // Check all elements based on actual header HTML structure and content sections
      // Use language-specific selectors for elements that have separate EN/AR versions
      const logoElement = this._isArabic 
        ? document.querySelector('.navbar-brand.hide-en') 
        : document.querySelector('.navbar-brand.hide-ar');
      
      const navigationMenu = document.querySelector('#dh-header-menu-root');
      const searchElement = document.querySelector('.search-and-prayer form');
      const prayerElement = document.querySelector('.prayer-dropdown-container');
      const weatherElement = document.querySelector('.weather-dropdown-container');
      const quickTourButton = document.querySelector('.tour-button-placeholder');
      
      // Star points - target language-specific star-points element
      const starPointsElement = this._isArabic
        ? document.querySelector('.star-points-ar') as Element | null
        : document.querySelector('.star-points') as Element | null;
        
      // Notifications - target the notification icon in header
      const notificationsElement = document.querySelector('img.notification[src*="Notification.svg"]') as Element | null;
      
      // Language switcher definitely has separate EN/AR versions
      const translationElement = this._isArabic
        ? document.querySelector('#tr-en')
        : document.querySelector('#tr-ar');

      // Debug logging for Arabic elements
      if (this._isArabic) {
        // console.log('QuickTour: Arabic mode detected');
        // console.log('Logo element found:', !!logoElement);
        // console.log('Star points element found:', !!starPointsElement);
        // console.log('Translation element found:', !!translationElement);
        // console.log('All navbar-brand elements:', document.querySelectorAll('.navbar-brand'));
        // console.log('All star-points elements:', document.querySelectorAll('.star-points'));
        // console.log('All translation elements:', document.querySelectorAll('#tr-en, #tr-ar'));
      }

      // Check if critical elements are available
      const criticalElements = [logoElement, navigationMenu, quickTourButton];
      const allCriticalElementsFound = criticalElements.every(el => el !== null);

      if (allCriticalElementsFound) {
        // console.log('QuickTour: All critical elements found, starting tour (will skip missing content sections)');
        this._startTourWithElements(logoElement, navigationMenu, searchElement, prayerElement, weatherElement, quickTourButton, starPointsElement, notificationsElement, translationElement);
        return true; // Elements found, stop observing
      }
      return false; // Elements not found, continue observing
    };

    // First, check if elements are already available
    if (checkElements()) {
      return; // Elements already found, no need to observe
    }

    // Set up MutationObserver to watch for DOM changes
    const observer = new MutationObserver((mutations) => {
      let shouldCheck = false;
      
      mutations.forEach((mutation) => {
        // Check if any nodes were added
        if (mutation.type === 'childList' && mutation.addedNodes.length > 0) {
          shouldCheck = true;
        }
        // Check if attributes changed (like class changes that might show/hide elements)
        if (mutation.type === 'attributes' && 
            (mutation.attributeName === 'class' || mutation.attributeName === 'style')) {
          shouldCheck = true;
        }
      });

      if (shouldCheck && checkElements()) {
        // Elements found, disconnect observer
        observer.disconnect();
      }
    });

    // Start observing the document body for changes
    observer.observe(document.body, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['class', 'style']
    });

    // Fallback timeout - if elements aren't found within 10 seconds, start tour anyway
    setTimeout(() => {
      // console.warn('QuickTour: Timeout reached, starting tour with available elements');
      observer.disconnect();
      checkElements(); // Start tour with whatever elements are available
    }, 10000);
  }

  private _startTourWithElements(
    logoElement: Element | null,
    navigationMenu: Element | null,
    searchElement: Element | null,
    prayerElement: Element | null,
    weatherElement: Element | null,
    quickTourButton: Element | null,
    starPointsElement: Element | null,
    notificationsElement: Element | null,
    translationElement: Element | null
  ): void {
    const intro = introJs();
    this._currentIntroInstance = intro;
      
    const profileElement = document.querySelector('.profile-dropdown');
    
    // Content sections - query once, will be skipped if not found
    const bannerSection = document.querySelector('.custom-row-items-Banner');
    const newsSection = document.querySelector('.custom-row-items-News');
    const quickLinksSection = document.querySelector('.custom-row-items-QuickLinks') ||
      document.querySelector('.quick-links-section');
    // const eventsComponent = document.querySelector('.eventsComponent_36ce7db8');
    // Find any DahcNetwaysDynamicListingWebPart webpart that contains .custom-row-items-Events
    const upcomingEvents = Array.from(document.querySelectorAll('[id*="DahcNetwaysDynamicListingWebPart"]'))
      .find(webpart => webpart.querySelector('.custom-row-items-Events')) as Element | null;

    // Commented out content sections - not used in current tour flow
    // const quoteOfTheDay = document.querySelector('.quote-of-the-day');
    // const myTasksSection = document.querySelector('.d-flex.flex-column:has(.mytasks-header)');
    // const upToDateSection = document.querySelector('.d-flex.flex-column:has(.uptodatesection)');
    // const myInformation = document.querySelector('.myInformation');
    // const announcementsContainer = document.querySelector('.announcements-container');
    // const eventGalleryContainer = document.querySelector('.event-gallery-container');
    // const newJoinerContainer = document.querySelector('.new-joiner-container');
    // const makeADifference = document.querySelector('.make-a-difference');
    // const celebrateSection = document.querySelector('.d-flex.flex-column:has(.celebrate-head)');
    // const shareYourThoughts = document.querySelector('.shareYourThoughtsContainer_7730cac1');
    // const latestSurveyContainer = document.querySelector('.latest-survey-container');
    // const offersCard = document.querySelector('.offers-card');


    // Footer
    // const footerElement = document.querySelector('.footer');
    // const footerLinks = document.querySelector('.footer-links');
    // const footerContacts = document.querySelector('.footer-contacts');
    // const socialMediaSection = document.querySelector('.footer-social');

    // Read step content exclusively from the SharePoint configuration cache.
    const getStepContent = (stepKey: string): { titleEn: string; titleAr: string; introEn: string; introAr: string } => {
      const cache = this._stepsContentCache[stepKey] || {};
      const en = cache.en || {};
      const ar = cache.ar || {};

      return {
        titleEn: en.title || '',
        titleAr: ar.title || '',
        introEn: en.text || '',
        introAr: ar.text || ''
      };
    };

    // Steps collection to pass to intro.js
    const steps: any[] = [];
    let stepSequence = 0;

    const getStepOrder = (stepKey: string): number | undefined => {
      const order = this._stepsContentCache[stepKey] && this._stepsContentCache[stepKey].order;
      if (typeof order === 'number' && !isNaN(order)) {
        return order;
      }
      if (stepKey === 'settings') {
        return 10.5;
      }
      return stepKey === 'banner' ? 11.5 : undefined;
    };

    const addOrderedStep = (step: any, stepKey: string): void => {
      step.tourOrder = getStepOrder(stepKey);
      step.tourSequence = stepSequence++;
      steps.push(step);
    };

    // Welcome step (no element - modal centered on screen)
    const welcomeStepConfig = this._stepsContentCache['welcome'];
    if (!welcomeStepConfig || welcomeStepConfig.show !== false) {
      const welcome = getStepContent('welcome');
      addOrderedStep({
        title: this._isArabic ? welcome.titleAr : welcome.titleEn,
        titleEn: welcome.titleEn,
        titleAr: welcome.titleAr,
        intro: this._isArabic ? welcome.introAr : welcome.introEn,
        svg: `<svg width="32" height="32" viewBox="0 0 32 32" fill="none" xmlns="http://www.w3.org/2000/svg">
            <circle cx="16" cy="16" r="15" fill="#1B4778" stroke="#EDF4FA" stroke-width="2"/>
            <path d="M16 6C18.7614 6 21 8.23858 21 11C21 13.7614 18.7614 16 16 16C13.2386 16 11 13.7614 11 11C11 8.23858 13.2386 6 16 6Z" fill="#FFFFFF"/>
            <path d="M8 24C8 19.5817 11.5817 16 16 16C20.4183 16 24 19.5817 24 24V26H8V24Z" fill="#FFFFFF"/>
          </svg>`
          }, 'welcome');
    } else {
      // console.log('QuickTour: Skipping welcome step because Show field is false');
    }

    // Helper to add a step by key
    const addStepByKey = (el: Element | null, stepKey: string, svg?: string) => {
      if (!el) {
        // console.log(`QuickTour: Skipping step '${stepKey}' - element not found`);
        return;
      }
      
      // Check if this step should be shown based on the Show field from SharePoint
      const stepConfig = this._stepsContentCache[stepKey];
      if (stepConfig && stepConfig.show === false) {
        // console.log(`QuickTour: Skipping step '${stepKey}' because Show field is false`);
        return;
      }
      
      const content = getStepContent(stepKey);
      const currentIsArabic = this._isArabic;
      addOrderedStep({
        element: el as HTMLElement,
        title: currentIsArabic ? content.titleAr : content.titleEn,
        titleEn: content.titleEn,
        titleAr: content.titleAr,
        intro: currentIsArabic ? content.introAr : content.introEn,
        svg: svg || ''
      }, stepKey);
      // console.log('QuickTour: Added step', { stepKey, selectorMatched: el ? true : false });
    };

    // --- TOUR STEPS IN REQUESTED ORDER ---

  // 1. Logo
  addStepByKey(logoElement, 'logo');

  // 2. Navigation Menu
  addStepByKey(navigationMenu, 'navigation');

  // 3. Search
  addStepByKey(searchElement, 'search');

  // 4. Prayer Times
  addStepByKey(prayerElement, 'prayer');

  // 5. Weather
  addStepByKey(weatherElement, 'weather');

  // 6. Quick Tour Button
  addStepByKey(quickTourButton, 'quickTour');

  // 7. Star Points
  addStepByKey(starPointsElement, 'starPoints');

  // 8. Notifications
  addStepByKey(notificationsElement, 'notifications');

  // 9. Translation/Language Switcher
  addStepByKey(translationElement, 'translation');

  // 10. Settings
  addStepByKey(document.querySelector('.settings-gear-btn'), 'settings');

  // 11. Profile
  addStepByKey(profileElement, 'profile');

  // 12. Banner
  addStepByKey(bannerSection, 'banner');

  // 13. Latest News
  addStepByKey(newsSection, 'news');

  // 14. Quick Links
  addStepByKey(quickLinksSection, 'quickLinks');

  // 15. Upcoming Events
  addStepByKey(upcomingEvents, 'events');

    steps.sort((firstStep, secondStep) => {
      const firstOrder = firstStep.tourOrder === undefined ? Number.POSITIVE_INFINITY : firstStep.tourOrder;
      const secondOrder = secondStep.tourOrder === undefined ? Number.POSITIVE_INFINITY : secondStep.tourOrder;
      return firstOrder - secondOrder || firstStep.tourSequence - secondStep.tourSequence;
    });

    steps.forEach(step => {
      delete step.tourOrder;
      delete step.tourSequence;
    });

    // After upcoming events, jump directly to footer - other content sections commented out
    // addStep(quoteOfTheDay, "Get inspired with the daily motivational quote to start your day positively.");
    // addStep(myTasksSection, "Manage your personal tasks and to-do items. Keep track of your daily responsibilities and deadlines.");
    // addStep(upToDateSection, "Stay up to date with the latest news, updates, and important information from Dubai Health.");
    // addStep(myInformation, "Access your personal information, employee details, and profile settings.");
    // addStep(announcementsContainer, "View important announcements, notices, and official communications from management.");
    // addStep(eventGalleryContainer, "Browse through photos and highlights from recent Dubai Health events and activities.");
    // addStep(newJoinerContainer, "Welcome new team members! Get to know the latest additions to the Dubai Health family.");
    // addStep(makeADifference, "Discover opportunities to make a difference in your community and contribute to Dubai Health's mission.");
    // addStep(celebrateSection, "Celebrate achievements, milestones, and special occasions with your colleagues.");
    // addStep(shareYourThoughts, "Share your thoughts, feedback, and suggestions to help improve our workplace and services.");
    // addStep(latestSurveyContainer, "Participate in surveys and provide valuable feedback to help shape Dubai Health's future.");
    // addStep(offersCard, "Check out the latest offers and promotions available for Dubai Health employees.");

    // Footer 
    // addStep(footerElement, "Now let's explore the footer - your gateway to essential information and emergency contacts. This section contains important links and critical contact information for Dubai Health services.");
    // addStep(footerLinks, "These footer links provide access to crucial pages: About Dubai Health (our mission and values), Media Center (press releases and news), Contact Us (get in touch), Careers (job opportunities), and Privacy Policy (data protection information).");
    // addStep(footerContacts, "Emergency contacts at your fingertips! Quick access to essential emergency numbers: Police (999), Ambulance (998), and Fire Department (997). Keep these numbers handy for any emergency situations.");
    // addStep(socialMediaSection, "Stay connected with Dubai Health's social media presence! Follow us on various platforms for the latest updates, health tips, news, and community engagement opportunities.");

    // console.log('QuickTour: Element detection', {
    //   logo: !!logoElement,
    //   navigation: !!navigationMenu,
    //   search: !!searchElement,
    //   prayer: !!prayerElement,
    //   weather: !!weatherElement,
    //   quickTourButton: !!quickTourButton,
    //   notifications: !!notificationsElement,
    //   starPoints: !!starPointsElement,
    //   translation: !!translationElement,
    //   profile: !!profileElement,
    //   news: !!newsSection,
    //   quickLinks: !!quickLinksSection,
    //   events: !!eventsComponent
    // });
    // console.log(`QuickTour: Created ${steps.length} tour steps`);


    // intro.onbeforechange((target) => {
    //   if (!target) return true;
    //   setTimeout(() => {
    //     const rect = (target as HTMLElement).getBoundingClientRect();
    //     const isVisible = rect.top >= 0 && rect.bottom <= window.innerHeight;
    //     if (!isVisible) {
    //       const elementTop = window.pageYOffset + rect.top;
    //       const offsetPosition = elementTop - 120;
    //       window.scrollTo({ top: Math.max(0, offsetPosition), behavior: 'smooth' });
    //     }
    //   }, 100);
    //   return true;
    // });

        intro.oncomplete(async () => {
      this._currentIntroInstance = null;
      await this._setTourStatus('completed');
      // console.log('QuickTour: Tour completed successfully');
      this._updateTourButtonsText();
      this._tourStarted = false;
      this._cleanupTour();
    });

    intro.onexit(async () => {
      this._currentIntroInstance = null;
      // Always set to skipped if user exits without completing
      const currentStatus = await this._getTourStatus();
      if (currentStatus !== 'completed') {
        await this._setTourStatus('skipped');
        // console.log('QuickTour: Tour skipped by user');
      }

      // console.log('QuickTour: Tour exited');
      this._tourStarted = false;
      this._cleanupTour();
    });


    // Clean overlay if needed
    setTimeout(() => {
      const overlayElements = document.querySelectorAll('.introjs-overlay');
      if (overlayElements.length > 1) {
        for (let i = 1; i < overlayElements.length; i++) {
          overlayElements[i].remove();
        }
      }
    }, 100);


  // Intro.js options - CSS removed per request. Classes remain for external styling.
  // (No inline style injection. Ensure external stylesheet targets:
  // .custom-tour-tooltip, .custom-tooltip-header, .custom-tooltip-icon, .custom-tooltip-title,
  // .custom-nav-row, .nav-left-group, .custom-bullets-wrapper, and button states.)

    // Default SVG (fallback for steps without custom SVG)
    const defaultIconSvg = `<svg width="32" height="32" viewBox="0 0 32 32" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true" focusable="false">
  <circle cx="16" cy="16" r="15" fill="#1B4778" stroke="#EDF4FA" stroke-width="2"/>
  <path d="M16 8C12.686 8 10 10.686 10 14H12C12 11.791 13.791 10 16 10C18.209 10 20 11.791 20 14C20 16.5 18 17.25 17.156 19.219C16.773 20.133 16.5 21.238 16.5 22.5V23H14.5V22.5C14.5 21.062 14.789 19.867 15.219 18.844C16.219 16.469 18 15.75 18 14C18 12.343 16.657 11 15 11C13.343 11 12 12.343 12 14H10C10 11.239 12.239 9 15 9C17.761 9 20 11.239 20 14C20 16.906 17.844 17.938 16.969 19.969C16.625 20.781 16.5 21.77 16.5 22.5V24H14.5V22.5C14.5 21.109 14.75 19.938 15.156 18.969C16.094 16.719 18 16.094 18 14C18 11.791 16.209 10 14 10C11.791 10 10 11.791 10 14H8C8 10.686 10.686 8 14 8H16Z" fill="#FFFFFF" fill-opacity="0.95"/>
  <circle cx="16" cy="25" r="1.75" fill="#FFFFFF"/>
</svg>`;

    // Get header class based on language
    const headerClass = this._isArabic ? 'ar-introjs-tooltip-header' : 'custom-tooltip-header';

  intro.setOptions({
      steps: steps,
      showProgress: true,
      exitOnOverlayClick: true,
      showBullets: true,
      scrollToElement: false, // Custom scrolling waits for target layout to settle before refreshing the highlight.
      scrollTo: 'off',
      scrollPadding: 40, // Space from top of viewport when scrolling
      highlightClass: 'custom-highlight',
      helperElementPadding: 20, // Padding around highlighted element (default: 10, increase for more space)
      overlayOpacity: 0.3,
      tooltipPosition: 'auto',
      positionPrecedence: ['bottom', 'top', 'right', 'left'],
      doneLabel: this._getLocalizedText('doneLabel'),
      nextLabel: this._getLocalizedText('nextLabel'),
      prevLabel: this._getLocalizedText('prevLabel'),
      skipLabel: this._getLocalizedText('skipLabel'),
  template: `\n      <div class="introjs-tooltip custom-tour-tooltip">\n        <div class="${headerClass}">\n          <span class="custom-tooltip-icon" style="flex-shrink:0;display:inline-flex;align-items:center;justify-content:center;margin-inline-end:8px;"></span>\n          <h3 class="custom-tooltip-title-en hide-ar"></h3>\n          <h3 class="custom-tooltip-title-ar hide-en"></h3>\n        </div>\n        <div class="introjs-content"></div>\n        <div class="custom-nav-row">\n          <div class="nav-left-group">\n            <a href="javascript:void(0)" class="introjs-button introjs-prevbutton"></a>\n            <a href="javascript:void(0)" class="introjs-button introjs-nextbutton"></a>\n          </div>\n          <a href="javascript:void(0)" class="introjs-button introjs-skipbutton"></a>\n        </div>\n        <div class="custom-bullets-wrapper"><div class="introjs-bullets"></div></div>\n        <div style="display:none" class="introjs-progress"></div>\n        <div style="display:none" class="introjs-donebutton-container"><a href="javascript:void(0)" class="introjs-button introjs-donebutton"></a></div>\n      </div>`
  } as any);

    // Let the custom scroll handler align the target before the highlight is measured.
    intro.onbeforechange((targetElement) => {
      tourTransitionId++;
      if (targetSettleTimer !== undefined) {
        window.clearTimeout(targetSettleTimer);
      }
      if (tooltipRevealTimer !== undefined) {
        window.clearTimeout(tooltipRevealTimer);
      }
      document.documentElement.classList.add('quicktour-target-pending');
      document.documentElement.classList.add('quicktour-tooltip-pending');
      // Scrolling is handled after the step changes so the highlight can be recalculated after layout settles.
      intro.setOptions({ scrollToElement: false, scrollTo: 'off' } as any);
      return true;
    });

    const updateTitle = () => {
      const current = (intro as any)._currentStep;
      const step = steps[current];
      const titleElEn = document.querySelector('.custom-tooltip-title-en');
      const titleElAr = document.querySelector('.custom-tooltip-title-ar');
      const iconEl = document.querySelector('.custom-tooltip-icon');
      
      if (titleElEn && titleElAr && step && step.title) {
        // Get both English and Arabic titles
        const englishTitle = step.titleEn || step.title;
        const arabicTitle = step.titleAr || step.title;
        
        titleElEn.textContent = englishTitle;
        titleElAr.textContent = arabicTitle;
      }
      
      // Always set the SVG - either custom or default
      if (iconEl) {
        const svgToUse = (step && step.svg) ? step.svg : defaultIconSvg;
        iconEl.innerHTML = svgToUse;
      }

      // Update button labels with SVG arrows that adapt to language direction
      const nextButton = document.querySelector('.introjs-nextbutton') as HTMLElement;
      const prevButton = document.querySelector('.introjs-prevbutton') as HTMLElement;
      
      // Hide back button on first step (welcome)
      if (prevButton) {
        if (current === 0) {
          prevButton.style.setProperty('display', 'none', 'important');
        } else {
          prevButton.style.removeProperty('display');
        }
      }
      
      // Hide skip button on last step
      const skipButton = document.querySelector('.introjs-skipbutton') as HTMLElement;
      if (skipButton) {
        const isLastStep = current === steps.length - 1;
        if (isLastStep) {
          skipButton.style.display = 'none';
        } else {
          skipButton.style.display = '';
        }
      }
      
      // Define arrows with proper direction for Arabic (RTL)
      const rightArrowSvg = this._isArabic 
        ? '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-right: 4px; vertical-align: middle; transform: scaleX(-1);"><path d="M4.04762 1.5L3.5 2.052L7.41667 6L3.5 9.948L4.04762 10.5L8.2381 6.276L8.5 6L8.2381 5.724L4.04762 1.5Z" fill="currentColor"/></svg>'
        : '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-left: 4px; vertical-align: middle;"><path d="M4.04762 1.5L3.5 2.052L7.41667 6L3.5 9.948L4.04762 10.5L8.2381 6.276L8.5 6L8.2381 5.724L4.04762 1.5Z" fill="currentColor"/></svg>';
      const leftArrowSvg = this._isArabic 
        ? '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-left: 4px; vertical-align: middle;"><path d="M4.04762 1.5L3.5 2.052L7.41667 6L3.5 9.948L4.04762 10.5L8.2381 6.276L8.5 6L8.2381 5.724L4.04762 1.5Z" fill="currentColor"/></svg>'
        : '<svg width="12" height="12" viewBox="0 0 12 12" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-right: 4px; vertical-align: middle; transform: scaleX(-1);"><path d="M4.04762 1.5L3.5 2.052L7.41667 6L3.5 9.948L4.04762 10.5L8.2381 6.276L8.5 6L8.2381 5.724L4.04762 1.5Z" fill="currentColor"/></svg>';
      
      if (nextButton) {
        const current = (intro as any)._currentStep;
        const isLastStep = current === steps.length - 1;
        const labelKey = isLastStep ? 'finishLabel' : 'nextLabel';
        const nextLabel = this._getLocalizedText(labelKey as any);
        // Show arrow for regular Next, but remove arrow for Finish
        if (isLastStep) {
          nextButton.innerHTML = `${nextLabel}`;
        } else {
          // For Arabic: arrow should come before text, for English: after text
          nextButton.innerHTML = this._isArabic 
            ? `${rightArrowSvg} ${nextLabel}`
            : `${nextLabel} ${rightArrowSvg}`;
        }
      }
      
      if (prevButton && !prevButton.querySelector('svg')) {
        const prevLabel = this._getLocalizedText('prevLabel');
        // For Arabic: arrow should come after text, for English: before text
        prevButton.innerHTML = this._isArabic 
          ? `${prevLabel} ${leftArrowSvg}`
          : `${leftArrowSvg} ${prevLabel}`;
      }
    };

    let activeTourTarget: Element | null = null;
    let targetSettleTimer: number | undefined;
    let tooltipRevealTimer: number | undefined;
    let tourTransitionId = 0;
    intro.onchange(() => updateTitle());
    intro.onafterchange((targetElement) => {
      updateTitle();
      activeTourTarget = targetElement;
      const transitionId = tourTransitionId;
      if (targetSettleTimer !== undefined) {
        window.clearTimeout(targetSettleTimer);
      }
      const currentStep = steps[intro.currentStep()];
      if (!currentStep || !currentStep.element) {
        document.documentElement.classList.remove('quicktour-target-pending');
        document.documentElement.classList.remove('quicktour-tooltip-pending');
        return;
      }

      targetElement.scrollIntoView({ block: 'center', behavior: 'auto' });
      let previousRect = targetElement.getBoundingClientRect();
      let stableSamples = 0;
      const settleStartedAt = Date.now();
      const revealStep = (): void => {
        if (activeTourTarget !== targetElement || transitionId !== tourTransitionId || !intro.isActive()) {
          return;
        }

        intro.refresh();
        requestAnimationFrame(() => {
          requestAnimationFrame(() => {
            if (activeTourTarget !== targetElement || transitionId !== tourTransitionId || !intro.isActive()) {
              return;
            }

            document.documentElement.classList.remove('quicktour-target-pending');
            tooltipRevealTimer = window.setTimeout(() => {
              if (activeTourTarget === targetElement &&
                  transitionId === tourTransitionId &&
                  intro.isActive()) {
                document.documentElement.classList.remove('quicktour-tooltip-pending');
              }
            }, 120);
          });
        });
      };

      const checkTarget = (): void => {
        if (activeTourTarget !== targetElement || transitionId !== tourTransitionId || !intro.isActive()) {
          return;
        }

        const currentRect = targetElement.getBoundingClientRect();
        const isInViewport = currentRect.top >= 24 &&
          currentRect.bottom <= window.innerHeight - 24;
        const isStable =
          Math.abs(currentRect.top - previousRect.top) < 0.5 &&
          Math.abs(currentRect.left - previousRect.left) < 0.5 &&
          Math.abs(currentRect.width - previousRect.width) < 0.5 &&
          Math.abs(currentRect.height - previousRect.height) < 0.5;

        if (!isInViewport) {
          targetElement.scrollIntoView({ block: 'center', behavior: 'auto' });
          stableSamples = 0;
        } else {
          stableSamples = isStable ? stableSamples + 1 : 0;
        }
        previousRect = currentRect;

        if (stableSamples >= 2 || Date.now() - settleStartedAt >= 5000) {
          revealStep();
          return;
        }

        targetSettleTimer = window.setTimeout(checkTarget, 50);
      };

      targetSettleTimer = window.setTimeout(checkTarget, 50);
    });
    
    // Set initial title and SVG immediately after start
    setTimeout(() => {
      updateTitle();
    }, 50);

    // Start
    intro.start();

  }



  private _cleanupTour(): void {
    if (this._currentIntroInstance) {
      try {
        this._currentIntroInstance.exit(true);
      } catch (e) {
        // ignore
      }
      this._currentIntroInstance = null;
    }

    document.documentElement.classList.remove('quicktour-target-pending');
    document.documentElement.classList.remove('quicktour-tooltip-pending');

    // Remove any leftover intro.js elements
    document.querySelectorAll('.introjs-overlay, .introjs-tooltip, .introjs-helperLayer, .introjs-floatingElement')
      .forEach(n => n.remove());

    // Remove intro.js classes from body
    document.body.classList.remove(
      'introjs-disableInteraction',
      'introjs-showElement',
      'introjs-fixedTooltip'
    );

    // Reset any inline styles that might interfere
    document.body.style.overflow = '';
    document.documentElement.style.overflow = '';
  }


  /**
   * Helper function to wait for an element to exist in the DOM
   */


  private _waitForElement(selector: string, maxAttempts: number = 10, interval: number = 500): Promise<Element | null> {
    return new Promise((resolve) => {
      let attempts = 0;

      const checkForElement = () => {
        const element = document.querySelector(selector);
        if (element) {
          // console.log(`QuickTour: Element ${selector} found after ${attempts} attempts`);
          resolve(element);
          return;
        }

        attempts++;
        if (attempts >= maxAttempts) {
          // console.warn(`QuickTour: Element ${selector} not found after ${maxAttempts} attempts`);
          resolve(null);
          return;
        }

        setTimeout(checkForElement, interval);
      };

      checkForElement();
    });
  }

  private _updateTourButtonsText(): void {
    if (this._tourButton) {
      if (this._tourButton.classList.contains(styles.profileTourButton)) {
        this._tourButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg>';
        this._tourButton.title = this._getLocalizedText('showTourAgain');
      } else if (this._tourButton.classList.contains(styles.customTourButton)) {
        // Check if it's in the placeholder location (should have the styled appearance)
        if (this._tourButton.parentElement && this._tourButton.parentElement.classList.contains('tour-button-placeholder')) {
          this._tourButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg> <span style="display: none;">' + this._getLocalizedText('showTourAgain') + '</span>';
        } else {
          this._tourButton.innerHTML = '<svg width="17" height="18" viewBox="0 0 17 18" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M8.49945 4.88859C8.96295 4.88859 9.33904 5.26401 9.33929 5.72746C9.33929 6.19111 8.96311 6.5673 8.49945 6.5673C8.03601 6.56705 7.66058 6.19096 7.66058 5.72746C7.66084 5.26417 8.03616 4.88884 8.49945 4.88859Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M8.5 0.950391C12.9457 0.950391 16.5498 4.55428 16.5498 9.0002C16.5498 13.4461 12.9459 17.05 8.5 17.05C4.05409 17.05 0.450196 13.4461 0.450195 9.0002C0.450195 4.55428 4.05409 0.950391 8.5 0.950391ZM8.5 1.8498C4.55745 1.8498 1.34961 5.05765 1.34961 9.0002C1.34973 12.9426 4.55775 16.1496 8.5 16.1496C12.4422 16.1496 15.6493 12.9424 15.6494 9.0002C15.6494 5.05787 12.4423 1.8498 8.5 1.8498Z" fill="white" stroke="white" stroke-width="0.1"/><path d="M9.10986 7.5439V13.1123H7.89014V7.5439H9.10986Z" fill="white" stroke="white" stroke-width="0.1"/></svg> <span style="display: none">' + this._getLocalizedText('showTourAgain') + '</span>';
        }
      }
    }
  }

  public forceCreateTourButtonInPlaceholder(): void {
    if (this._isMobile()) {
      return;
    }

    if (!this._buttonCreated) {
      const placeholder = document.querySelector('.tour-button-placeholder');
      if (placeholder) {
        placeholder.innerHTML = ''; // Clear it first
        this._createCustomTourButton('.tour-button-placeholder');
      }
    }
  }

  /**
   * Ensures the placeholder div exists inside the header so the button renders consistently.
   * Another extension occasionally removes the original placeholder, so we recreate it when needed.
   */
  private _ensureTourButtonPlaceholder(): HTMLElement | null {
    const existing = document.querySelector('.tour-button-placeholder') as HTMLElement | null;
    if (existing) {
      return existing;
    }

    const headerRightSection = document.querySelector('.header-right-main') as HTMLElement | null;
    if (!headerRightSection) {
      return null;
    }

    const placeholder = document.createElement('div');
    placeholder.className = 'tour-button-placeholder';
    placeholder.setAttribute('data-qt-injected', 'true');
    headerRightSection.insertBefore(placeholder, headerRightSection.firstChild || null);
    return placeholder;
  }

  /**
   * Checks if this is the first visit and starts the tour if it is
   */
  private async _checkAndStartTourForFirstVisit(): Promise<void> {
    if (this._isMobile()) {
      return;
    }

    // Double-check status before starting (race condition protection)
    const currentStatus = await this._getTourStatus();
    
    if (currentStatus !== 'shown_this_session' && currentStatus !== 'never_shown') {
      // console.log(`QuickTour: Tour status changed to ${currentStatus}, not starting auto-tour`);
      return;
    }

    if (this._tourStarted) {
      // console.log('QuickTour: Tour already started, preventing duplicate');
      return;
    }

    // Verify required elements exist
    this._waitForElement('.header', 15, 400).then((headerElement) => {
      if (headerElement && !this._tourStarted) {
        // console.log('QuickTour: Starting first-visit tour');
        this._startTour();
      } else {
        // console.log('QuickTour: Required elements not found or tour already started');
        // If we can't start the tour, mark it as skipped to prevent further attempts
        this._setTourStatus('skipped');
      }
    });
  }



  /**
   * Method to manually reset tour to run again as if first visit
   */
  public async resetTourStatus(): Promise<void> {
    // Clear from centralized user state list in SharePoint
    const userEmail = this.context.pageContext.user.email || 'anonymous';
    
    try {
      // Try to find and delete from SharePoint list
      const existingItemId = await this._findExistingUserItem(userEmail);
      if (existingItemId) {
        const tenantUrl = this.context.pageContext.site.absoluteUrl; // ""
        const parentSiteUrl = `${tenantUrl}/English`;
        const deleteUrl = `${parentSiteUrl}/_api/web/lists/getbytitle('${QuickTourApplicationCustomizer.TOUR_LIST_NAME}')/items(${existingItemId})`;
        await this.context.spHttpClient.post(
          deleteUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-type': 'application/json;odata=nometadata',
              'odata-version': '',
              'IF-MATCH': '*',
              'X-HTTP-Method': 'DELETE'
            }
          }
        );
        // console.log('QuickTour: Deleted user tour status from SharePoint list');
      }
    } catch (error) {
      // console.error('QuickTour: Error deleting from SharePoint list:', error);
    }
    
    // Also clear localStorage for backward compatibility
    const storageKey = this._getTourStorageKey();
    localStorage.removeItem(storageKey);
    sessionStorage.removeItem(storageKey + '_session');
    
    // Clear localStorage registry as well
    try {
      const allStates = JSON.parse(localStorage.getItem(QuickTourApplicationCustomizer.TOUR_USER_REGISTRY) || '{}');
      if (allStates[userEmail]) {
        delete allStates[userEmail];
        localStorage.setItem(QuickTourApplicationCustomizer.TOUR_USER_REGISTRY, JSON.stringify(allStates));
      }
    } catch (error) {
      // console.error('QuickTour: Error clearing localStorage registry:', error);
    }
    
    // Reset internal flags
    this._tourStarted = false;
    this._tourInitialized = false;
    
    // console.log('QuickTour: Tour status completely reset for current user');
  }

  /**
   * Public method to check current tour status (for debugging)
   */
  public async getCurrentTourStatus(): Promise<string> {
    return await this._getTourStatus();
  }

    public forceTourStart(): void {
    if (this._isMobile()) {
      return;
    }

    if (!this._tourStarted) {
      // console.log('QuickTour: Force starting tour');
      this._startTour();
    }
  }
}




// Simple global helper functions
(window as any).resetQuickTour = async () => {
  if (QuickTourApplicationCustomizer._instance) {
    await QuickTourApplicationCustomizer._instance.resetTourStatus();
  }
};

(window as any).checkTourStatus = async () => {
  if (QuickTourApplicationCustomizer._instance) {
    const status = await QuickTourApplicationCustomizer._instance.getCurrentTourStatus();
    // console.log('Current tour status:', status);
    return status;
  }
  return 'No instance found';
};

(window as any).forceTour = () => {
  if (QuickTourApplicationCustomizer._instance) {
    (QuickTourApplicationCustomizer._instance as any).forceTourStart();
  }
};

// Simple tour statistics
(window as any).getTourStatistics = async () => {
  if (QuickTourApplicationCustomizer._instance) {
    const stats = await QuickTourApplicationCustomizer._instance.getTourStatistics();
    // console.table(stats);
    return stats;
  }
  return 'No instance found';
};