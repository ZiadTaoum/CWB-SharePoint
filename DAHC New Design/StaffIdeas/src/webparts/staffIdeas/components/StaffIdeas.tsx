import * as React from 'react';
import styles from './StaffIdeas.module.scss';
import type { IStaffIdeasProps } from './IStaffIdeasProps';
import { SPFI, spfi } from '@pnp/sp';
import { MessageBar, MessageBarType, TextField } from '@fluentui/react';
import { SPFx } from '@pnp/sp/presets/all';
import { processApprovedThoughts } from '../services/StarPointsService';
// import { logToList } from '../services/SpLogger'; // disabled: avoid WebPartLogs REST writes (400s)

const SHARE_YOUR_THOUGHTS_LIST_TITLE = "Share Your Thoughts";

interface ILookupChoice {
  id: number;
  label: string;
}

export interface IStaffIdeasState {
  ideaText: string;
  successMessage: string;
  errorMessage: string;
  isSubmitting: boolean;
  selectedType: string;
  selectedTypeId: number | null;
  selectedCategory: string;
  selectedCategoryId: number | null;
  typeChoices: ILookupChoice[];
  categoryChoices: ILookupChoice[];
  typeDropdownOpen: boolean;
  categoryDropdownOpen: boolean;
  maxCharacters: number;
  loading: boolean;
}

// Simple Loader Component (matching DahcNetwaysDynamicListing style)
const Loader = ({ isArabic }: { isArabic?: boolean }) => (
  <div className="loaderContainer">
    <div className="loader"></div>
    <div style={{ marginTop: "8px", color: "#666" }}>
      {isArabic ? "جاري تحميل العناصر..." : "Loading items..."}
    </div>
  </div>
);

export default class StaffIdeas extends React.Component<IStaffIdeasProps, IStaffIdeasState> {
  private _sp: SPFI;
  private isArabic: boolean;
  private _approvalCheckInterval: NodeJS.Timeout | null = null;
  private typeDropdownRef: React.RefObject<HTMLDivElement>;
  private categoryDropdownRef: React.RefObject<HTMLDivElement>;

  constructor(props: IStaffIdeasProps) {
    super(props);

    this.isArabic = window.location.href.toLowerCase().includes('/arabic');

    // Get English site URL from current site (handles subsites correctly)
    const parentSiteUrl = this.getEnglishSiteUrl();

    this._sp = spfi(parentSiteUrl).using(SPFx(this.props.context));

    this.typeDropdownRef = React.createRef();
    this.categoryDropdownRef = React.createRef();

    this.state = {
      ideaText: '',
      successMessage: '',
      errorMessage: '',
      isSubmitting: false,
      selectedType: this.isArabic ? 'اختر النوع' : 'Select a Type',
      selectedTypeId: null,
      selectedCategory: this.isArabic ? 'اختر الفئة' : 'Select a Category',
      selectedCategoryId: null,
      typeChoices: [],
      categoryChoices: [],
      typeDropdownOpen: false,
      categoryDropdownOpen: false,
      maxCharacters: 500, // Default value, will be loaded from SiteSettings
      loading: true
    };
  }

  // Helper function to get English site URL from current site URL
  private getEnglishSiteUrl(): string {
    // Use web.absoluteUrl to get the current subsite, not the site collection root
    const currentUrl = this.props.context.pageContext.web.absoluteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        // No language segment found, append /English
        return `${url.origin}/${pathSegments.join('/')}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';

      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[StaffIdeas] Error parsing URL:', error);
      // Fallback: replace /Arabic with /English
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }

  private async _log(level: "Error" | "Warning" | "Info" | "Debug", message: string, details?: Record<string, unknown>, stack?: string): Promise<void> {
    // Logging to WebPartLogs is disabled. Keep a safe console-only log for debug.
    try {
      const ctx = this.props.context;
      const userEmail = ctx.pageContext.user.email;
      const userDisplayName = this.props.userDisplayName;
      const payload = {
        level,
        webPartName: "StaffIdeas",
        message,
        details: (typeof details === 'string' ? { message: details } : (details || {})),
        meta: {
          isArabic: this.isArabic,
          selectedType: this.state.selectedType,
          selectedCategory: this.state.selectedCategory
        },
        stack,
        userEmail,
        userDisplayName
      };
      console[level === 'Error' ? 'error' : (level === 'Warning' ? 'warn' : 'log')]('[WebPartLog Disabled]', payload);
    } catch {
      // never throw from logger
    }
  }


  private _handleIdeaChange = (event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, newValue?: string): void => {
    const text = newValue || '';
    // Enforce max length
    const maxLength = this.state.maxCharacters;
    const truncatedText = text.length > maxLength ? text.substring(0, maxLength) : text;
    this.setState({ ideaText: truncatedText });
  };

  private async _loadMaxCharactersFromSiteSettings(): Promise<void> {
    try {
      const settingsKey = 'ShareYourThoughtsMaxCharacters';
      
      // Try both possible list names: "Site Settings" and "SiteSettings"
      interface SiteSettingItem {
        Key: string;
        Value: string;
      }
      
      let items: SiteSettingItem[] = [];
      try {
        items = await this._sp.web.lists.getByTitle('Site Settings')
          .items
          .select('Key', 'Value')();
      } catch (firstError) {
        // If "Site Settings" fails, try "SiteSettings" (no space)
        try {
          items = await this._sp.web.lists.getByTitle('SiteSettings')
            .items
            .select('Key', 'Value')();
        } catch (secondError) {
          throw new Error(`Neither "Site Settings" nor "SiteSettings" list found. First error: ${firstError}, Second error: ${secondError}`);
        }
      }

      // Debug: Log what we found in the list
      console.log(`[StaffIdeas] Found ${items.length} item(s) in Site Settings list`);
      if (items.length > 0) {
        console.log(`[StaffIdeas] Available keys in Site Settings:`, items.map((item: SiteSettingItem) => item.Key));
      }

      // Find the setting by key (case-insensitive search as fallback)
      let setting = items.find((item: SiteSettingItem) => item.Key === settingsKey);
      
      // If exact match not found, try case-insensitive
      if (!setting) {
        setting = items.find((item: SiteSettingItem) => item.Key && item.Key.toLowerCase() === settingsKey.toLowerCase());
        if (setting) {
          console.warn(`[StaffIdeas] Found setting with case mismatch. Expected: "${settingsKey}", Found: "${setting.Key}"`);
        }
      }

      if (setting && setting.Value) {
        const maxChars = parseInt(setting.Value, 10);
        if (!isNaN(maxChars) && maxChars > 0) {
          this.setState({ maxCharacters: maxChars });
          await this._log("Info", "Loaded max characters from SiteSettings", { 
            maxCharacters: maxChars, 
            key: settingsKey,
            foundKey: setting.Key,
            totalItemsInList: items.length
          });
          return;
        } else {
          console.warn(`[StaffIdeas] Setting found but value is invalid: "${setting.Value}"`);
        }
      }
      
      // If not found or invalid value, fallback to 500
      this.setState({ maxCharacters: 500 });
      await this._log("Info", "Max characters not found in SiteSettings or invalid value, using default", { 
        defaultMaxCharacters: 500, 
        key: settingsKey,
        totalItemsInList: items.length,
        availableKeys: items.map((item: SiteSettingItem) => item.Key)
      });
    } catch (error: unknown) {
      // On error, fallback to 500
      this.setState({ maxCharacters: 500 });
      console.error("Error loading max characters from SiteSettings:", error);
      await this._log("Warning", "Failed to load max characters from SiteSettings, using default", { defaultMaxCharacters: 500 }, error instanceof Error ? error.stack : String(error));
    }
  }

  private _handleTypeChange = (choice: ILookupChoice): void => {
    this.setState({ selectedType: choice.label, selectedTypeId: choice.id, typeDropdownOpen: false });
  };

  private _handleCategoryChange = (choice: ILookupChoice): void => {
    this.setState({ selectedCategory: choice.label, selectedCategoryId: choice.id, categoryDropdownOpen: false });
  };

  private _toggleTypeDropdown = (): void => {
    if (!this.state.isSubmitting) {
      this.setState(prevState => ({ 
        typeDropdownOpen: !prevState.typeDropdownOpen,
        categoryDropdownOpen: false 
      }));
    }
  };

  private _toggleCategoryDropdown = (): void => {
    if (!this.state.isSubmitting) {
      this.setState(prevState => ({ 
        categoryDropdownOpen: !prevState.categoryDropdownOpen,
        typeDropdownOpen: false 
      }));
    }
  };

  private _handleClickOutside = (event: MouseEvent): void => {
    if (this.typeDropdownRef.current && !this.typeDropdownRef.current.contains(event.target as Node)) {
      if (this.categoryDropdownRef.current && !this.categoryDropdownRef.current.contains(event.target as Node)) {
        this.setState({ typeDropdownOpen: false, categoryDropdownOpen: false });
      }
    }
  };

  private _submitIdea = async (): Promise<void> => {
    const { ideaText, selectedType, selectedCategory } = this.state;
    const { userDisplayName } = this.props;

    const typePlaceholder = this.isArabic ? 'اختر النوع' : 'Select a Type';
    const categoryPlaceholder = this.isArabic ? 'اختر الفئة' : 'Select a Category';

    if (!ideaText.trim()) {
      this.setState({
        errorMessage: this.isArabic
          ? 'الرجاء إدخال فكرتك قبل الإرسال.'
          : 'Please enter your idea before submitting.'
      });
      // ⚠️ Log warning for validation
      await this._log("Warning", "Submit blocked: empty idea text");
      return;
    }

    if (selectedType === typePlaceholder) {
      this.setState({
        errorMessage: this.isArabic
          ? 'الرجاء اختيار نوع للفكرة.'
          : 'Please select a type for your idea.'
      });
      await this._log("Warning", "Submit blocked: missing type");
      return;
    }

    if (selectedCategory === categoryPlaceholder) {
      this.setState({
        errorMessage: this.isArabic
          ? 'الرجاء اختيار فئة للفكرة.'
          : 'Please select a category for your idea.'
      });
      await this._log("Warning", "Submit blocked: missing category");
      return;
    }

    this.setState({ isSubmitting: true, errorMessage: '', successMessage: '' });

    try {
      const fromText = this.isArabic ? 'من' : 'from';
      const { selectedTypeId, selectedCategoryId } = this.state;
      const itemPayload: Record<string, string | number> = {
        Title: `${selectedType} ${fromText} ${userDisplayName}`,
        IdeaDescription: ideaText,
        SubmittedBy: userDisplayName,
        SubmissionDate: new Date().toISOString(),
        // Align with Power Automate: default ProcessStatus is Pending
        ProcessStatus: 'Pending'
      };

      // IdeaType and IdeaCategory are lookup fields — submit using the lookup ID
      if (selectedTypeId != null) {
        itemPayload.IdeaTypeId = selectedTypeId;
      }
      if (selectedCategoryId != null) {
        itemPayload.IdeaCategoryId = selectedCategoryId;
      }

      // Capture the response which contains the new item with its ID
      const response = await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items.add(itemPayload);

      // Get the ID from the response with better error handling
      let newItemId: number | undefined;
      try {
        // Try different possible response structures
        if (response && response.data && response.data.Id) {
          newItemId = response.data.Id;
        } else if (response && response.Id) {
          newItemId = response.Id;
        } else {
          console.log("Response structure:", JSON.stringify(response));
          throw new Error("Could not find Id in the response");
        }
      } catch (err) {
        console.error("Error extracting ID from response:", err);
        // Continue without the ID - won't be able to award star points
      }

      // Removed legacy moderation status verification

      // 🎉 Log success (Info)
      await this._log("Info", "Idea submitted successfully", {
        itemId: newItemId,
        itemPayloadPreview: {
          Title: itemPayload.Title,
          IdeaTypeId: itemPayload.IdeaTypeId,
          IdeaCategoryId: itemPayload.IdeaCategoryId
        }
      });

      const userEmail = this.props.context.pageContext.user.email;

      // Log that the idea was submitted - star points will be awarded when approved
      await this._log("Info", "Idea submitted - star points will be awarded when approved", {
        userEmail,
        thoughtId: newItemId,
        message: "Star points will be automatically awarded when the idea is approved by the approver"
      });

      this.setState({
        ideaText: '',
        selectedType: typePlaceholder,
        selectedTypeId: null,
        selectedCategory: categoryPlaceholder,
        selectedCategoryId: null,
        successMessage: this.isArabic
          ? `تم إرسال ${selectedType} بنجاح! ستتم مراجعتها قريبًا.`
          : `${selectedType} submitted successfully! It will be reviewed for approval.`,
        isSubmitting: false
      });

      setTimeout(() => this.setState({ successMessage: '' }), 3000);

    } catch (error: unknown) {
      console.error('Error submitting idea:', error);
      this.setState({
        errorMessage: this.isArabic
          ? 'فشل في إرسال الفكرة. يرجى المحاولة مرة أخرى لاحقًا.'
          : 'Failed to submit idea. Please try again later.',
        isSubmitting: false
      });
      // ❌ Log error
      await this._log("Error", "Idea submission failed", { ideaTextLen: ideaText.length }, error instanceof Error ? error.stack : String(error));
    }
  };



  public async componentDidMount(): Promise<void> {
    document.addEventListener('click', this._handleClickOutside);
    
    try {
      // Load max characters from SiteSettings
      await this._loadMaxCharactersFromSiteSettings();

      // Fetch choices from dedicated lookup lists instead of choice fields
      const [typeRaw, categoryRaw] = await Promise.all([
        this._sp.web.lists.getByTitle('Idea Types').items
          .select('Id', 'Title', 'ArabicTitle', 'Show', 'Order0', 'Order')
          .top(500)(),
        this._sp.web.lists.getByTitle('Idea Categories').items
          .select('Id', 'Title', 'ArabicTitle', 'Show', 'Order0', 'Order')
          .top(500)()
      ]);

      const mapItems = (raw: any[]): ILookupChoice[] =>
        raw
          .filter(item => item.Show !== false)
          .sort((a, b) => (Number(a.Order0 ?? a.Order ?? 0)) - (Number(b.Order0 ?? b.Order ?? 0)))
          .map(item => ({
            id: item.Id,
            label: this.isArabic ? (item.ArabicTitle || item.Title) : item.Title
          }));

      this.setState({
        typeChoices: mapItems(typeRaw),
        categoryChoices: mapItems(categoryRaw),
        loading: false
      });

      await this._log("Info", "Loaded idea type/category choices from lookup lists", {
        typeCount: typeRaw.length,
        categoryCount: categoryRaw.length
      });

      // Expose debug methods to window for console access
      (window as any).checkThoughtStatus = (thoughtId: number) => this.checkThoughtStatus(thoughtId);
      (window as any).triggerApprovalCheck = () => this.triggerApprovalCheck();
      console.log("🔧 [DEBUG] Debug methods available:");
      console.log("   • window.checkThoughtStatus(thoughtId) - Check status of a specific thought");
      console.log("   • window.triggerApprovalCheck() - Manually trigger approval check");

      // ✅ Auto process approved ideas now and every 2 minutes
      await this._checkAndAwardApprovedThoughts();
      this._approvalCheckInterval = setInterval(() => {
        this._checkAndAwardApprovedThoughts().catch(() => {
          // Silently handle errors in background check
        });
      }, 2 * 60 * 1000);

    } catch (error: unknown) {
      console.error("Error fetching field choices", error);
      this.setState({
        errorMessage: this.isArabic
          ? "فشل في تحميل الخيارات. يرجى إعادة تحميل الصفحة."
          : "Failed to load choices. Please refresh the page.",
        loading: false
      });
      await this._log("Error", "Failed to load field choices", undefined, error instanceof Error ? error.stack : String(error));
    }
  }


  // This runs automatically and checks for newly approved items
  private async _checkAndAwardApprovedThoughts(): Promise<void> {
    try {
      console.log("🔍 Checking for newly approved thoughts...");
      
      const processedCount = await processApprovedThoughts(this._sp);
      await this._log("Info", "Processed approved thoughts for star points", { 
        processedCount,
        timestamp: new Date().toISOString()
      });
    } catch (error: unknown) {
      await this._log("Warning", "Failed to process approved thoughts", undefined, error instanceof Error ? error.stack : String(error));
    }
  }

  // Debug method to check status and points for a specific thought
  // Can be called from browser console: window.checkThoughtStatus(48)
  public async checkThoughtStatus(thoughtId: number): Promise<void> {
    try {
      console.log(`🔍 [DEBUG] Checking status for thought ${thoughtId}...`);
      
      // Get the thought item
      const thoughtItem = await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
        .getById(thoughtId)
        .select("Id", "Title", "ProcessStatus", "Author/Title", "Author/EMail", "Created", "Modified")
        .expand("Author")();

      if (!thoughtItem) {
        const errorMsg = `❌ Thought with ID ${thoughtId} not found.`;
        console.error(errorMsg);
        await this._log("Error", errorMsg, { thoughtId });
        return;
      }

      interface ThoughtWithStatus { 
        ProcessStatus?: string;
        Author?: { Title?: string; EMail?: string };
        Created?: string;
        Modified?: string;
      }
      
      const thought = thoughtItem as ThoughtWithStatus;
      const statusValue = String(thought.ProcessStatus ?? '').trim();
      const isApproved = statusValue.toLowerCase() === 'approved';
      const userEmail = thought.Author?.EMail || this.props.context.pageContext.user.email;

      // Check if points were already awarded
      let existingPoints: any[] = [];
      let pointsAwarded = false;
      let pointsDetails: any = null;
      
      try {
        existingPoints = await this._sp.web.lists.getByTitle("Star Points").items
          .select("Id", "Points", "Source", "Activity_Date", "UserEmail")
          .filter(`ThoughtsLookupId eq ${thoughtId}`)
          .top(10)();
        
        pointsAwarded = existingPoints.length > 0;
        if (pointsAwarded) {
          pointsDetails = existingPoints[0];
        }
      } catch (pointsError) {
        console.warn("⚠️ Could not check Star Points list:", pointsError);
      }

      // Check Star Points Configuration
      let configPoints: number | null = null;
      try {
        const config = await this._sp.web.lists.getByTitle("Star Points Configuration").items
          .select("Title", "Value")
          .filter(`Title eq 'ShareYourThoughts'`)
          .top(1)();
        
        if (config.length > 0) {
          configPoints = parseInt(config[0].Value);
        }
      } catch (configError) {
        console.warn("⚠️ Could not check Star Points Configuration:", configError);
      }

      const debugInfo = {
        thoughtId,
        title: thoughtItem.Title,
        status: statusValue,
        isApproved,
        userEmail,
        authorName: thought.Author?.Title || "Unknown",
        created: thought.Created,
        modified: thought.Modified,
        pointsAwarded,
        pointsDetails: pointsDetails ? {
          id: pointsDetails.Id,
          points: pointsDetails.Points,
          source: pointsDetails.Source,
          date: pointsDetails.Activity_Date,
          userEmail: pointsDetails.UserEmail
        } : null,
        configPoints,
        allExistingPoints: existingPoints.length
      };

      console.log("📊 [DEBUG] Thought Status Check Result:", debugInfo);
      
      // Build detailed console message
      console.log(`
╔═══════════════════════════════════════════════════════════╗
║  THOUGHT STATUS DEBUG - ID: ${thoughtId}
╠═══════════════════════════════════════════════════════════╣
║  Title: ${thoughtItem.Title || 'N/A'}
║  Status: ${statusValue || 'Not Set'} ${isApproved ? '✅ APPROVED' : '❌ NOT APPROVED'}
║  User: ${userEmail}
║  Author: ${thought.Author?.Title || 'Unknown'}
║  Created: ${thought.Created || 'N/A'}
║  Modified: ${thought.Modified || 'N/A'}
╠═══════════════════════════════════════════════════════════╣
║  POINTS STATUS:
║  • Points Awarded: ${pointsAwarded ? `✅ YES (${pointsDetails?.Points || 'N/A'} points)` : '❌ NO'}
║  • Config Points Value: ${configPoints !== null ? configPoints : '⚠️ NOT FOUND'}
║  • Existing Points Records: ${existingPoints.length}
╠═══════════════════════════════════════════════════════════╣
║  DIAGNOSIS:
${!isApproved 
  ? '║  ⚠️  This thought is NOT approved yet.\n║     Points will be awarded automatically when ProcessStatus = "Approved"\n║     (Use FlowTrigger extension to approve it)'
  : !pointsAwarded 
    ? '║  ⚠️  Thought is APPROVED but points NOT awarded yet.\n║     Automatic check runs every 2 minutes.\n║     You can manually trigger: window.triggerApprovalCheck()'
    : `║  ✅ Points were awarded on ${pointsDetails?.date || 'N/A'}\n║     Points: ${pointsDetails?.Points || 'N/A'}\n║     Source: ${pointsDetails?.Source || 'N/A'}`
}
╚═══════════════════════════════════════════════════════════╝
      `);

      await this._log("Info", "Thought status check completed", debugInfo);

    } catch (error: unknown) {
      const errorMsg = `Failed to check thought status: ${error instanceof Error ? error.message : String(error)}`;
      console.error(`❌ ${errorMsg}`, error);
      await this._log("Error", "Failed to check thought status", { thoughtId }, error instanceof Error ? error.stack : String(error));
    }
  }

  // Public method to manually trigger approval check (for debugging)
  public async triggerApprovalCheck(): Promise<void> {
    console.log("🔧 [DEBUG] Manually triggering approval check...");
    await this._checkAndAwardApprovedThoughts();
  }

  // Removed manual processing debug method



  // Debug method to manually approve the most recent pending item
  // private _manuallyApproveRecent = async (): Promise<void> => {
  //   try {
  //     console.log("🔧 Manually approving the most recent pending item...");
      
  //     // Get the most recent item
  //     const recentItems = await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
  //       .select("Id", "Title", "OData__ModerationStatus")
  //       .orderBy("Created", false)
  //       .top(1)();
      
  //     if (recentItems.length === 0) {
  //       console.log("ℹ️ No items found.");
  //       return;
  //     }
      
  //     const itemToApprove = recentItems[0];
  //     console.log(`🔧 Manually setting item ${itemToApprove.Id} to approved status: ${itemToApprove.Title}`);
  //     console.log(`Current status: ${itemToApprove.OData__ModerationStatus}`);
      
  //     // Manually set both moderation status fields to approved
  //     await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
  //       .getById(itemToApprove.Id)
  //       .update({
  //         OData__ModerationStatus: 0, // Set to Approved
  //         ApprovalStatus: "Approved"  // Also update the custom approval status field
  //       });
      
  //     console.log(`✅ Successfully set item ${itemToApprove.Id} to approved status`);
  //     void this._log("Info", "Manually approved recent item", { 
  //       itemId: itemToApprove.Id,
  //       itemTitle: itemToApprove.Title,
  //       previousStatus: itemToApprove.OData__ModerationStatus,
  //       newStatus: 0
  //     });
      
  //   } catch (error: unknown) {
  //     console.error("Failed to manually approve recent item:", error);
  //     void this._log("Error", "Failed to manually approve recent item", undefined, error instanceof Error ? error.stack : String(error));
  //   }
  // };

  // Debug method to check moderation status of recent items
  // Removed moderation status debug method

  // Debug method to discover list fields
  // private _discoverListFields = async (): Promise<void> => {
  //   try {
  //     console.log("🔍 Discovering list fields...");

  //     // Get list fields
  //     const listFields = await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).fields
  //       .select("InternalName", "Title", "TypeAsString")();

  //     console.log("📋 List fields:", listFields);

  //     // Get a sample item
  //     const sampleItem = await this._sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
  //       .top(1)();

  //     console.log("📋 Sample item:", sampleItem);

  //     void this._log("Info", "List fields discovered", { fields: listFields, sampleItem });
  //   } catch (error: unknown) {
  //     void this._log("Error", "Failed to discover list fields", undefined, error instanceof Error ? error.stack : String(error));
  //   }
  // };

  public componentWillUnmount(): void {
    document.removeEventListener('click', this._handleClickOutside);
    // Clean up the interval when component unmounts
    if (this._approvalCheckInterval) {
      clearInterval(this._approvalCheckInterval);
      this._approvalCheckInterval = null;
    }
  }

  // private get baseSiteUrl(): string {
  //   const currentUrl = this.props.context.pageContext.site.absoluteUrl;
  //   try {
  //     const url = new URL(currentUrl);
  //     const pathSegments = url.pathname.split('/').filter(seg => seg.length > 0);
  //     if (pathSegments.length >= 2) {
  //       return url.origin + '/' + pathSegments[0] + '/' + pathSegments[1];
  //     }
  //     return currentUrl;
  //   } catch {
  //     return currentUrl;
  //   }
  // }

  public render(): React.ReactElement<IStaffIdeasProps> {
    const { ideaText, successMessage, errorMessage, isSubmitting, selectedType, selectedCategory, maxCharacters, loading } = this.state;

    if (loading) {
      return <Loader isArabic={this.isArabic} />;
    }

    const typePlaceholder = this.isArabic ? 'اختر النوع' : 'Select a Type';
    const categoryPlaceholder = this.isArabic ? 'اختر الفئة' : 'Select a Category';
    // const assetsUrl = this.baseSiteUrl;

    return (
      <div
        className={styles.shareYourThoughtsContainer}
        style={{ textAlign: this.isArabic ? 'right' : 'left' }}
      >
        <div className={styles.sectionTitle}>
          <h1>{this.isArabic ? 'شاركنا أفكارك' : 'Share your Thoughts'}</h1>
          <svg width="72" height="2" viewBox="0 0 72 2" fill="none" xmlns="http://www.w3.org/2000/svg">
            <rect y="0.25" width="72" height="1.5" rx="0.75" fill="#0A233C" />
          </svg>
        </div>

        <div className={styles.sloganRow}>
          <p>{this.isArabic ? 'فكر. شارك. حسّن.' : 'Think. Share. Improve.'}</p>
        </div>

        <div className={styles.shareYourThoughts}>
          <p>{this.isArabic ? 'إذا كانت لديك فكرة جيدة، شاركها معنا' : 'If you would like to share your good thought with us,'}</p>
          <h3>{this.isArabic ? 'يمكنك من هنا' : 'You Can From Here'}</h3>
          <p className={styles.subText}>
            {this.isArabic
              ? 'شارك فكرتك اليوم — ما يبدو صغيرًا الآن قد يصبح تحسينًا كبيرًا للجميع.'
              : 'Post your thought today what seems small now could become the next big improvement for everyone.'}
          </p>

          {errorMessage && (
            <MessageBar messageBarType={MessageBarType.error} className={styles.messageBar}>
              {errorMessage}
            </MessageBar>
          )}

          <div className={styles.formRow}>
            <div className={styles.selectWrapper} ref={this.typeDropdownRef}>
              <label className="TypeLabel">
                {this.isArabic ? 'النوع' : 'Type'}
              </label>
              <div className={`custom-dropdown ${this.state.typeDropdownOpen ? 'custom-dropdown--open' : ''} ${isSubmitting ? 'custom-dropdown--disabled' : ''}`}>
                <button
                  type="button"
                  className="custom-dropdown__button"
                  onClick={this._toggleTypeDropdown}
                  disabled={isSubmitting}
                  aria-expanded={this.state.typeDropdownOpen}
                  aria-haspopup="listbox"
                >
                  <span className={`custom-dropdown__value ${selectedType === typePlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                    {selectedType}
                  </span>
                  <span className="custom-dropdown__arrow">
                    <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                  </span>
                </button>
                {this.state.typeDropdownOpen && (
                  <div className="custom-dropdown__menu">
                    <ul className="custom-dropdown__list" role="listbox">
                      {this.state.typeChoices.map((choice, index) => (
                        <li
                          key={index}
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
                {this.isArabic ? 'الفئة' : 'Category'}
              </label>
              <div className={`custom-dropdown ${this.state.categoryDropdownOpen ? 'custom-dropdown--open' : ''} ${isSubmitting ? 'custom-dropdown--disabled' : ''}`}>
                <button
                  type="button"
                  className="custom-dropdown__button"
                  onClick={this._toggleCategoryDropdown}
                  disabled={isSubmitting}
                  aria-expanded={this.state.categoryDropdownOpen}
                  aria-haspopup="listbox"
                >
                  <span className={`custom-dropdown__value ${selectedCategory === categoryPlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                    {selectedCategory}
                  </span>
                  <span className="custom-dropdown__arrow">
                    <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                  </span>
                </button>
                {this.state.categoryDropdownOpen && (
                  <div className="custom-dropdown__menu">
                    <ul className="custom-dropdown__list" role="listbox">
                      {this.state.categoryChoices.map((choice, index) => (
                        <li
                          key={index}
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

          <div className="textareaWrapper">
            <label className="ThoughtLabel">
              {this.isArabic ? 'فكرتك' : 'Your Thought'}
            </label>
            <TextField
              placeholder={this.isArabic ? 'شارك فكرتك...' : 'Share your thought...'}
              value={ideaText}
              onChange={this._handleIdeaChange}
              disabled={isSubmitting}
              multiline
              rows={3}
              maxLength={maxCharacters}
              className={styles.ideaTextarea}
              styles={{
                fieldGroup: { height: 70 },
                field: { height: '100%', resize: 'none', overflowY: 'auto' }
              }}
            />
            <div className="characterCounter">
              {ideaText.length} / {maxCharacters} {this.isArabic ? 'حرف' : 'Characters'}
            </div>
          </div>

          <div className={styles.submitRow}>
            <button
              onClick={this._submitIdea}
              className={styles.submitButton}
              disabled={
                isSubmitting ||
                !ideaText.trim() ||
                selectedType === typePlaceholder ||
                selectedCategory === categoryPlaceholder
              }
              style={{ display: 'flex', alignItems: 'center', gap: '8px' }}
            >
              {isSubmitting
                ? (this.isArabic ? 'جار الإرسال...' : 'Submitting...')
                : (
                  <>
                    {this.isArabic ? 'إرسال' : 'Submit'}
                    {/* <img 
                      src={`${assetsUrl}/Assets/DubaiHealth/images/SendIcon.svg`} 
                      alt="" 
                      width="16" 
                      height="16"
                      style={{ 
                        filter: 'brightness(0) invert(1)',
                        transform: this.isArabic ? 'rotate(180deg)' : 'none'
                      }}
                    /> */}
                  </>
                )}
            </button>

            <div className="successMessagePlaceholder">
              {successMessage && (
                <span className={styles.successMessage} >
                  {successMessage}
                </span>
              )}
            </div>

            {/* Removed debug/process/check buttons from production */}

            {/* <button
              onClick={this._manuallyApproveRecent}
              className={styles.submitButton}
              style={{ marginLeft: '10px', backgroundColor: '#ffc107', fontSize: '12px' }}
              title="Debug: Manually set the most recent item to approved status"
            >
              {this.isArabic ? 'موافقة يدوية' : 'Manual Approve'}
            </button> */}


            {/* <button
              onClick={this._discoverListFields}
              className={styles.submitButton}
              style={{ marginLeft: '10px', backgroundColor: '#28a745', fontSize: '12px' }}
              title="Debug: Discover list fields"
            >
              {this.isArabic ? 'اكتشاف الحقول' : 'Discover Fields'}
            </button> */}
          </div>
        </div>
      </div>
    );
  }
}
