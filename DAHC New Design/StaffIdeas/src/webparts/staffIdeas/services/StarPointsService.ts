// services/StarPointsService.ts
import { SPFI } from "@pnp/sp";
import "@pnp/sp/items"; // adds approve/deny methods to IItem

const SHARE_YOUR_THOUGHTS_LIST_TITLE = "Share Your Thoughts";

interface StarPointItemData {
  UserEmail: string;
  Points: number;
  Source: string;
  Activity_Date: string;
  ThoughtsLookupId?: number;
  SurveyLookupId?: number;
  Title?: string;
}

export const awardStarPoints = async (
  sp: SPFI,
  userEmail: string,
  webPartKey: string | number, // can be string key or direct number
  source: string = "",
  thoughtsLookupId?: number,
  surveyLookupId?: number
): Promise<void> => {
  try {
    let finalPoints: number;

    if (typeof webPartKey === "number") {
      // Direct point value passed
      finalPoints = webPartKey;
    } else {
      // Lookup point value from config list based on web part key
      const config = await sp.web.lists.getByTitle("Star Points Configuration").items
        .select("Title", "Value")
        .filter(`Title eq '${webPartKey}'`)
        .top(1)(); // ✅ function call required here

      if (config.length === 0) {
        console.warn(`⚠️ No Star Points Configuration entry found for '${webPartKey}'. Awarding 0 points.`);
        finalPoints = 0;
      } else {
        finalPoints = parseInt(config[0].Value);
      }
    }

    // Prepare the item data with optional lookup fields
    const itemData: StarPointItemData = {
      UserEmail: userEmail,
      Points: finalPoints,
      Source: source,
      Activity_Date: new Date().toISOString()
    };

    // Add lookup fields if provided
    if (thoughtsLookupId) {
      itemData.ThoughtsLookupId = thoughtsLookupId;

      // Also set the StarPoints Title to the idea Title for easier reporting
      try {
        const thought = await sp.web.lists
          .getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE)
          .items
          .getById(thoughtsLookupId)
          .select("Id", "Title")();
        if (thought && typeof thought.Title === "string") {
          itemData.Title = thought.Title;
        }
      } catch (titleErr) {
        console.warn("awardStarPoints: Failed to fetch thought title for lookup", { thoughtsLookupId, titleErr });
      }
    }

    if (surveyLookupId) {
      itemData.SurveyLookupId = surveyLookupId;
    }

    await sp.web.lists.getByTitle("Star Points").items.add(itemData);

    console.log(`${finalPoints} Star Points awarded to ${userEmail} from ${source || webPartKey}`);
  } catch (err) {
    console.error("❌ Failed to award star points:", err);
  }
};

/**
 * Awards star points for approved thoughts/ideas
 * This function ONLY awards points if the thought is actually approved
 * @param sp The SharePoint instance
 * @param userEmail User's email address
 * @param thoughtsId ID of the thought to check and potentially award
 * @param webPartKey Key for Star Points Configuration or direct point value
 * @param skipApprovalCheck Only set to true when you've already verified the item is approved
 */
export const awardApprovedThoughtStarPoints = async (
  sp: SPFI,
  userEmail: string,
  thoughtsId: number,
  webPartKey: string | number = "ShareYourThoughts",
  skipApprovalCheck: boolean = false
): Promise<void> => {
  try {
    console.log(`🔍 Checking ProcessStatus for thought ${thoughtsId}...`);

    if (!skipApprovalCheck) {
      // Use custom choice column 'ProcessStatus' (Pending | Approved | Rejected)
      const thoughtItem = await sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
        .getById(thoughtsId)
        .select("Id", "ProcessStatus")();

      if (!thoughtItem) {
        console.warn(`⚠️ Thought with ID ${thoughtsId} not found.`);
        return;
      }

      interface ThoughtWithStatus { ProcessStatus?: string }
      const statusValue = String((thoughtItem as ThoughtWithStatus).ProcessStatus ?? '').trim();
      const isApproved = statusValue.toLowerCase() === 'approved';

      console.log(`🔍 ProcessStatus='${statusValue}' → Approved=${isApproved}`);
      if (!isApproved) {
        console.log(`ℹ️ Thought ${thoughtsId} is NOT approved yet. No star points will be awarded.`);
        return;
      }

      console.log(`✅ Thought ${thoughtsId} is APPROVED. Proceeding to award star points...`);
    } else {
      console.log(`✅ Approval check skipped for thought ${thoughtsId} (already verified as approved)`);
    }

    // Check if star points have already been awarded for this thought
    const existingPoints = await sp.web.lists.getByTitle("Star Points").items
      .select("Id")
      .filter(`ThoughtsLookupId eq ${thoughtsId}`)
      .top(1)();

    if (existingPoints.length > 0) {
      console.log(`ℹ️ Star points already awarded for thought ${thoughtsId}. Skipping duplicate award.`);
      return;
    }

    // Award star points for the approved thought
    await awardStarPoints(
      sp,
      userEmail,
      webPartKey,
      "Share Your Thoughts", // Source description
      thoughtsId, // thoughtsLookupId
      undefined // surveyLookupId - not applicable here
    );

    console.log(`🎉 Star points successfully awarded to ${userEmail} for approved thought #${thoughtsId}`);
  } catch (err) {
    console.error("❌ Failed to award approved thought star points:", err);
  }
};


/**
 * Ensures SharePoint moderation status is Approved when the custom
 * "Approval status" column is set to Approved.
 * Returns the number of items it approved.
 */
// Removed legacy moderation sync logic; approval now relies solely on custom ProcessStatus

/**
 * Awards star points for completing a survey
 * @param sp The SharePoint instance
 * @param userEmail User's email address
 * @param surveyId ID of the completed survey
 * @param webPartKey Key for Star Points Configuration or direct point value
 */
export const awardSurveyStarPoints = async (
  sp: SPFI,
  userEmail: string,
  surveyId: number,
  webPartKey: string | number = "Survey"
): Promise<void> => {
  try {
    // Call the main star points function with survey-specific parameters
    await awardStarPoints(
      sp,
      userEmail,
      webPartKey,
      "Survey Response", // Source description
      undefined, // No thoughts lookup ID for surveys
      surveyId // Use the surveyId as the surveyLookupId
    );

    console.log(`Survey star points awarded to ${userEmail} for survey #${surveyId}`);
  } catch (err) {
    console.error("❌ Failed to award survey star points:", err);
  }
};

/**
 * Processes approved thoughts and awards star points for them
 * This function should be called periodically or when approval status changes
 * @param sp The SharePoint instance
 */
export async function processApprovedThoughts(sp: SPFI): Promise<number> {
  try {
    console.log(`🔍 [processApprovedThoughts] Starting check for approved thoughts...`);
    
    // ✅ Get items that are Approved using custom ProcessStatus choice
    const approvedItems = await sp.web.lists
      .getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE)
      .items
      .select(
        "Id",
        "Title",
        "ProcessStatus",
        "Author/Title",
        "Author/EMail"
      )
      .expand("Author")
      .filter("ProcessStatus eq 'Approved'")
      .top(200)();

    console.log(`🎯 [processApprovedThoughts] Found ${approvedItems.length} item(s) with ProcessStatus = 'Approved'`);

    if (approvedItems.length === 0) {
      console.log(`ℹ️ [processApprovedThoughts] No approved items found. Nothing to process.`);
      return 0;
    }

    let processedCount = 0;
    let skippedCount = 0;
    let errorCount = 0;

    for (const item of approvedItems) {
      const email = item.Author?.EMail;
      const itemId = item.Id;
      const itemTitle = item.Title || 'Untitled';

      console.log(`\n📋 [processApprovedThoughts] Processing item ${itemId}: "${itemTitle}"`);

      if (!email) {
        console.warn(`⚠️ [processApprovedThoughts] Skipping item ${itemId}: no Author email`);
        skippedCount++;
        continue;
      }

      console.log(`   👤 User: ${email}`);

      try {
        // Check if star points have already been awarded for this item
        const existingPoints = await sp.web.lists.getByTitle("Star Points").items
          .select("Id", "Points", "Activity_Date")
          .filter(`ThoughtsLookupId eq ${itemId}`)
          .top(1)();

        if (existingPoints.length > 0) {
          console.log(`   ℹ️ [processApprovedThoughts] Star points already awarded for item ${itemId} (Points ID: ${existingPoints[0].Id}, Points: ${existingPoints[0].Points}, Date: ${existingPoints[0].Activity_Date}). Skipping.`);
          skippedCount++;
          continue;
        }

        console.log(`   💫 [processApprovedThoughts] No existing points found. Awarding star points...`);

        // Award star points using the existing helper function
        await awardStarPoints(
          sp,
          email,
          "ShareYourThoughts", // Use the config key
          "Share Your Thoughts",
          itemId // thoughtsLookupId
        );

        console.log(`   ✅ [processApprovedThoughts] Star points successfully awarded for approved item ${itemId}`);
        processedCount++;
      } catch (err) {
        console.error(`   ❌ [processApprovedThoughts] Failed to process item ${itemId}:`, err);
        errorCount++;
      }
    }

    console.log(`\n📊 [processApprovedThoughts] Summary:`);
    console.log(`   • Processed: ${processedCount}`);
    console.log(`   • Skipped: ${skippedCount}`);
    console.log(`   • Errors: ${errorCount}`);
    console.log(`   • Total approved items: ${approvedItems.length}`);

    return processedCount;
  } catch (error) {
    console.error("❌ [processApprovedThoughts] Error in processApprovedThoughts:", error);
    throw error;
  }
}



/**
 * Manual function to process a specific thought ID for star points
 * Useful for testing and debugging
 * @param sp The SharePoint instance
 * @param thoughtId The ID of the thought to process
 */
export const processSpecificThought = async (sp: SPFI, thoughtId: number): Promise<void> => {
  try {
    console.log(`🔍 Manually processing thought ${thoughtId}...`);

    // Get the thought item with all fields
    const thoughtItem = await sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
      .getById(thoughtId)();

    if (!thoughtItem) {
      console.warn(`⚠️ Thought with ID ${thoughtId} not found.`);
      return;
    }

    console.log(`📋 Thought ${thoughtId} data (all fields):`, thoughtItem);

    // Try to get user email safely - SubmittedBy is a string (display name)
    let userEmail: string | undefined;
    const submittedBy = thoughtItem.SubmittedBy;
    if (typeof submittedBy === 'string') {
      userEmail = submittedBy;
      console.log(`📧 Using display name as email: ${userEmail}`);
      console.log(`⚠️ Note: You may need to implement user lookup by display name to get actual email`);
    }

    console.log(`📧 User email: ${userEmail}`);

    if (typeof userEmail === 'string' && userEmail.trim() !== '') {
      await awardApprovedThoughtStarPoints(sp, userEmail, thoughtId, "ShareYourThoughts");
    } else {
      console.warn(`⚠️ Could not determine user email for thought ${thoughtId}`);
    }
  } catch (err) {
    console.error(`❌ Failed to process specific thought ${thoughtId}:`, err);
  }
};