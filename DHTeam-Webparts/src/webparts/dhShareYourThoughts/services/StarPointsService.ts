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
      const config = await sp.web.lists.getByTitle("Site Settings").items
        .select("Title", "Value")
        .filter(`Title eq '${webPartKey}'`)
        .top(1)(); // ✅ function call required here

      if (config.length === 0) {
        console.warn(`⚠️ No Site Settings entry found for '${webPartKey}'. Awarding 0 points.`);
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
 * @param webPartKey Key for Site Settings or direct point value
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
    

    if (!skipApprovalCheck) {
      // Use custom choice column 'Status' (Pending | Approve | Reject)
      const thoughtItem = await sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
        .getById(thoughtsId)
        .select("Id", "Status")();

      if (!thoughtItem) {
        console.warn(`⚠️ Thought with ID ${thoughtsId} not found.`);
        return;
      }

      interface ThoughtWithStatus { Status?: string }
      const statusValue = String((thoughtItem as ThoughtWithStatus).Status ?? '').trim();
      const isApproved = statusValue.toLowerCase() === 'approve';

      
      if (!isApproved) {
        
        return;
      }

      
    } else {
      
    }

    // Check if star points have already been awarded for this thought
    const existingPoints = await sp.web.lists.getByTitle("Star Points").items
      .select("Id")
      .filter(`ThoughtsLookupId eq ${thoughtsId}`)
      .top(1)();

    if (existingPoints.length > 0) {
      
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

    
  } catch (err) {
    console.error("❌ Failed to award approved thought star points:", err);
  }
};


/**
 * Ensures SharePoint moderation status is Approved when the custom
 * "Approval status" column is set to Approved.
 * Returns the number of items it approved.
 */
// Removed legacy moderation sync logic; approval now relies solely on custom Status

/**
 * Awards star points for completing a survey
 * @param sp The SharePoint instance
 * @param userEmail User's email address
 * @param surveyId ID of the completed survey
 * @param webPartKey Key for Site Settings or direct point value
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
    
    
    // ✅ Get items that are Approved using custom Status choice
    const approvedItems = await sp.web.lists
      .getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE)
      .items
      .select(
        "Id",
        "Title",
        "Status",
        "Author/Title",
        "Author/EMail"
      )
      .expand("Author")
      .filter("Status eq 'Approve'")
      .top(200)();

    

    if (approvedItems.length === 0) {
      
      return 0;
    }

    let processedCount = 0;
    // let skippedCount = 0;
    // let errorCount = 0;

    for (const item of approvedItems) {
      const email = item.Author?.EMail;
      const itemId = item.Id;
      // const itemTitle = item.Title || 'Untitled';

      

      if (!email) {
        console.warn(`⚠️ [processApprovedThoughts] Skipping item ${itemId}: no Author email`);
        // skippedCount++;
        continue;
      }

      

      try {
        // Check if star points have already been awarded for this item
        const existingPoints = await sp.web.lists.getByTitle("Star Points").items
          .select("Id", "Points", "Activity_Date")
          .filter(`ThoughtsLookupId eq ${itemId}`)
          .top(1)();

        if (existingPoints.length > 0) {
          
          // skippedCount++;
          continue;
        }

        

        // Award star points using the existing helper function
        await awardStarPoints(
          sp,
          email,
          "ShareYourThoughts", // Use the config key
          "Share Your Thoughts",
          itemId // thoughtsLookupId
        );

        
        processedCount++;
      } catch (err) {
        console.error(`   ❌ [processApprovedThoughts] Failed to process item ${itemId}:`, err);
        // errorCount++;
      }
    }

    
    
    
    
    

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
    

    // Get the thought item with all fields
    const thoughtItem = await sp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).items
      .getById(thoughtId)();

    if (!thoughtItem) {
      console.warn(`⚠️ Thought with ID ${thoughtId} not found.`);
      return;
    }

    

    // Try to get user email safely - SubmittedBy is a string (display name)
    let userEmail: string | undefined;
    const submittedBy = thoughtItem.SubmittedBy;
    if (typeof submittedBy === 'string') {
      userEmail = submittedBy;
      
      
    }

    

    if (typeof userEmail === 'string' && userEmail.trim() !== '') {
      await awardApprovedThoughtStarPoints(sp, userEmail, thoughtId, "ShareYourThoughts");
    } else {
      console.warn(`⚠️ Could not determine user email for thought ${thoughtId}`);
    }
  } catch (err) {
    console.error(`❌ Failed to process specific thought ${thoughtId}:`, err);
  }
};