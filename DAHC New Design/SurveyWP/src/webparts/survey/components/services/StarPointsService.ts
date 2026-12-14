import { SPFI } from "@pnp/sp";

export const awardStarPoints = async (
  sp: SPFI,
  userEmail: string,
  points: number,
  source: string = "",
  thoughtsLookupId?: number,
  surveyLookupId?: number,
  latestSurveyLookupId?: number
) => {
  try {
    const finalPoints = Number.isFinite(points) ? points : 0;

    // Prepare the item data with required fields only
    const itemData: any = {
      UserEmail: userEmail,
      Points: finalPoints,
      Source: source,
      Activity_Date: new Date().toISOString()
    };

    // Try multiple strategies for adding lookup fields
    let success = false;
    
    // Strategy 1: Try with Id suffix format (most common)
    if (surveyLookupId && surveyLookupId > 0) {
      try {
        const strategy1Data = {
          ...itemData,
          SurveyLookupId: surveyLookupId
        };
        
        // console.log("Attempting Strategy 1 - Id suffix format");
        // console.log("Item data:", JSON.stringify(strategy1Data, null, 2));
        
        await sp.web.lists.getByTitle("Star Points").items.add(strategy1Data);
        // console.log(`${finalPoints} Star Points awarded to ${userEmail} from ${source || "Survey"} (Strategy 1)`);
        success = true;
        return;
        
      } catch (strategy1Error) {
        // console.log("Strategy 1 failed:", strategy1Error.message);
      }
    }
    
    // Strategy 2: Try with direct ID value
    if (!success && surveyLookupId && surveyLookupId > 0) {
      try {
        const strategy2Data = {
          ...itemData,
          SurveyLookup: surveyLookupId
        };
        
        // console.log("Attempting Strategy 2 - Direct ID value");
        // console.log("Item data:", JSON.stringify(strategy2Data, null, 2));
        
        await sp.web.lists.getByTitle("Star Points").items.add(strategy2Data);
        // console.log(`${finalPoints} Star Points awarded to ${userEmail} from ${source || "Survey"} (Strategy 2)`);
        success = true;
        return;
        
      } catch (strategy2Error) {
        // console.log("Strategy 2 failed:", strategy2Error.message);
      }
    }
    
    // Strategy 3: Try with object format
    if (!success && surveyLookupId && surveyLookupId > 0) {
      try {
        const strategy3Data = {
          ...itemData,
          SurveyLookup: { Id: surveyLookupId }
        };
        
        // console.log("Attempting Strategy 3 - Object format");
        // console.log("Item data:", JSON.stringify(strategy3Data, null, 2));
        
        await sp.web.lists.getByTitle("Star Points").items.add(strategy3Data);
        // console.log(`${finalPoints} Star Points awarded to ${userEmail} from ${source || "Survey"} (Strategy 3)`);
        success = true;
        return;
        
      } catch (strategy3Error) {
        // console.log("Strategy 3 failed:", strategy3Error.message);
      }
    }
    
    // Strategy 4: Add without lookup field if all else fails
    if (!success) {
      try {
        // console.log("Attempting Strategy 4 - No lookup field");
        // console.log("Item data:", JSON.stringify(itemData, null, 2));
        
        await sp.web.lists.getByTitle("Star Points").items.add(itemData);
        // console.log(`${finalPoints} Star Points awarded to ${userEmail} from ${source || "Survey"} (No lookup)`);
        success = true;
        
      } catch (strategy4Error) {
        // console.error("All strategies failed. Final error:", strategy4Error);
        throw strategy4Error;
      }
    }

  } catch (err) {
    // console.error("Failed to award star points:", err);
    
    // Try to get more detailed error information
    try {
      const lists = await sp.web.lists.select("Title")();
      const starPointsLists = lists.filter(list => 
        list.Title.toLowerCase().includes('star') || 
        list.Title.toLowerCase().includes('point')
      );
      
      if (starPointsLists.length > 0) {
        // console.log("Found related lists:", starPointsLists.map(l => l.Title));
      } else {
        // console.log("No lists containing 'star' or 'point' found");
      }
    } catch (listCheckError) {
      // console.error("Failed to check for alternative list names:", listCheckError);
    }
    
    // console.warn("Star points could not be awarded, but survey submission will continue");
  }
};

/**
 * Awards star points for completing a survey, connecting to Latest Survey list
 */
export const awardSurveyStarPoints = async (
  sp: SPFI,
  userEmail: string,
  surveyResponseId: number,
  surveyTitle: string
) => {
  try {
    // Look up the Latest Survey item with matching title
    const latestSurveys = await sp.web.lists.getByTitle("Latest Survey").items
    .select("ID", "Title", "IsExternal", "Points")
      .filter(`Title eq '${surveyTitle}'`)
      .top(1)();
    
    let latestSurveyId: number | undefined;
    
    if (latestSurveys.length > 0) {
      latestSurveyId = latestSurveys[0].ID;
      const isExternal = (latestSurveys[0] as any).IsExternal === true || String((latestSurveys[0] as any).IsExternal).toLowerCase() === 'true' || (latestSurveys[0] as any).IsExternal === 1 || String((latestSurveys[0] as any).IsExternal) === '1';
      // console.log(`Found Latest Survey item #${latestSurveyId} for "${surveyTitle}" (IsExternal: ${isExternal})`);

      if (isExternal) {
        // console.log(`Skipping star point award for external survey: ${surveyTitle}`);
        return; // Do not award points for external surveys
      }
      
      try {
        const sourceText = "Survey Completion";
     // const sourceText = `Survey Completion: ${surveyTitle}`; to display the specific survey title in Source column
        const configuredPoints = latestSurveys[0].Points;
        const parsedPoints = configuredPoints === null || configuredPoints === undefined || configuredPoints === ""
          ? 0
          : Number(configuredPoints);
        const points = Number.isFinite(parsedPoints) ? parsedPoints : 0;

        await awardStarPoints(
          sp,
          userEmail,
          points,
          sourceText,
          undefined, // No thoughts lookup ID
          latestSurveyId, // SurveyLookup: the survey definition (Latest Survey)
          undefined // No need for latestSurveyLookupId
        );
        // console.log(`Survey star points awarded to ${userEmail} for survey "${surveyTitle}" (Latest Survey ID: ${latestSurveyId})`);
        
      } catch (error) {
        // console.error(`Failed to award star points for "${surveyTitle}":`, error);
        // console.warn("Star points could not be awarded, but survey submission will continue");
      }
    } else {
      // console.warn(`No matching Latest Survey found for "${surveyTitle}"`);
      
      
      try {
        await awardStarPoints(
          sp,
          userEmail,
          0,
          "Survey Completion",  /** Survey Completion : ${surveyTitle} */
          undefined,
          undefined,
          undefined
        );
      } catch (error) {
        // console.error(`Failed to award star points for "${surveyTitle}" (no lookup):`, error);
        // console.warn("Star points could not be awarded (no lookup), but survey submission will continue");
      }
    }
  } catch (err) {
    // console.error("Failed to award survey star points:", err);
    // console.warn("Survey star points system encountered an error, but survey submission will continue");
  }
};

/**
 * Debug function to check StarPoints list field structure
 */
export const debugStarPointsFields = async (sp: SPFI) => {
  try {
    // console.log("Debugging StarPoints list fields...");
    
    // Get all fields from StarPoints list
    await sp.web.lists.getByTitle("Star Points").fields
      .select("Title", "InternalName", "TypeAsString", "LookupList", "LookupField")();
    
    // console.log("StarPoints list fields:");
    
    // Also check Latest Survey list ID
    await sp.web.lists.getByTitle("Latest Survey")
      .select("Id", "Title")();
  } catch (error) {
    // console.error("Error debugging fields:", error);
  }
};