// StarPointsService.ts
import { SPFI } from "@pnp/sp";

export const awardStarPoints = async (sp: SPFI, userEmail: string, points: number) => {
  try {
    await sp.web.lists.getByTitle("StarPoints").items.add({
      UserEmail: userEmail,
      Points: points
    });
    console.log(`${points} Star Points awarded to ${userEmail}`);
  } catch (err) {
    console.error("Failed to award star points:", err);
  }
};
