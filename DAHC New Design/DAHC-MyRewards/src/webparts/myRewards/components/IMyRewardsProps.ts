export interface IMyRewardsDiagnostics {
  englishSiteUrl: string;
  currentSiteUrl: string;
  currentUserEmail: string;
  filterApplied: string;
  listChecks: {
    starPoints: boolean;
    thoughts: boolean;
    surveys: boolean;
  };
  counts: {
    starPointsRows: number;
    thoughtIds: number;
    thoughtsHydrated: number;
    thoughtsMissing: number;
    surveyIds: number;
    surveysHydrated: number;
    surveysMissing: number;
    finalRows: number;
  };
  warnings: string[];
}

export interface IMyRewardsProps {
  userDisplayName: string;
  items: any[];
  userEmail?: string;
  loadError?: any;
  diagnostics?: IMyRewardsDiagnostics | null;
}
