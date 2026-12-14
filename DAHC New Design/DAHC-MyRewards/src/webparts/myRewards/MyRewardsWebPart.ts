import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import MyRewards from './components/MyRewards';
import { IMyRewardsProps } from './components/IMyRewardsProps';

import { spfi } from '@pnp/sp';
import { SPFx } from '@pnp/sp/presets/all';

const SHARE_YOUR_THOUGHTS_LIST_TITLE = 'Share Your Thoughts';
const STAR_POINTS_LIST_TITLE = 'Star Points';
const SURVEYS_LIST_TITLE = 'Latest Survey';

interface IMyRewardsDiagnostics {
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

export interface IMyRewardsWebPartProps {}

export default class MyRewardsWebPart extends BaseClientSideWebPart<IMyRewardsWebPartProps> {

  // previous SPFI instance removed; we create an SPFI scoped to the English site when needed
  private _items: any[] = [];
  private _loadError: any = null;
  private _diagnostics: IMyRewardsDiagnostics | null = null;
  private _resolvedUserEmail: string = '';
  private _root: Root | undefined;

  /**
   * Resolve the current user's email, falling back to UserPrincipalName when the
   * email is empty (mirrors QuickLinks handling for users with no email).
   * 1) Try pageContext.user.email
   * 2) Fall back to /_api/web/currentuser (Email, then UserPrincipalName)
   */
  private async _resolveUserEmail(englishSiteUrl: string): Promise<string> {
    const contextEmail = (this.context.pageContext.user.email || '').trim().toLowerCase();
    if (contextEmail) {
      return contextEmail;
    }

    try {
      const res = await fetch(`${englishSiteUrl}/_api/web/currentuser`, {
        method: 'GET',
        credentials: 'same-origin',
        headers: { Accept: 'application/json;odata=verbose' }
      });

      if (!res.ok) {
        console.warn('[MyRewards] currentuser fetch failed:', res.status, res.statusText);
        return '';
      }

      const text = await res.text();
      if (!text || !text.trim()) return '';

      const data = JSON.parse(text);
      const email = (data?.d?.Email || data?.d?.UserPrincipalName || '').trim().toLowerCase();
      return email;
    } catch (err) {
      console.warn('[MyRewards] Failed to resolve current user email:', err);
      return '';
    }
  }

  private _getEnglishSiteUrl(siteAbsoluteUrl: string): string {
    try {
      const url = new URL(siteAbsoluteUrl);
      const pathSegments = url.pathname.split('/').filter((segment) => segment.length > 0);
      const langIndex = pathSegments.findIndex((segment) => {
        const lower = segment.toLowerCase();
        return lower === 'english' || lower === 'arabic';
      });

      if (langIndex >= 0) {
        pathSegments[langIndex] = 'English';
      } else {
        pathSegments.push('English');
      }

      return `${url.origin}/${pathSegments.join('/')}`;
    } catch {
      if (/\/english(\/|$)/i.test(siteAbsoluteUrl)) {
        return siteAbsoluteUrl;
      }
      return `${siteAbsoluteUrl.replace(/\/$/, '')}/English`;
    }
  }

  public render(): void {
    const el = React.createElement(MyRewards, {
      userDisplayName: this.context.pageContext.user.displayName,
      userEmail: this._resolvedUserEmail || this.context.pageContext.user.email,
      items: this._items,
      loadError: this._loadError,
      diagnostics: this._diagnostics
    } as IMyRewardsProps & { loadError?: any });

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(el);
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
    super.onDispose();
  }

  protected async onInit(): Promise<void> {
    await super.onInit();

    try {
      // Always read from the English site version of the list.
      const currentSiteUrl = String(this.context.pageContext.site.absoluteUrl);
      const englishSiteUrl = this._getEnglishSiteUrl(currentSiteUrl);
      const englishSp = spfi(englishSiteUrl).using(SPFx(this.context));

      // Only fetch items that belong to the current user by UserEmail field.
      // Resolve the email with a UserPrincipalName fallback for users with no email
      // (mirrors QuickLinks handling), so the filter still matches those accounts.
      const userEmail = await this._resolveUserEmail(englishSiteUrl);
      this._resolvedUserEmail = userEmail;
      // Build an OData $filter that matches either UserEmail or Title (some lists store email in Title).
      // Escape single quotes by doubling them per OData rules.
      const escaped = userEmail.replace(/'/g, "''");
      const filter = escaped ? `(UserEmail eq '${escaped}' or Title eq '${escaped}')` : '';

      const diagnostics: IMyRewardsDiagnostics = {
        englishSiteUrl,
        currentSiteUrl,
        currentUserEmail: userEmail,
        filterApplied: filter,
        listChecks: {
          starPoints: false,
          thoughts: false,
          surveys: false
        },
        counts: {
          starPointsRows: 0,
          thoughtIds: 0,
          thoughtsHydrated: 0,
          thoughtsMissing: 0,
          surveyIds: 0,
          surveysHydrated: 0,
          surveysMissing: 0,
          finalRows: 0
        },
        warnings: []
      };

      const listChecks = await Promise.allSettled([
        englishSp.web.lists.getByTitle(STAR_POINTS_LIST_TITLE).select('Title')(),
        englishSp.web.lists.getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE).select('Title')(),
        englishSp.web.lists.getByTitle(SURVEYS_LIST_TITLE).select('Title')()
      ]);

      diagnostics.listChecks.starPoints = listChecks[0].status === 'fulfilled';
      diagnostics.listChecks.thoughts = listChecks[1].status === 'fulfilled';
      diagnostics.listChecks.surveys = listChecks[2].status === 'fulfilled';

      if (!diagnostics.listChecks.starPoints) {
        throw new Error(`List '${STAR_POINTS_LIST_TITLE}' is not accessible on ${englishSiteUrl}`);
      }

      if (!diagnostics.listChecks.thoughts) {
        diagnostics.warnings.push(`List '${SHARE_YOUR_THOUGHTS_LIST_TITLE}' is not accessible; thought names may be missing.`);
      }

      if (!diagnostics.listChecks.surveys) {
        diagnostics.warnings.push(`List '${SURVEYS_LIST_TITLE}' is not accessible; survey names may be missing.`);
      }

      // Fetch Star Points rows without $expand to avoid 400s in mixed-field environments.
      let itemsQueryPrimary: any = englishSp.web.lists
        .getByTitle(STAR_POINTS_LIST_TITLE)
        .items
        .select(
          'Id', 'Title', 'Points', 'Activity_Date', 'UserEmail',
          'ThoughtsLookupId',
          'SurveyLookupId'
        )
        .orderBy('Activity_Date', false)
        .top(200);

      if (filter) {
        itemsQueryPrimary = itemsQueryPrimary.filter(filter);
      }

      const baseItems: Array<any> = await itemsQueryPrimary();
      diagnostics.counts.starPointsRows = baseItems.length;

      const thoughtIds = Array.from(new Set(baseItems
        .map((it) => Number(it.ThoughtsLookupId || it.ThoughtsLookup))
        .filter((n: number) => Number.isFinite(n) && n > 0)));
      diagnostics.counts.thoughtIds = thoughtIds.length;

      const idToThought: Record<number, { Id: number; Title?: string; IdeaDescription?: string }> = {};
      for (const tid of thoughtIds) {
        try {
          const thought = await englishSp.web.lists
            .getByTitle(SHARE_YOUR_THOUGHTS_LIST_TITLE)
            .items
            .getById(tid)
            .select('Id', 'Title', 'IdeaDescription')();
          idToThought[tid] = thought as { Id: number; Title?: string; IdeaDescription?: string };
        } catch {
          diagnostics.counts.thoughtsMissing += 1;
        }
      }
      diagnostics.counts.thoughtsHydrated = Object.keys(idToThought).length;

      const surveyIds = Array.from(new Set(baseItems
        .map((it) => Number(it.SurveyLookupId || it.SurveyLookup))
        .filter((n: number) => Number.isFinite(n) && n > 0)));
      diagnostics.counts.surveyIds = surveyIds.length;

      const idToSurvey: Record<number, { Id: number; Title?: string; Arabic_Title?: string }> = {};
      for (const sid of surveyIds) {
        try {
          const survey = await englishSp.web.lists
            .getByTitle(SURVEYS_LIST_TITLE)
            .items
            .getById(sid)
            .select('Id', 'Title')();
          idToSurvey[sid] = survey as { Id: number; Title?: string; Arabic_Title?: string };
        } catch {
          diagnostics.counts.surveysMissing += 1;
        }
      }
      diagnostics.counts.surveysHydrated = Object.keys(idToSurvey).length;

      this._items = baseItems.map((it) => {
        const tid = Number(it.ThoughtsLookupId || it.ThoughtsLookup);
        const thoughtsLookup = Number.isFinite(tid) && idToThought[tid]
          ? { Id: tid, Title: idToThought[tid].Title, IdeaDescription: idToThought[tid].IdeaDescription }
          : undefined;

        const sid = Number(it.SurveyLookupId || it.SurveyLookup);
        const surveyLookup = Number.isFinite(sid) && idToSurvey[sid]
          ? { Id: sid, Title: idToSurvey[sid].Title, Arabic_Title: idToSurvey[sid].Arabic_Title }
          : undefined;

        return { ...it, ThoughtsLookup: thoughtsLookup, SurveyLookup: surveyLookup };
      });

      diagnostics.counts.finalRows = this._items.length;
      this._diagnostics = diagnostics;

      console.log('[MyRewards] Star Points diagnostics', diagnostics);
    } catch (e: any) {
      this._items = [];
      this._loadError = { message: e?.message || String(e), stack: e?.stack };
      this._diagnostics = {
        englishSiteUrl: this._getEnglishSiteUrl(String(this.context.pageContext.site.absoluteUrl)),
        currentSiteUrl: String(this.context.pageContext.site.absoluteUrl),
        currentUserEmail: this._resolvedUserEmail || (this.context.pageContext.user.email || '').toLowerCase(),
        filterApplied: '',
        listChecks: {
          starPoints: false,
          thoughts: false,
          surveys: false
        },
        counts: {
          starPointsRows: 0,
          thoughtIds: 0,
          thoughtsHydrated: 0,
          thoughtsMissing: 0,
          surveyIds: 0,
          surveysHydrated: 0,
          surveysMissing: 0,
          finalRows: 0
        },
        warnings: [e?.message || String(e)]
      };
      console.error('[MyRewards] Failed to load Star Points', this._loadError);
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
