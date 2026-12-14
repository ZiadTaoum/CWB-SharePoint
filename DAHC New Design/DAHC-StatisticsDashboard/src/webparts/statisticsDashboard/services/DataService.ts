import { SPFI } from "@pnp/sp";
import { spfi, SPFx } from "@pnp/sp";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IDataSourceConfig } from "../models/IDataSourceConfig";

export class DataService {
  private sp: SPFI;
  private context?: WebPartContext;
  private defaultWebAbsoluteUrl?: string;

  constructor(sp: SPFI, context?: WebPartContext, defaultWebAbsoluteUrl?: string) {
    this.sp = sp;
    this.context = context;
    this.defaultWebAbsoluteUrl = defaultWebAbsoluteUrl;
  }

  private resolveWebAbsoluteUrl(siteUrl?: string): string | undefined {
    if (!siteUrl) return this.defaultWebAbsoluteUrl;
    if (siteUrl.startsWith('http://') || siteUrl.startsWith('https://')) return siteUrl;
    return `${window.location.protocol}//${window.location.host}${siteUrl}`;
  }

  private getSpForConfig(config: IDataSourceConfig): { sp: SPFI; webUrl: string | undefined } {
    const webUrl = this.resolveWebAbsoluteUrl(config.siteUrl);
    if (webUrl && this.context) {
      return { sp: spfi(webUrl).using(SPFx(this.context)), webUrl };
    }
    return { sp: this.sp, webUrl: this.defaultWebAbsoluteUrl };
  }

  private resolveLookupIdFieldName(fieldName: string): string {
    // If the internal name already ends with "ID" (e.g. JobID), SharePoint usually exposes
    // the lookup id as "JobIDId" (not "JobId").
    if (fieldName.length > 2 && fieldName.endsWith('ID')) {
      return `${fieldName}Id`;
    }
    return `${fieldName}Id`;
  }

  private resolveLookupIdFieldNameAlt(fieldName: string): string {
    // Alternate mapping for cases where the internal name is not ending with "ID" but code/config
    // uses that style (JobID -> JobId). This keeps backward compatibility.
    if (fieldName.length > 2 && fieldName.endsWith('ID')) {
      return `${fieldName.slice(0, -2)}Id`;
    }
    return `${fieldName}Id`;
  }

  private buildSelectFieldVariants(fields: string[] | undefined): string[][] {
    if (!fields || fields.length === 0) return [[]];

    const normalizeOne = (f: string): string[] => {
      if (!f) return [];
      if (f === 'ID' || f === 'Id') return ['ID'];
      if (f.includes('/') || f.endsWith('Id')) return [f];
      if (f.length > 2 && f.endsWith('ID')) {
        const a = this.resolveLookupIdFieldName(f);
        const b = this.resolveLookupIdFieldNameAlt(f);
        return a === b ? [a] : [a, b];
      }
      return [f];
    };

    const perFieldOptions = fields.map(normalizeOne);

    // Cartesian product of field options (kept small: only lookup fields typically have 2 options)
    const variants: string[][] = [];
    const maxVariants = 8;

    const build = (idx: number, current: string[]) => {
      if (variants.length >= maxVariants) return;
      if (idx === perFieldOptions.length) {
        const unique = Array.from(new Set(current.filter(Boolean)));
        variants.push(unique);
        return;
      }

      const options = perFieldOptions[idx];
      for (const opt of options) {
        build(idx + 1, [...current, opt]);
        if (variants.length >= maxVariants) return;
      }
    };

    build(0, []);

    // De-dupe identical arrays
    const seen = new Set<string>();
    return variants.filter((v) => {
      const key = JSON.stringify(v);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  private applyLocalFilter(items: any[], filter: string): any[] {
    if (!filter || !Array.isArray(items) || items.length === 0) return items;

    // Minimal fallback filter evaluator for common simple cases.
    // Supports: <Field> eq <value> joined by "and".
    // Values supported: true/false, 1/0, 'string'
    const parts = filter.split(/\s+and\s+/i).map(p => p.trim()).filter(Boolean);
    if (parts.length === 0) return items;

    const evalOne = (item: any, expr: string): boolean | undefined => {
      const m = expr.match(/^([A-Za-z0-9_]+)\s+(eq|ne)\s+(.+)$/i);
      if (!m) return undefined;

      const field = m[1];
      const op = m[2].toLowerCase();
      let raw = m[3].trim();

      let expected: any;
      if (/^true$/i.test(raw)) expected = true;
      else if (/^false$/i.test(raw)) expected = false;
      else if (/^(0|1)$/.test(raw)) expected = raw === '1';
      else {
        const sm = raw.match(/^'(.*)'$/);
        if (!sm) return undefined;
        expected = sm[1];
      }

      const actual = item?.[field];
      if (actual === undefined || actual === null) {
        // Field is absent from the response (e.g. not in the select list).
        // The server already applied the filter, so we cannot re-evaluate it here.
        // Return undefined to signal "skip this condition" rather than incorrectly
        // excluding (false) or including (true) based on a missing value.
        return undefined;
      }

      const actualNorm = typeof expected === 'boolean' ? Boolean(actual) : String(actual);
      const expectedNorm = typeof expected === 'boolean' ? expected : String(expected);

      const res = actualNorm === expectedNorm;
      return op === 'ne' ? !res : res;
    };

    return items.filter(item => {
      for (const expr of parts) {
        const r = evalOne(item, expr);
        if (r === undefined) {
          // Unknown/complex expression: don't block items.
          continue;
        }
        if (!r) return false;
      }
      return true;
    });
  }

  public async fetchData(config: IDataSourceConfig): Promise<any[]> {
    const { sp } = this.getSpForConfig(config);
    const webUrl = this.resolveWebAbsoluteUrl(config.siteUrl) || this.defaultWebAbsoluteUrl;
    const selectVariants = this.buildSelectFieldVariants(config.fields);

    const topValueRaw: any = (config as any).top;
    const topValue = topValueRaw === undefined || topValueRaw === null ? undefined : Number(topValueRaw);
    const topApplied = typeof topValue === 'number' && !isNaN(topValue) && topValue > 0 ? topValue : undefined;

    console.log('[DataService] fetchData: start', {
      webUrl,
      listName: config.listName,
      filter: config.filter,
      orderBy: config.orderBy,
      top: topValueRaw,
      topApplied,
      fields: config.fields
    });

    for (let attempt = 0; attempt < selectVariants.length; attempt++) {
      const selectFields = selectVariants[attempt];
      try {
        let query = sp.web.lists.getByTitle(config.listName).items;

        if (selectFields.length > 0) {
          query = query.select(...selectFields);
        }

        if (config.filter) {
          query = query.filter(config.filter);
        }

        if (config.orderBy) {
          const [field, direction] = config.orderBy.split(' ');
          query = direction?.toLowerCase() === 'desc'
            ? query.orderBy(field, false)
            : query.orderBy(field, true);
        }

        if (topApplied !== undefined) {
          query = query.top(topApplied);
        }

        const maybeUrlFn = (query as any)?.toUrl;
        if (typeof maybeUrlFn === 'function') {
          try {
            console.log('[DataService] fetchData: url', {
              webUrl,
              listName: config.listName,
              url: maybeUrlFn.call(query)
            });
          } catch {
            // ignore
          }
        }

        const items = await query();

        if (items.length === 0) {
          try {
            const baseItems = sp.web.lists.getByTitle(config.listName).items;

            const cases: Array<{ name: string; q: any }> = [
              { name: 'top5_base', q: baseItems.top(5) },
              { name: 'top5_select', q: baseItems.select('ID', 'Title', 'Status').top(5) },
              { name: 'top5_orderby_created_desc', q: baseItems.orderBy('Created', false).top(5) },
              { name: 'top5_select_orderby_created_desc', q: baseItems.select('ID', 'Title', 'Status', 'Created').orderBy('Created', false).top(5) },
            ];

            for (const c of cases) {
              const urlFn = (c.q as any)?.toUrl;
              if (typeof urlFn === 'function') {
                console.log('[DataService] fetchData: diag url', {
                  webUrl,
                  listName: config.listName,
                  case: c.name,
                  url: urlFn.call(c.q)
                });
              }

              const diagItems = await c.q();
              console.log('[DataService] fetchData: diag result', {
                webUrl,
                listName: config.listName,
                case: c.name,
                returned: diagItems.length,
                firstKeys: diagItems[0] ? Object.keys(diagItems[0]) : []
              });
            }
          } catch (sanityErr) {
            console.log('[DataService] fetchData: diag error', {
              webUrl,
              listName: config.listName,
              error: sanityErr
            });
          }
        }

        const filtered = config.filter ? this.applyLocalFilter(items, config.filter) : items;
        console.log('[DataService] fetchData: success', {
          webUrl,
          listName: config.listName,
          select: selectFields,
          returned: items.length,
          afterLocalFilter: filtered.length
        });
        return filtered;
      } catch (error: any) {
        const message = String(error?.message || '');
        const responseText = String(error?.responseText || '');
        const canRetry = attempt < selectVariants.length - 1;

        console.error(
          `Error fetching data. webUrl=${webUrl || '(unknown)'} listTitle=${config.listName} select=${JSON.stringify(selectFields)}`,
          error
        );

        if (!canRetry) {
          return [];
        }

        const looksLikeLookupSelectIssue =
          message.includes("$expand") ||
          responseText.includes("$expand") ||
          responseText.includes("The query to field") ||
          responseText.includes("does not exist");

        if (!looksLikeLookupSelectIssue) {
          return [];
        }
      }
    }

    return [];
  }

  public async fetchMultipleSources(sources: { [key: string]: IDataSourceConfig }): Promise<{ [key: string]: any[] }> {
    const results: { [key: string]: any[] } = {};
    
    const entries = Object.keys(sources).map(key => ({ key, config: sources[key] }));
    for (const entry of entries) {
      console.log('[DataService] fetchMultipleSources: fetching', {
        key: entry.key,
        listName: entry.config.listName,
        filter: entry.config.filter
      });
      results[entry.key] = await this.fetchData(entry.config);
      console.log('[DataService] fetchMultipleSources: done', {
        key: entry.key,
        count: (results[entry.key] || []).length
      });
    }

    return results;
  }

  public aggregateData(data: any[], groupByField: string, valueField?: string): { [key: string]: number } {
    const aggregated: { [key: string]: number } = {};

    data.forEach(item => {
      const key = item[groupByField] || 'Unknown';
      if (valueField) {
        aggregated[key] = (aggregated[key] || 0) + (Number(item[valueField]) || 0);
      } else {
        aggregated[key] = (aggregated[key] || 0) + 1;
      }
    });

    return aggregated;
  }

  public filterData(data: any[], filters: { [field: string]: any }): any[] {
    return data.filter(item => {
      const filterKeys = Object.keys(filters);
      return filterKeys.every((field: string) => {
        const value = filters[field];
        if (!value) return true;

        if (field === 'Year') {
          const created = item.Created ? new Date(item.Created) : null;
          if (!created || isNaN(created.getTime())) return false;
          return String(created.getFullYear()) === String(value);
        }

        if (field === 'Month') {
          const created = item.Created ? new Date(item.Created) : null;
          if (!created || isNaN(created.getTime())) return false;
          const monthNames = [
            'january', 'february', 'march', 'april', 'may', 'june',
            'july', 'august', 'september', 'october', 'november', 'december'
          ];
          const createdMonthName = monthNames[created.getMonth()];
          return String(value).toLowerCase() === createdMonthName;
        }

        // If the config/filter uses a lookup field name (e.g. JobID) but the returned payload
        // contains JobIDId, compare against the id field.
        const direct = item[field];
        if (direct !== undefined && direct !== null) {
          return String(direct) === String(value);
        }

        const idField = this.resolveLookupIdFieldName(field);
        if (item[idField] !== undefined && item[idField] !== null) {
          return String(item[idField]) === String(value);
        }

        return false;
      });
    });
  }
}
