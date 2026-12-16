import { SPFI } from "@pnp/sp";
import { IList } from "@pnp/sp/lists";

export type HubMode = "home" | "directory" | "collection" | "reader" | "about" | "definitions" | "questions" | "alignment";
type Source = "policies" | "collections" | "groups" | "definitions" | "questions" | "clauses";
type Row = Record<string, unknown> & { Id: number };
type Field = { InternalName: string; Title: string; TypeAsString: string; LookupList?: string };

const sources = {
  policies: "Policies", collections: "Collections", groups: "Collection Groups",
  definitions: "Policy Hub Definitions", questions: "Policy Q&A", clauses: "Standard Clauses"
};

const columns = {
  policies: {
    name: "Policy Name|Title", code: "Policy ID|Document Code|Policy Code", summary: "Summary|Policy Summary|Description",
    category: "Policy Category", version: "Policy Version|Version", status: "Status", effective: "Effective Date",
    review: "Review Date|Next Review|Next Review Date", collection: "Collection|Policy Collection",
    group: "Group|Collection Group", order: "Order in Group", required: "Required for All Staff",
    owner: "Policy Owner", approvalBody: "Approving Body", approvalReference: "Approval Reference",
    regions: "Applicable Entities / Regions|Applies To", classification: "Classification", governance: "Governance Level",
    clauses: "Standard Clauses|ISO Clauses", related: "Related Policies|Related Documents",
    acknowledgementRequired: "Acknowledgement Required", acknowledgement: "Acknowledgement URL",
    training: "Training URL", source: "Source Record URL", jarvis: "Policy Assistant URL|Jarvis URL",
    grounding: "AI Grounding", speakUp: "Speak Up URL", change: "Request Change URL",
    rendition: "PDF Rendition", renditionVersion: "PDF Rendition Version"
  },
  collections: {
    name: "Collection Name|Title", summary: "Summary|Description", status: "Status",
    standard: "Standard|Management System Standard", alignment: "ISO Alignment URL|Alignment URL", order: "Display Order"
  },
  groups: { name: "Group Name|Title", collection: "Collection|Policy Collection", order: "Display Order", summary: "Summary|Description" },
  definitions: { name: "Term|Title", category: "Definition Category", definition: "Definition", order: "Display Order",
    shownToStaff: "ShownToStaffByDefault|Shown To Staff By Default" },
  questions: {
    question: "Question|Title", answer: "Answer", collection: "Collection|Policy Collection", topic: "Topic",
    featured: "Featured", status: "Answer Status", related: "Related Policies", owner: "Answer Owner",
    reviewed: "Last Reviewed", reviewedVersions: "Reviewed Policy Versions", demo: "Demo|Is Demo"
  },
  clauses: {
    code: "Clause|Title", heading: "Clause Heading", parent: "Parent Clause", level: "Clause Level",
    order: "Sort Order", standard: "Standard", coverage: "Coverage Expected", taggable: "Taggable|Is Taggable",
    applicable: "Applicable|Is Applicable"
  }
};

const required: Record<Source, string[]> = {
  policies: ["name", "code", "summary", "category", "version", "status", "effective", "review", "collection"],
  collections: ["name", "summary", "status"],
  groups: ["name", "collection", "order"],
  definitions: ["name", "category", "definition"],
  questions: ["question", "answer", "collection", "topic", "featured", "status", "related", "owner", "reviewed", "reviewedVersions"],
  clauses: ["code", "heading", "parent", "level", "order", "standard", "coverage"]
};

const joins: Partial<Record<Source, Record<string, Source>>> = {
  policies: { collection: "collections", group: "groups", clauses: "clauses", related: "policies" },
  groups: { collection: "collections" },
  questions: { collection: "collections", related: "policies" },
  clauses: { parent: "clauses" }
};

const sitePages = {
  home: "SitePages/Home.aspx", directory: "SitePages/AllPolicies.aspx", collection: "SitePages/Collection.aspx",
  reader: "SitePages/Policy.aspx", definitions: "SitePages/About.aspx", questions: "SitePages/PolicyQA.aspx",
  alignment: "SitePages/ISOAlignment.aspx", change: "SitePages/RequestAChange.aspx"
};

type QuickLink = "acknowledgement" | "training" | "sourceRecord" | "jarvis" | "faqs" | "speakUp" | "requestChange";

export interface HubConfig {
  lists?: Partial<Record<Source, string>>;
  fields?: Partial<Record<Source, Record<string, string>>>;
  pages?: Partial<Record<keyof typeof sitePages, string>>;
  links?: { viva?: string; jarvis?: string; speakUp?: string; owner?: string; acknowledgements?: string; academy?: string };
  // eslint-disable-next-line @rushstack/no-new-null -- JSON null explicitly disables the default destination.
  quickLinks?: Partial<Record<QuickLink, string | null>>;
  integrations?: { jarvis?: boolean; acknowledgements?: boolean; academy?: boolean };
  reviewerGroup?: string;
  alignmentPreviewCollectionId?: number;
  alignmentPublicPreview?: boolean;
  timeZone?: string;
  stylesheet?: string;
  homeDocumentControl?: string;
  about?: { supportUrl?: string; classificationCopy?: string; jarvisReady?: boolean };
}

export interface Collection {
  id: number; name: string; summary: string; live: boolean; standard: string; alignment?: string;
  order?: number;
}

export interface Policy {
  id: number; name: string; code: string; summary: string; category: string; status: string; version: string;
  effective: string; review: string; collectionId?: number; groupId?: number; order: number; required: boolean;
  clauseIds: number[]; relatedIds: number[]; file: string; operative: boolean;
  effectiveTime: number; recent: boolean;
  metadata: [string, string][]; actions: [string, string | undefined][]; rendition?: string;
  itemVersion: string;
}

export interface Question {
  id: number; question: string; answer: string; collectionIds: number[]; topic: string; featured: boolean;
  owner: string; reviewed: string; policies: Policy[];
}

interface AnswerReview {
  id: number;
  question: string;
  owner: string;
  url?: string;
}

interface SiteDates {
  today: string;
  tomorrowUtc: number;
  recentStartUtc: number;
}

export interface Clause {
  id: number; code: string; heading: string; parentId?: number; level: number;
  order: number; coverage: string; applicable: boolean; taggable: boolean;
}

export function positiveId(value: unknown): number | undefined {
  const text = String(value ?? "");
  const number = Number(text);
  return /^[1-9]\d*$/.test(text) && number <= 2147483647 ? number : undefined;
}

export function approvedUrl(value: unknown, webUrl: string, siteOnly = false): string | undefined {
  const raw = typeof value === "object" && value ? (value as { Url?: unknown }).Url : value;
  if (typeof raw !== "string" || !raw.trim()) return undefined;
  try {
    const web = new URL(webUrl);
    const url = new URL(raw.trim(), webUrl.replace(/\/$/, "") + "/");
    if (url.protocol !== "https:" && url.protocol !== "http:") return undefined;
    if (siteOnly && (url.origin !== web.origin || !url.pathname.toLowerCase().startsWith(web.pathname.toLowerCase().replace(/\/$/, "") + "/"))) return undefined;
    return url.href;
  } catch {
    return undefined;
  }
}

function literal(value: string): string { return "'" + value.replace(/'/g, "''") + "'"; }

function fileUrl(value: unknown, webUrl: string): string {
  // FileRef is the decoded SharePoint path. Keep #, %, and ? in file names.
  const path = typeof value === "string" && value.startsWith("/") && !value.startsWith("//")
    ? value.split("/").map(segment => encodeURIComponent(segment)).join("/") : value;
  return approvedUrl(path, webUrl, true) || "";
}

function values(value: unknown): unknown[] {
  if (Array.isArray(value)) return value;
  if (value && typeof value === "object" && "results" in value) return values((value as { results: unknown }).results);
  return value === undefined || value === null ? [] : [value];
}

function text(value: unknown): string {
  return values(value).map(entry => {
    if (typeof entry === "string" || typeof entry === "number") return String(entry).trim();
    return entry && typeof entry === "object" && "Title" in entry ? text((entry as { Title: unknown }).Title) : "";
  }).filter(Boolean).join(", ");
}

function ids(value: unknown): number[] {
  return values(value).map(entry => positiveId(entry && typeof entry === "object" && "Id" in entry ? (entry as { Id: unknown }).Id : entry))
    .filter((id): id is number => id !== undefined);
}

function yes(value: unknown): boolean {
  return value === true || value === 1 || /^(yes|true|1)$/i.test(text(value));
}

function date(value: unknown): string {
  return /^\d{4}-\d\d-\d\d/.exec(text(value))?.[0] || "";
}

function ordered(value: unknown): number {
  const result = Number(text(value));
  return text(value) && Number.isFinite(result) ? result : Number.MAX_SAFE_INTEGER;
}

function normalized(value: string): string { return value.toLowerCase().replace(/_x[0-9a-f]{4}_|[^a-z0-9]/g, ""); }

class SourceFields {
  public constructor(public readonly fields: Record<string, Field>) {}

  public value(row: Row, key: string): unknown { return row[this.fields[key]?.InternalName]; }
  public text(row: Row, key: string): string { return text(this.value(row, key)); }
  public ids(row: Row, key: string): number[] {
    const field = this.fields[key];
    return field ? ids(row[field.InternalName + "Id"] ?? row[field.InternalName]) : [];
  }
  public select(): string[] {
    return Object.values(this.fields).reduce<string[]>((fields, field) => {
      const name = field.InternalName;
      if (/^(User|Lookup)/.test(field.TypeAsString)) fields.push(name + "Id", name + "/Id", name + "/Title");
      else fields.push(name);
      return fields;
    }, ["Id"]);
  }
  public expand(): string[] {
    return Object.values(this.fields).filter(field => /^(User|Lookup)/.test(field.TypeAsString)).map(field => field.InternalName);
  }
}

export class PolicyHubData {
  private readonly schemas = new Map<Source, Promise<SourceFields>>();
  private dates?: Promise<SiteDates>;
  private libraryOptions?: Promise<{ EnableModeration: boolean; EnableMinorVersions: boolean }>;

  public constructor(private readonly sp: SPFI, public readonly webUrl: string, public readonly config: HubConfig) {}

  public get library(): string { return this.config.lists?.policies || sources.policies; }

  public get stylesheet(): string {
    const href = approvedUrl(this.config.stylesheet || "ExtensionCSS/policy-hub-pages.css", this.webUrl, true);
    if (!href) throw new Error("Use a Policy Hub stylesheet in the current SharePoint site.");
    return href;
  }

  public page(name: keyof typeof sitePages, params: Record<string, string | number> = {}): string {
    const href = approvedUrl(this.config.pages?.[name] || sitePages[name], this.webUrl, true);
    if (!href) throw new Error("Invalid Policy Hub page URL for " + name + ".");
    const url = new URL(href);
    Object.entries(params).forEach(([key, value]) => url.searchParams.set(key, String(value)));
    return url.href;
  }

  public link(value: unknown): string | undefined { return approvedUrl(value, this.webUrl); }

  public async canReview(): Promise<boolean> {
    const name = this.config.reviewerGroup?.trim();
    if (!name) return false;
    const groups = await this.sp.web.currentUser.groups.select("Title")();
    return groups.some(group => group.Title.toLowerCase() === name.toLowerCase());
  }

  public async canReadRestrictedAlignmentPage(): Promise<boolean> {
    const path = decodeURIComponent(new URL(this.page("alignment")).pathname);
    const page = await this.sp.web.getFileByServerRelativePath(path)
      .getItem<{ HasUniqueRoleAssignments: boolean }>("HasUniqueRoleAssignments");
    // SharePoint checks access to the page item, including membership through nested security groups.
    return page.HasUniqueRoleAssignments === true;
  }

  private list(source: Source): IList { return this.sp.web.lists.getByTitle(this.config.lists?.[source] || sources[source]); }

  private schema(source: Source): Promise<SourceFields> {
    let schema = this.schemas.get(source);
    if (!schema) {
      schema = this.loadSchema(source).catch(error => { this.schemas.delete(source); throw error; });
      this.schemas.set(source, schema);
    }
    return schema;
  }

  private async loadSchema(source: Source): Promise<SourceFields> {
    const list = this.list(source);
    const fields = await list.fields.select("InternalName", "Title", "TypeAsString")() as Field[];
    const mapping: Record<string, Field> = {};
    for (const [key, aliases] of Object.entries(columns[source])) {
      const configured = this.config.fields?.[source]?.[key];
      const field = configured
        ? fields.find(candidate => candidate.InternalName === configured)
        : aliases.split("|").map(alias => fields.find(candidate => normalized(candidate.Title) === normalized(alias) ||
          normalized(candidate.InternalName) === normalized(alias))).find(Boolean);
      if (field) mapping[key] = field;
      else if (configured || required[source].includes(key)) throw new Error("Map the " + source + "." + key + " column in the Policy Hub configuration.");
    }
    for (const [key, target] of Object.entries(joins[source] || {}) as Array<[string, Source]>) {
      const field = mapping[key];
      if (!field) continue;
      if (source === "clauses" && key === "parent" && field.TypeAsString === "Text") continue;
      const multi = (source === "policies" && ["clauses", "related"].includes(key)) || (source === "questions" && key === "related");
      const expected = multi ? "LookupMulti" : source === "questions" && key === "collection" ? /^Lookup(Multi)?$/ : /^Lookup$/;
      if (!(typeof expected === "string" ? field.TypeAsString === expected : expected.test(field.TypeAsString))) {
        throw new Error("Configure " + source + "." + key + " as a " + (multi ? "multiple-value " : "") + "SharePoint lookup.");
      }
      const [lookup, targetList] = await Promise.all([
        list.fields.getByInternalNameOrTitle(field.InternalName).select("LookupList")(),
        this.list(target).select("Id")()
      ]);
      const guid = (value: unknown): string => String(value || "").replace(/[{}]/g, "").toLowerCase();
      if (guid((lookup as Field).LookupList) !== guid(targetList.Id)) throw new Error("Check the lookup target for " + source + "." + key + ".");
    }
    return new SourceFields(mapping);
  }

  private async rows(source: Source, schema: SourceFields, filter?: string, extra: string[] = []): Promise<Row[]> {
    let query = this.list(source).items.select(...Array.from(new Set([...schema.select(), ...extra]))).orderBy("Id", true).top(200);
    const expansions = schema.expand();
    if (expansions.length) query = query.expand(...Array.from(new Set(expansions)));
    if (filter) query = query.filter(filter);
    const rows: Row[] = [];
    for await (const batch of query) rows.push(...batch as Row[]);
    return rows;
  }

  public async collections(): Promise<Collection[]> {
    const schema = await this.schema("collections");
    return (await this.rows("collections", schema)).map(row => ({
      id: row.Id, name: schema.text(row, "name"), summary: schema.text(row, "summary"),
      live: /^live$/i.test(schema.text(row, "status")), standard: schema.text(row, "standard"),
      alignment: approvedUrl(schema.value(row, "alignment"), this.webUrl, true),
      order: schema.text(row, "order") ? ordered(schema.value(row, "order")) : undefined
    })).filter(row => row.name).sort((left, right) => left.name.localeCompare(right.name));
  }

  public async groups(collectionId: number): Promise<{ id: number; name: string; order: number; summary: string }[]> {
    const schema = await this.schema("groups");
    return (await this.rows("groups", schema, schema.fields.collection.InternalName + "Id eq " + collectionId))
      .map(row => ({ id: row.Id, name: schema.text(row, "name"), order: ordered(schema.value(row, "order")), summary: schema.text(row, "summary") }))
      .filter(row => row.name).sort((left, right) => left.order - right.order || left.name.localeCompare(right.name));
  }

  private siteDates(): Promise<SiteDates> {
    if (!this.dates) this.dates = (async () => {
      const zone = this.sp.web.regionalSettings.timeZone;
      const today = date(await zone.utcToLocalTime(new Date()));
      if (!today) throw new Error("Could not determine today's date in the SharePoint site time zone.");
      const midnight = Date.parse(today);
      const utc = async (offset: number): Promise<number> => {
        const day = new Date(midnight + offset * 86400000).toISOString().slice(0, 10);
        const converted = await zone.localTimeToUTC(day + "T00:00:00");
        const value = Date.parse(/[Zz]|[+-]\d\d:\d\d$/.test(converted) ? converted : converted + "Z");
        if (!Number.isFinite(value)) throw new Error("Could not resolve the site's midnight in UTC.");
        return value;
      };
      const [tomorrowUtc, recentStartUtc] = await Promise.all([utc(1), utc(-90)]);
      return { today, tomorrowUtc, recentStartUtc };
    })().catch(error => { this.dates = undefined; throw error; });
    return this.dates;
  }

  private displayDate(value: unknown): string {
    const raw = text(value);
    const timeZone = this.config.timeZone;
    if (!timeZone || !raw.includes("T") || !Number.isFinite(Date.parse(raw))) return date(raw);
    const calendar = new Intl.DateTimeFormat("en-GB", { timeZone, year: "numeric", month: "2-digit", day: "2-digit" })
      .format(new Date(raw)).split("/");
    return calendar.length === 3 ? [calendar[2], calendar[1], calendar[0]].join("-") : date(raw);
  }

  private options(): Promise<{ EnableModeration: boolean; EnableMinorVersions: boolean }> {
    if (!this.libraryOptions) this.libraryOptions = this.list("policies").select("EnableModeration", "EnableMinorVersions")();
    return this.libraryOptions;
  }

  private policySelect(options: { EnableModeration: boolean }): string[] {
    return ["FileRef", "FileLeafRef", "FSObjType", "OData__UIVersionString", ...(options.EnableModeration ? ["OData__ModerationStatus"] : [])];
  }

  private policy(row: Row, schema: SourceFields, dates: SiteDates, options: { EnableModeration: boolean; EnableMinorVersions: boolean }): Policy {
    const get = (key: string): string => schema.text(row, key);
    const raw = get("effective");
    const effective = this.displayDate(raw);
    const effectiveTime = Date.parse(raw);
    const effectiveNow = raw.includes("T") ? effectiveTime < dates.tomorrowUtc : !!effective && effective <= dates.today;
    const recent = raw.includes("T") ? effectiveTime >= dates.recentStartUtc
      : !!effective && effective >= new Date(Date.parse(dates.today) - 90 * 86400000).toISOString().slice(0, 10);
    const itemVersion = text(row.OData__UIVersionString);
    const version = get("version");
    const status = get("status");
    const file = fileUrl(row.FileRef, this.webUrl);
    const operative = row.FSObjType !== null && row.FSObjType !== "" && Number(row.FSObjType) === 0 && !!file && status === "Published" && effectiveNow &&
      (!options.EnableModeration || row.OData__ModerationStatus === 0 || row.OData__ModerationStatus === "0") &&
      (!options.EnableMinorVersions || /^\d+\.0$/.test(itemVersion));
    const metadata: [string, string][] = [
      ["Policy owner", get("owner")], ["Approving body", get("approvalBody")], ["Approval reference", get("approvalReference")],
      ["Effective date", effective], ["Review date", this.displayDate(schema.value(row, "review"))], ["Applicable entities / regions", get("regions")],
      ["Classification", get("classification")], ["Governance level", get("governance")], ["Standard clauses", get("clauses")]
    ];
    const integrations = this.config.integrations;
    const links = this.config.links;
    const policyUrl = (key: string): string | undefined => this.link(schema.value(row, key));
    const quickLink = (key: QuickLink, fallback: () => string | undefined): string | undefined => {
      const configured = this.config.quickLinks?.[key];
      if (configured === undefined || configured === "") return fallback();
      return typeof configured === "string" && !configured.trim().startsWith("#") ? this.link(configured) : undefined;
    };
    const policyGrounded = /^(approved|yes|true)$/i.test(get("grounding"));
    const siteJarvis = this.link(links?.jarvis);
    const jarvis = integrations?.jarvis && this.config.quickLinks?.jarvis !== null
      ? policyGrounded ? quickLink("jarvis", () => policyUrl("jarvis") || siteJarvis) : siteJarvis
      : undefined;
    const actions: Policy["actions"] = [
      ["Acknowledge this policy", integrations?.acknowledgements && yes(schema.value(row, "acknowledgementRequired"))
        ? quickLink("acknowledgement", () => policyUrl("acknowledgement")) : undefined],
      ["My related training", integrations?.academy ? quickLink("training", () => policyUrl("training")) : undefined],
      ["Source record (iManage)", quickLink("sourceRecord", () => policyUrl("source"))],
      [policyGrounded ? "Ask Jarvis about this policy" : "Ask Jarvis", jarvis],
      ["Compliance FAQs", quickLink("faqs", () => this.page("questions"))],
      ["Raise a concern (Speak-Up)", quickLink("speakUp", () => policyUrl("speakUp") || this.link(links?.speakUp))],
      ["Request a change", quickLink("requestChange", () => policyUrl("change") || this.page("change"))]
    ];
    return {
      id: row.Id, name: get("name") || text(row.FileLeafRef), code: get("code"), summary: get("summary"),
      category: get("category"), status, version, effective, review: this.displayDate(schema.value(row, "review")), itemVersion, effectiveTime, recent,
      collectionId: schema.ids(row, "collection")[0], groupId: schema.ids(row, "group")[0], order: ordered(schema.value(row, "order")),
      required: yes(schema.value(row, "required")), clauseIds: schema.ids(row, "clauses"), relatedIds: schema.ids(row, "related"),
      file, operative, metadata: metadata.filter(([, value]) => value), actions,
      rendition: itemVersion && get("renditionVersion") === itemVersion ? approvedUrl(schema.value(row, "rendition"), this.webUrl, true) : undefined
    };
  }

  public async policies(collectionId?: number, reviewer = false, use?: "home" | "directory" | "collection" | "alignment"): Promise<Policy[]> {
    if (reviewer && !(await this.canReview())) throw new Error("You do not have access to policies under review.");
    const [schema, dates, options] = await Promise.all([this.schema("policies"), this.siteDates(), this.options()]);
    const needed = use === "home" ? ["required"] : use === "collection" ? ["group", "order"] : use === "alignment" ? ["clauses"] : [];
    for (const key of needed) if (!schema.fields[key]) throw new Error("Map the policies." + key + " column in the Policy Hub configuration.");
    const filters = ["FSObjType eq 0"];
    if (!reviewer) filters.push(schema.fields.status.InternalName + " eq 'Published'");
    if (reviewer && use === "directory") {
      const status = schema.fields.status.InternalName;
      filters.push("(" + ["Published", "Approved", "Under Review"].map(value => status + " eq " + literal(value)).join(" or ") + ")");
    }
    if (collectionId) filters.push(schema.fields.collection.InternalName + "Id eq " + collectionId);
    return (await this.rows("policies", schema, filters.join(" and "), this.policySelect(options)))
      .map(row => this.policy(row, schema, dates, options))
      .filter(policy => policy.operative || (reviewer && (use !== "directory" ||
        (!!policy.file && ["Approved", "Under Review"].includes(policy.status)))));
  }

  public async getPolicy(id: number, reviewer = false): Promise<Policy | undefined> {
    if (reviewer && !(await this.canReview())) return undefined;
    const [schema, dates, options] = await Promise.all([this.schema("policies"), this.siteDates(), this.options()]);
    let query = this.list("policies").items.getById(id).select(...Array.from(new Set([...schema.select(), ...this.policySelect(options)])));
    const expansions = schema.expand();
    if (expansions.length) query = query.expand(...Array.from(new Set(expansions)));
    const row = await query() as Row;
    const policy = this.policy(row, schema, dates, options);
    return policy.operative || (reviewer && Number(row.FSObjType) === 0 && !!policy.file) ? policy : undefined;
  }

  public async definitions(category: string): Promise<{ id: number; name: string; definition: string }[]> {
    const schema = await this.schema("definitions");
    const shownToStaff = schema.fields.shownToStaff;
    if (shownToStaff?.TypeAsString !== "Boolean") {
      throw new Error("Configure ShownToStaffByDefault as a Yes/No column in Policy Hub Definitions.");
    }
    const filter = schema.fields.category.InternalName + " eq " + literal(category) + " and " + shownToStaff.InternalName + " eq 1";
    return (await this.rows("definitions", schema, filter))
      .filter(row => yes(schema.value(row, "shownToStaff")))
      .map(row => ({ id: row.Id, name: schema.text(row, "name"), definition: schema.text(row, "definition"),
        order: ordered(schema.value(row, "order")) }))
      .sort((left, right) => left.order - right.order || left.name.localeCompare(right.name));
  }

  public async questions(includeReview = false): Promise<{ questions: Question[]; review: AnswerReview[] }> {
    const [schema, policies, editForm] = await Promise.all([this.schema("questions"), this.policies(),
      includeReview ? this.list("questions").select("DefaultEditFormUrl")() : Promise.resolve(undefined)]);
    const byId = new Map(policies.map(policy => [policy.id, policy]));
    const formUrl = approvedUrl(editForm?.DefaultEditFormUrl, this.webUrl, true);
    const rows = await this.rows("questions", schema, schema.fields.status.InternalName + " eq 'Approved'");
    const questions: Question[] = [];
    const review: AnswerReview[] = [];
    for (const row of rows) {
      const question = schema.text(row, "question");
      const answer = schema.text(row, "answer");
      const owner = schema.text(row, "owner");
      const reviewed = this.displayDate(schema.value(row, "reviewed"));
      if (!question || !answer || yes(schema.value(row, "demo")) || /\[DEMO\]/i.test(question + " " + answer)) continue;
      const related = schema.ids(row, "related");
      const snapshot = parseReviewSnapshot(schema.text(row, "reviewedVersions"));
      const links = related.map(id => byId.get(id)).filter((policy): policy is Policy => !!policy);
      const changed = !snapshot || Object.keys(snapshot).length !== related.length ||
        related.some(id => typeof snapshot[String(id)] !== "string" || !snapshot[String(id)]) ||
        links.some(policy => snapshot[String(policy.id)] !== policy.version || !policy.version);
      if (!owner || !reviewed || !related.length || changed || links.length !== related.length) {
        if (includeReview) {
          const url = formUrl ? new URL(formUrl) : undefined;
          url?.searchParams.set("ID", String(row.Id));
          review.push({ id: row.Id, question, owner, url: url?.href });
        }
        // A reader's document permissions can hide some relationships. Keep only
        // links whose versions this reader can verify against the approved answer.
        if (!owner || !reviewed || !links.length || changed) continue;
      }
      questions.push({ id: row.Id, question, answer, collectionIds: schema.ids(row, "collection"),
        topic: schema.text(row, "topic"), featured: yes(schema.value(row, "featured")), owner, reviewed, policies: links });
    }
    return { questions, review };
  }

  public async clauses(standard: string): Promise<Clause[]> {
    const schema = await this.schema("clauses");
    const rows = await this.rows("clauses", schema, schema.fields.standard.InternalName + " eq " + literal(standard));
    const byCode = new Map(rows.map(row => [schema.text(row, "code").trim(), row.Id]));
    const parentIsText = schema.fields.parent.TypeAsString === "Text";
    return rows
      .map(row => ({
        id: row.Id, code: schema.text(row, "code"), heading: schema.text(row, "heading"),
        parentId: parentIsText ? byCode.get(schema.text(row, "parent").trim()) : schema.ids(row, "parent")[0],
        level: ordered(schema.value(row, "level")), order: ordered(schema.value(row, "order")),
        coverage: schema.text(row, "coverage"), applicable: !schema.fields.applicable || yes(schema.value(row, "applicable")),
        taggable: !schema.fields.taggable || yes(schema.value(row, "taggable"))
      })).sort((left, right) => left.order - right.order || left.code.localeCompare(right.code, undefined, { numeric: true }));
  }
}

function parseReviewSnapshot(value: string): Record<string, unknown> | undefined {
  try {
    const data: unknown = JSON.parse(value);
    return data && typeof data === "object" && !Array.isArray(data) ? data as Record<string, unknown> : undefined;
  } catch {
    return undefined;
  }
}

export async function loadHubConfig(sp: SPFI, webUrl: string, path: string): Promise<HubConfig> {
  const href = approvedUrl(path || "ExtensionCSS/policy-hub.json", webUrl, true);
  if (!href) throw new Error("Use a Policy Hub configuration file in the current SharePoint site.");
  const content = await sp.web.getFileByServerRelativePath(decodeURIComponent(new URL(href).pathname)).getText();
  const config: unknown = JSON.parse(content);
  if (!config || typeof config !== "object" || Array.isArray(config)) throw new Error("The Policy Hub configuration must be a JSON object.");
  return config as HubConfig;
}
