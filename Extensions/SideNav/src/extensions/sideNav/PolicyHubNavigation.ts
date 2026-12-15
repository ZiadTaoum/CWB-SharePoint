import { ISPEventObserver } from "@microsoft/sp-core-library";
import { ApplicationCustomizerContext, PlaceholderContent, PlaceholderName } from "@microsoft/sp-application-base";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import styles from "./PolicyHubNavigation.module.scss";

export interface PolicyHubSettings {
  policyHub?: boolean;
  policyTemplatePath?: string;
  policyLibrary?: string;
  policyCollectionField?: string;
  policyStatusField?: string;
  allPoliciesUrl?: string;
  policyConfigPath?: string;
}

interface NavigationConfig {
  lists?: { policies?: string; collections?: string };
  fields?: {
    policies?: { collection?: string };
    collections?: { name?: string; status?: string; order?: string };
  };
  pages?: Record<string, string>;
}

interface CollectionEntry {
  id: number;
  name: string;
  live: boolean;
  order: number;
}

export default class PolicyHubNavigation {
  private placeholder?: PlaceholderContent;
  private fontStylesheet?: HTMLLinkElement;
  private revision = 0;
  private stopped = false;
  private commandBar?: Element;
  private pageCanvas?: Element;
  private commandBarResize?: ResizeObserver;
  private template?: Promise<DocumentFragment>;
  private readonly webUrl: string;
  private config?: Promise<NavigationConfig>;
  private columnNames?: Promise<{ name: string; status: string; order?: string }>;

  public constructor(private context: ApplicationCustomizerContext, private settings: PolicyHubSettings, private observer: ISPEventObserver) {
    this.webUrl = context.pageContext.web.absoluteUrl.replace(/\/$/, "");
  }

  public prepareLayout(): void {
    // The Policies site's template has been verified. Hide its app bar before the async probe.
    const sitePath = new URL(this.webUrl).pathname.toLowerCase();
    if (!this.isSystemPage() && (this.settings.policyHub === true || sitePath === "/sites/policies")) {
      document.documentElement.classList.add("cwb-policy-hub-hide-app-bar");
    }
  }

  public restoreAppBar(): void {
    document.documentElement.classList.remove("cwb-policy-hub-hide-app-bar");
  }

  public async detectTemplate(): Promise<boolean> {
    try {
      const template = await this.loadTemplate();
      if (!template.querySelector('[data-policy-slot="collections"]') ||
          !template.querySelector('[data-policy-slot="current-collection"]')) return false;
      this.template = Promise.resolve(template);
      return true;
    } catch {
      return false;
    }
  }

  public start(): void {
    this.context.placeholderProvider.changedEvent.add(this.observer, this.refresh);
    this.context.application.navigatedEvent.add(this.observer, this.refresh);
    window.addEventListener("popstate", this.refresh);
    window.addEventListener("policy-hub:navigate", this.refresh);
    window.addEventListener("resize", this.positionRail);
    window.addEventListener("scroll", this.positionRail, true);
    this.refresh();
  }

  public dispose(): void {
    this.stopped = true;
    this.context.placeholderProvider.changedEvent.remove(this.observer, this.refresh);
    this.context.application.navigatedEvent.remove(this.observer, this.refresh);
    window.removeEventListener("popstate", this.refresh);
    window.removeEventListener("policy-hub:navigate", this.refresh);
    window.removeEventListener("resize", this.positionRail);
    window.removeEventListener("scroll", this.positionRail, true);
    this.fontStylesheet?.remove();
    this.restoreAppBar();
    this.placeholder?.dispose();
    this.clearRail();
  }

  private clearRail(): void {
    this.commandBarResize?.disconnect();
    this.commandBar = undefined;
    this.pageCanvas = undefined;
    this.placeholder = undefined;
    document.documentElement.classList.remove("cwb-policy-hub-shell", "cwb-policy-hub-home-shell", "cwb-policy-hub-rail-exhausted");
    document.documentElement.style.removeProperty("--cwb-policy-rail-top");
    document.documentElement.style.removeProperty("--cwb-policy-rail-height");
  }

  private readonly positionRail = (): void => {
    if (!this.placeholder) return;
    const canvas = document.querySelector("#spPageCanvasContent") || undefined;
    const header = document.querySelector("#spSiteHeader");
    const homeCanvas = document.documentElement.classList.contains("cwb-policy-hub-home-shell") ? canvas || undefined : undefined;
    const anchor = homeCanvas?.querySelector(".cwb-hub-home-banner") || canvas || this.placeholder.domElement;
    const commandBar = document.querySelector("#spCommandBar") || document.querySelector(".commandBarWrapper") || undefined;
    if (commandBar !== this.commandBar || canvas !== this.pageCanvas) {
      this.commandBarResize?.disconnect();
      this.commandBar = commandBar;
      this.pageCanvas = canvas;
      if ((commandBar || canvas) && typeof ResizeObserver !== "undefined") {
        this.commandBarResize = this.commandBarResize || new ResizeObserver(this.positionRail);
        if (commandBar) this.commandBarResize.observe(commandBar);
        if (canvas) this.commandBarResize.observe(canvas);
      }
    }

    const commandBounds = commandBar?.getBoundingClientRect();
    const commandBottom = commandBounds?.height && commandBounds.bottom > 0 ? commandBounds.bottom + 8 : 0;
    const top = Math.max(12, anchor.getBoundingClientRect().top, header?.getBoundingClientRect().bottom || 0, commandBottom);
    const footerBounds = document.querySelector('[id^="vpc_Page.SiteFooter"]')?.getBoundingClientRect();
    const availableBottom = Math.min(window.innerHeight, canvas?.getBoundingClientRect().bottom ?? window.innerHeight,
      footerBounds?.height ? footerBounds.top : window.innerHeight);
    const height = Math.max(0, availableBottom - top - 12);
    document.documentElement.style.setProperty("--cwb-policy-rail-top", top + "px");
    document.documentElement.style.setProperty("--cwb-policy-rail-height", height + "px");
    document.documentElement.classList.toggle("cwb-policy-hub-rail-exhausted", height < 40);
  };

  private readonly refresh = (): void => {
    if (this.stopped) return;
    const revision = ++this.revision;
    if (this.isSystemPage()) {
      const placeholder = this.placeholder;
      this.clearRail();
      this.restoreAppBar();
      placeholder?.dispose();
      return;
    }
    const fontUrl = "https://fonts.googleapis.com/css2?family=Montserrat:ital,wght@0,400;0,600;0,700;1,400;1,600&display=swap";
    if (!document.querySelector('link[href="' + fontUrl + '"]')) {
      this.fontStylesheet = document.createElement("link");
      this.fontStylesheet.rel = "stylesheet";
      this.fontStylesheet.href = fontUrl;
      document.head.appendChild(this.fontStylesheet);
    }
    document.documentElement.classList.add("cwb-policy-hub-hide-app-bar");
    this.placeholder = this.placeholder || this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top, { onDispose: () => this.clearRail() });
    if (!this.placeholder) return;
    this.render(revision).catch(error => console.error("Could not load the Policy Hub navigation.", error));
  };

  private isSystemPage(): boolean {
    const path = window.location.pathname.toLowerCase();
    // Match HeaderFooter's system-page exclusions, including named Site Contents routes.
    return path.includes("/_layouts/") || path.includes("/lists/") || path.includes("/forms/") ||
      /\/(?:viewlsts\.aspx|sitecontents(?:\.aspx)?|newform\.aspx|editform\.aspx|dispform\.aspx|settings\.aspx|permissions\.aspx)(?:\/|$)/.test(path);
  }

  private resolveSiteUrl(path: string): URL {
    const url = new URL(path, this.webUrl + "/");
    const web = new URL(this.webUrl);
    if (url.origin !== web.origin || !url.pathname.toLowerCase().startsWith(web.pathname.toLowerCase().replace(/\/$/, "") + "/")) {
      throw new Error("Policy Hub asset and listing URLs must belong to the current site.");
    }
    return url;
  }

  private async get(url: string): Promise<SPHttpClientResponse> {
    const response = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) throw new Error("SharePoint returned HTTP " + response.status);
    return response;
  }

  private async loadTemplate(): Promise<DocumentFragment> {
    const source = this.resolveSiteUrl(this.settings.policyTemplatePath || "ExtensionCSS/policy-hub-sidenav.html");
    const response = await this.get(source.href);
    const parsed = new DOMParser().parseFromString(await response.text(), "text/html");
    const fragment = document.createDocumentFragment();
    const allowedTags = new Set(["NAV", "DIV", "P", "H2", "H3", "A", "SPAN", "UL", "OL", "LI", "DETAILS", "SUMMARY", "STRONG"]);
    const copy = (node: Node, parent: Node): void => {
      if (node.nodeType === Node.TEXT_NODE) {
        parent.appendChild(document.createTextNode(node.textContent || ""));
        return;
      }
      if (!(node instanceof Element) || !allowedTags.has(node.tagName)) return;
      const element = document.createElement(node.tagName.toLowerCase());
      for (const name of ["class", "aria-label", "data-policy-slot", "data-policy-page"]) {
        const value = node.getAttribute(name);
        if (value !== null) element.setAttribute(name, value);
      }
      const href = node.tagName === "A" ? node.getAttribute("href") : null;
      if (href) {
        try {
          const url = new URL(href, this.webUrl + "/");
          if (url.protocol === "https:" || url.protocol === "http:") {
            element.setAttribute("href", url.href);
            element.setAttribute("data-interception", "off");
          }
        } catch {
          // Leave invalid destinations as text.
        }
      }
      parent.appendChild(element);
      Array.from(node.childNodes).forEach(child => copy(child, element));
    };
    Array.from(parsed.body.childNodes).forEach(node => copy(node, fragment));
    return fragment;
  }

  private loadConfig(): Promise<NavigationConfig> {
    if (!this.config) {
      this.config = this.get(this.resolveSiteUrl(this.settings.policyConfigPath || "ExtensionCSS/policy-hub.json").href)
        .then(async response => {
          const config: unknown = await response.json();
          if (!config || typeof config !== "object" || Array.isArray(config)) throw new Error("Invalid Policy Hub configuration.");
          return config as NavigationConfig;
        }).catch(error => { this.config = undefined; throw error; });
    }
    return this.config;
  }

  private listUrl(title: string): string {
    return this.webUrl + "/_api/web/lists/getByTitle('" + encodeURIComponent(title.replace(/'/g, "''")).replace(/'/g, "%27") + "')";
  }

  private async fields(list: string, filter: string): Promise<Array<{ Title: string; InternalName: string; TypeAsString: string }>> {
    const url = new URL(list + "/fields");
    url.searchParams.set("$select", "Title,InternalName,TypeAsString");
    url.searchParams.set("$filter", filter);
    const response = await this.get(url.href);
    return (await response.json()).value;
  }

  private fieldName(field: string): string {
    if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(field)) throw new Error("Invalid SharePoint column internal name.");
    return field;
  }

  private collectionColumns(config: NavigationConfig, list: string): Promise<{ name: string; status: string; order?: string }> {
    if (!this.columnNames) this.columnNames = (async () => {
      const options = config.fields?.collections;
      const fields = (!options?.name || !options.status || !options.order) ? await this.fields(list,
        "Title eq 'Collection Name' or InternalName eq 'Title' or Title eq 'Status' or InternalName eq 'Status' or Title eq 'Display Order'") : [];
      const name = options?.name || fields.find(field => field.Title === "Collection Name")?.InternalName || "Title";
      const status = options?.status || fields.find(field => field.Title === "Status" || field.InternalName === "Status")?.InternalName || "";
      const order = options?.order || fields.find(field => field.Title === "Display Order")?.InternalName;
      return { name: this.fieldName(name), status: this.fieldName(status), order: order ? this.fieldName(order) : undefined };
    })().catch(error => { this.columnNames = undefined; throw error; });
    return this.columnNames;
  }

  private async collectEntries(config: NavigationConfig): Promise<CollectionEntry[]> {
    const list = this.listUrl(config.lists?.collections || "Collections");
    const { name, status, order } = await this.collectionColumns(config, list);
    const first = new URL(list + "/items");
    first.searchParams.set("$select", ["Id", name, status, order].filter(Boolean).join(","));
    first.searchParams.set("$top", "200");
    const entries: CollectionEntry[] = [];
    let page: string | undefined = first.href;
    while (page) {
      const response = await this.get(page);
      const data = await response.json() as { value: Array<Record<string, unknown>>; "@odata.nextLink"?: string; "odata.nextLink"?: string };
      for (const item of data.value) {
        const id = this.parseId(item.Id);
        const value = item[name];
        const label = typeof value === "string" ? value.trim() : "";
        const rawOrder = order ? item[order] : undefined;
        if (id && label) {
          const displayOrder = typeof rawOrder === "number" && Number.isFinite(rawOrder) ? rawOrder : id;
          entries.push({ id, name: label, live: /^live$/i.test(String(item[status] || "").trim()), order: displayOrder });
        }
      }
      const next = data["@odata.nextLink"] || data["odata.nextLink"];
      page = next ? this.resolveSiteUrl(next).href : undefined;
    }
    return entries.sort((left, right) => left.name.localeCompare(right.name));
  }

  private parseId(value: unknown): number | undefined {
    return /^[1-9]\d*$/.test(String(value)) && Number(value) <= 2147483647 ? Number(value) : undefined;
  }

  private async currentCollection(config: NavigationConfig, entries: CollectionEntry[]): Promise<number | undefined> {
    const url = new URL(window.location.href);
    const path = url.pathname.toLowerCase();
    const isDirectory = path === this.resolveSiteUrl(config.pages?.directory || this.settings.allPoliciesUrl || "SitePages/AllPolicies.aspx").pathname.toLowerCase();
    const isCollection = path === this.resolveSiteUrl(config.pages?.collection || "SitePages/Collection.aspx").pathname.toLowerCase();
    const isAlignment = path === this.resolveSiteUrl(config.pages?.alignment || "SitePages/ISOAlignment.aspx").pathname.toLowerCase();
    const isReader = path === this.resolveSiteUrl(config.pages?.reader || "SitePages/Policy.aspx").pathname.toLowerCase();
    if (isCollection || isAlignment || isDirectory) {
      const explicit = this.parseId(url.searchParams.get("collectionId"));
      if (explicit) return explicit;
    }
    if (!isReader && !isDirectory) return undefined;
    const legacy: number[] = [];
    url.searchParams.forEach((value, key) => {
      const id = this.parseId(value);
      if (/^document-[a-f0-9-]+$/i.test(key) && id) legacy.push(id);
    });
    const itemId = isReader ? this.parseId(url.searchParams.get("itemId")) || (legacy.length === 1 ? legacy[0] : undefined)
      : legacy.length === 1 ? legacy[0] : undefined;
    if (!itemId) return entries.find(entry => entry.name.toLowerCase() === url.searchParams.get("collection")?.toLowerCase())?.id;
    const list = this.listUrl(config.lists?.policies || this.settings.policyLibrary || "Policies");
    const itemUrl = new URL(list + "/items(" + itemId + ")");
    try {
      const fields = await this.fields(list, "Title eq 'Collection' or Title eq 'Policy Collection' or InternalName eq 'PolicyCollection'");
      const field = config.fields?.policies?.collection || this.settings.policyCollectionField ||
        fields.find(candidate => candidate.TypeAsString === "Lookup")?.InternalName;
      if (!field) return undefined;
      const idField = this.fieldName(field) + "Id";
      itemUrl.searchParams.set("$select", idField);
      const response = await this.get(itemUrl.href);
      return this.parseId((await response.json())[idField]);
    } catch {
      return undefined;
    }
  }

  private collectionAnchor(entry: CollectionEntry, config: NavigationConfig): HTMLAnchorElement {
    const link = document.createElement("a");
    const url = this.resolveSiteUrl(config.pages?.collection || "SitePages/Collection.aspx");
    url.searchParams.set("collectionId", String(entry.id));
    link.href = url.href;
    link.setAttribute("data-interception", "off");
    link.textContent = entry.name;
    return link;
  }

  private async render(revision: number): Promise<void> {
    if (!this.template) this.template = this.loadTemplate().catch(error => { this.template = undefined; throw error; });
    const [template, config] = await Promise.all([
      this.template,
      this.loadConfig().catch(error => { console.error("Could not load Policy Hub configuration.", error); return undefined; })
    ]);
    if (!this.placeholder || this.stopped || revision !== this.revision) return;
    const entries = config ? await this.collectEntries(config).catch(error => {
      console.error("Could not read policy collections.", error);
      return undefined;
    }) : undefined;
    const active = config && entries ? await this.currentCollection(config, entries).catch(() => undefined) : undefined;
    if (!this.placeholder || this.stopped || revision !== this.revision || this.isSystemPage()) return;
    const isHome = window.location.pathname.toLowerCase() ===
      this.resolveSiteUrl(config?.pages?.home || "SitePages/Home.aspx").pathname.toLowerCase();
    const isDirectory = window.location.pathname.toLowerCase() ===
      this.resolveSiteUrl(config?.pages?.directory || this.settings.allPoliciesUrl || "SitePages/AllPolicies.aspx").pathname.toLowerCase();
    const isCollection = window.location.pathname.toLowerCase() ===
      this.resolveSiteUrl(config?.pages?.collection || "SitePages/Collection.aspx").pathname.toLowerCase();
    const isAbout = window.location.pathname.toLowerCase() ===
      this.resolveSiteUrl(config?.pages?.definitions || "SitePages/About.aspx").pathname.toLowerCase();
    const usesWideRail = isHome || isDirectory || isCollection || isAbout;
    const menu = template.cloneNode(true) as DocumentFragment;
    for (const link of Array.from(menu.querySelectorAll<HTMLAnchorElement>("a[data-policy-page]"))) {
      const key = link.getAttribute("data-policy-page") || "";
      const path = config?.pages?.[key];
      if (path) link.href = this.resolveSiteUrl(path).href;
      if (link.href && new URL(link.href).pathname.toLowerCase() === window.location.pathname.toLowerCase()) link.setAttribute("aria-current", "page");
    }
    const current = menu.querySelector('[data-policy-slot="current-collection"]');
    const activeEntry = entries?.find(entry => entry.id === active && entry.live);
    if (current && activeEntry && config) current.appendChild(this.collectionAnchor(activeEntry, config));
    else current?.remove();
    const collections = menu.querySelector('[data-policy-slot="collections"]');
    if (collections) {
      const list = document.createElement("ul");
      const ordered = isHome && entries ? [...entries].sort((left, right) =>
        Number(right.live) - Number(left.live) || left.order - right.order || left.id - right.id) : entries || [];
      for (const entry of ordered) {
        const item = document.createElement("li");
        if (entry.live && config) {
          const link = this.collectionAnchor(entry, config);
          if (entry.id === active) link.setAttribute("aria-current", "true");
          item.appendChild(link);
        } else {
          const label = document.createElement("span");
          label.setAttribute("aria-disabled", "true");
          label.textContent = isHome ? entry.name : entry.name + " (Coming soon)";
          if (isHome) label.title = "Coming soon";
          item.appendChild(label);
        }
        list.appendChild(item);
      }
      if (list.children.length) {
        collections.appendChild(list);
        if (active || usesWideRail) collections.closest("details")?.setAttribute("open", "");
      } else {
        collections.textContent = entries ? "No collections available." : "Collections could not load.";
      }
    }
    const rail = document.createElement("aside");
    rail.className = styles.rail;
    rail.appendChild(menu);
    const toggle = document.createElement("button");
    toggle.type = "button";
    toggle.textContent = "Policy navigation";
    toggle.className = styles.toggle;
    toggle.setAttribute("aria-expanded", "false");
    toggle.addEventListener("click", () => {
      toggle.setAttribute("aria-expanded", String(rail.classList.toggle(styles.expanded)));
    });
    this.placeholder.domElement.textContent = "";
    this.placeholder.domElement.append(toggle, rail);
    document.documentElement.classList.add("cwb-policy-hub-shell");
    document.documentElement.classList.toggle("cwb-policy-hub-home-shell", usesWideRail);
    this.positionRail();
  }
}
