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
}

interface PolicyItem {
  FileLeafRef?: string;
  [field: string]: unknown;
}

export default class PolicyHubNavigation {
  private placeholder?: PlaceholderContent;
  private fontStylesheet?: HTMLLinkElement;
  private revision = 0;
  private stopped = false;
  private commandBar?: Element;
  private commandBarResize?: ResizeObserver;
  private template?: Promise<DocumentFragment>;
  private readonly webUrl: string;
  private readonly allPoliciesUrl: string;
  private readonly itemsUrl: string;
  private readonly fieldsUrl: string;
  private detectedCollectionField?: Promise<string>;
  private readonly collectionField: string;
  private readonly statusField: string;

  public constructor(private context: ApplicationCustomizerContext, private settings: PolicyHubSettings, private observer: ISPEventObserver) {
    this.webUrl = context.pageContext.web.absoluteUrl.replace(/\/$/, "");
    this.allPoliciesUrl = this.resolveSiteUrl(settings.allPoliciesUrl || "SitePages/AllPolicies.aspx").href;
    const library = (settings.policyLibrary || "Policies").replace(/'/g, "''");
    this.itemsUrl = this.webUrl + "/_api/web/lists/getByTitle('" + encodeURIComponent(library).replace(/'/g, "%27") + "')/items";
    this.fieldsUrl = this.itemsUrl.replace(/\/items$/, "/fields");
    this.collectionField = settings.policyCollectionField?.trim() || "";
    this.statusField = settings.policyStatusField || "Status";
    for (const field of [this.collectionField, this.statusField]) {
      if (field && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(field)) throw new Error("Invalid policy column internal name.");
    }
  }

  public prepareLayout(): void {
    // The Policies site's template has been verified. Hide its app bar before the async probe.
    const sitePath = new URL(this.webUrl).pathname.toLowerCase();
    if (this.settings.policyHub === true || sitePath === "/sites/policies") {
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
    const fontUrl = "https://fonts.googleapis.com/css2?family=Montserrat:ital,wght@0,400;0,600;0,700;1,400;1,600&display=swap";
    if (!document.querySelector('link[href="' + fontUrl + '"]')) {
      this.fontStylesheet = document.createElement("link");
      this.fontStylesheet.rel = "stylesheet";
      this.fontStylesheet.href = fontUrl;
      document.head.appendChild(this.fontStylesheet);
    }
    document.documentElement.classList.add("cwb-policy-hub-hide-app-bar");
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
    this.placeholder = undefined;
    document.documentElement.classList.remove("cwb-policy-hub-shell");
    document.documentElement.style.removeProperty("--cwb-policy-rail-top");
  }

  private readonly positionRail = (): void => {
    if (!this.placeholder) return;
    const canvas = document.querySelector("#spPageCanvasContent");
    const header = document.querySelector("#spSiteHeader");
    const anchor = canvas || this.placeholder.domElement;
    const commandBar = document.querySelector("#spCommandBar") || document.querySelector(".commandBarWrapper");
    if (commandBar !== this.commandBar) {
      this.commandBarResize?.disconnect();
      this.commandBar = commandBar || undefined;
      if (commandBar && typeof ResizeObserver !== "undefined") {
        this.commandBarResize = this.commandBarResize || new ResizeObserver(this.positionRail);
        this.commandBarResize.observe(commandBar);
      }
    }

    const commandBounds = commandBar?.getBoundingClientRect();
    const commandBottom = commandBounds?.height && commandBounds.bottom > 0 ? commandBounds.bottom + 8 : 0;
    const top = Math.max(12, anchor.getBoundingClientRect().top, header?.getBoundingClientRect().bottom || 0, commandBottom);
    document.documentElement.style.setProperty("--cwb-policy-rail-top", top + "px");
  };

  private readonly refresh = (): void => {
    if (this.stopped) return;
    this.placeholder = this.placeholder || this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top, { onDispose: () => this.clearRail() });
    if (!this.placeholder) return;
    const revision = ++this.revision;
    this.render(revision).catch(error => console.error("Could not load the Policy Hub navigation.", error));
  };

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
      for (const name of ["class", "aria-label", "data-policy-slot"]) {
        const value = node.getAttribute(name);
        if (value !== null) element.setAttribute(name, value);
      }
      const href = node.tagName === "A" ? node.getAttribute("href") : null;
      if (href) {
        try {
          const url = new URL(href, this.webUrl + "/");
          if (url.protocol === "https:" || url.protocol === "http:") element.setAttribute("href", url.href);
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

  private async discoverCollectionField(): Promise<string> {
    const url = new URL(this.fieldsUrl);
    url.searchParams.set("$select", "Title,InternalName");
    url.searchParams.set("$filter", "Title eq 'Policy Collection' or InternalName eq 'PolicyCollection' or InternalName eq 'Policy_x0020_Collection'");
    const response = await this.get(url.href);
    const fields = (await response.json() as { value: Array<{ Title: string; InternalName: string }> }).value;
    const field = fields.find(candidate => candidate.Title === "Policy Collection") || fields[0];
    if (!field || !/^[A-Za-z_][A-Za-z0-9_]*$/.test(field.InternalName)) {
      throw new Error("Policy Collection column was not found in the configured library.");
    }
    return field.InternalName;
  }

  private getCollectionField(): Promise<string> {
    if (this.collectionField) return Promise.resolve(this.collectionField);
    if (!this.detectedCollectionField) {
      this.detectedCollectionField = this.discoverCollectionField().catch(error => {
        this.detectedCollectionField = undefined;
        throw error;
      });
    }
    return this.detectedCollectionField;
  }

  private collectionOf(item: PolicyItem, collectionField: string): string {
    const status = item[this.statusField];
    const name = item[collectionField];
    return (status === "Approved" || status === "Published") &&
      /\.(docx|pdf|pptx)$/i.test(item.FileLeafRef || "") && typeof name === "string" ? name.trim() : "";
  }

  private async collectNames(): Promise<string[]> {
    const collectionField = await this.getCollectionField();
    const first = new URL(this.itemsUrl);
    first.searchParams.set("$select", ["FileLeafRef", collectionField, this.statusField].join(","));
    first.searchParams.set("$filter", "FSObjType eq 0 and (" + this.statusField + " eq 'Approved' or " + this.statusField + " eq 'Published')");
    first.searchParams.set("$top", "200");
    const names = new Set<string>();
    let page: string | undefined = first.href;
    while (page) {
      const response = await this.get(page);
      const data = await response.json() as { value: PolicyItem[]; "@odata.nextLink"?: string; "odata.nextLink"?: string };
      for (const item of data.value) {
        const name = this.collectionOf(item, collectionField);
        if (name) names.add(name);
      }
      const next = data["@odata.nextLink"] || data["odata.nextLink"];
      page = next ? this.resolveSiteUrl(next).href : undefined;
    }
    return Array.from(names).sort((left, right) => left.localeCompare(right));
  }

  private async currentCollection(): Promise<string> {
    const url = new URL(window.location.href);
    if (url.pathname.toLowerCase() !== new URL(this.allPoliciesUrl).pathname.toLowerCase()) return "";
    const ids: string[] = [];
    url.searchParams.forEach((value, key) => {
      if (/^document-[a-f0-9-]+$/i.test(key) && /^[1-9]\d*$/.test(value) && Number(value) <= 2147483647) ids.push(value);
    });
    if (ids.length !== 1) return url.searchParams.get("collection") || "";
    const itemUrl = new URL(this.itemsUrl + "(" + ids[0] + ")");
    try {
      const collectionField = await this.getCollectionField();
      itemUrl.searchParams.set("$select", ["FileLeafRef", collectionField, this.statusField].join(","));
      const response = await this.get(itemUrl.href);
      return this.collectionOf(await response.json() as PolicyItem, collectionField);
    } catch {
      return "";
    }
  }

  private collectionAnchor(name: string): HTMLAnchorElement {
    const link = document.createElement("a");
    const url = new URL(this.allPoliciesUrl);
    url.searchParams.set("collection", name);
    link.href = url.href;
    link.textContent = name;
    return link;
  }

  private async render(revision: number): Promise<void> {
    if (!this.template) this.template = this.loadTemplate().catch(error => { this.template = undefined; throw error; });
    const [template, names, active] = await Promise.all([
      this.template,
      this.collectNames().catch(error => { console.error("Could not read policy collections.", error); return undefined; }),
      this.currentCollection()
    ]);
    if (!this.placeholder || this.stopped || revision !== this.revision) return;
    const menu = template.cloneNode(true) as DocumentFragment;
    const current = menu.querySelector('[data-policy-slot="current-collection"]');
    if (current && active) current.appendChild(this.collectionAnchor(active));
    else current?.remove();
    const collections = menu.querySelector('[data-policy-slot="collections"]');
    if (collections) {
      const list = document.createElement("ul");
      for (const name of names || []) {
        const item = document.createElement("li");
        const link = this.collectionAnchor(name);
        if (name === active) link.setAttribute("aria-current", "true");
        item.appendChild(link);
        list.appendChild(item);
      }
      if (list.children.length) {
        collections.appendChild(list);
        if (active) collections.closest("details")?.setAttribute("open", "");
      } else {
        collections.textContent = names ? "No collections available." : "Collections could not load.";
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
    this.positionRail();
  }
}
