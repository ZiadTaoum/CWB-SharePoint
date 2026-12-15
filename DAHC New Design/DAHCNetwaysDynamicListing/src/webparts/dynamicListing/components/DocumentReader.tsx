import * as React from "react";
import { SPFI } from "@pnp/sp";
import DOMPurify from "dompurify";
import styles from "./DocumentReader.module.scss";
import { Collection, Policy, PolicyHubData } from "./PolicyHubData";

interface ReaderProps {
  sp: SPFI;
  webUrl: string;
  library: string;
  statusField: string;
  renditionField: string;
  queryParameter: string;
  collectionsHome: boolean;
  collectionField: string;
  homeUrl: string;
  allPoliciesUrl: string;
}

interface LibraryItem {
  Id: number;
  Title?: string;
  FileLeafRef: string;
  FileRef: string;
  [field: string]: unknown;
}

function readCollection(): string {
  return new URL(window.location.href).searchParams.get("collection")?.trim() || "";
}

function getCollectionName(item: LibraryItem, field: string): string {
  const value = item[field];
  return typeof value === "string" ? value.trim() : "";
}

interface Section {
  label: string;
  target: number;
}

type Preview =
  | { kind: "word"; html: string; purpose: string; sections: Section[] }
  | { kind: "pdf"; data: ArrayBuffer; slides: boolean }
  | { kind: "unavailable" };

function readItemId(parameter: string): number | undefined {
  const value = new URL(window.location.href).searchParams.get(parameter);
  return value && /^[1-9]\d*$/.test(value) && Number(value) <= 2147483647 ? Number(value) : undefined;
}

function eligible(item: LibraryItem, field: string): boolean {
  return item[field] === "Approved" || item[field] === "Published";
}

function supported(item: LibraryItem): boolean {
  return /\.(docx|pdf|pptx)$/i.test(item.FileLeafRef || "");
}

function filePath(value: unknown, webUrl: string): string | undefined {
  if (typeof value !== "string" || !value) return undefined;
  const web = new URL(webUrl);
  const file = new URL(value, web.origin);
  const basePath = web.pathname.replace(/\/$/, "") + "/";
  if (file.origin !== web.origin || !file.pathname.toLowerCase().startsWith(basePath.toLowerCase())) return undefined;
  return decodeURIComponent(file.pathname);
}

const policyFields = [
  ["Version", "PolicyVersion", "Version", "OData__UIVersionString"],
  ["Effective date", "EffectiveDate", "Effective_x0020_Date"],
  ["Next review", "NextReview", "NextReviewDate", "Next_x0020_Review"],
  ["Policy owner", "PolicyOwner", "Policy_x0020_Owner"],
  ["Executive sponsor", "ExecutiveSponsor", "Executive_x0020_Sponsor"],
  ["Approving body", "ApprovingBody", "Approving_x0020_Body"],
  ["Approval reference", "ApprovalReference", "Approval_x0020_Reference"],
  ["Applies to", "AppliesTo", "Applies_x0020_to"],
  ["Audience", "Audience"],
  ["Classification", "Classification"],
  ["ISO 37301 clauses", "ISOClauses"],
  ["Document type", "DocumentType", "Document_x0020_Type"],
  ["AI grounding", "AIGrounding"]
];

const policyLinks = [
  ["Acknowledge this policy", "AcknowledgementUrl", "#A30000"],
  ["My related training", "TrainingUrl", "#FF8F00"],
  ["Source record (iManage)", "SourceRecordUrl", "#002E72"],
  ["Ask Jarvis about this policy", "PolicyAssistantUrl", "#009BB9"],
  ["Compliance FAQs", "FaqUrl", "#29A3FF"],
  ["Raise a concern (Speak-Up)", "SpeakUpUrl", "#FF0000"],
  ["Request a change", "RequestChangeUrl", "#787878"]
];

function textField(item: LibraryItem, names: string[]): string {
  for (const name of names) {
    const value = item[name];
    if (typeof value === "number") return String(value);
    if (typeof value === "string" && value.trim()) {
      return /^\d{4}-\d{2}-\d{2}T/.test(value)
        ? new Date(value).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" })
        : value.trim();
    }
  }
  return "";
}

function linkField(value: unknown): string | undefined {
  const href = typeof value === "object" && value ? (value as { Url?: string }).Url : value;
  if (typeof href !== "string" || !href.trim()) return undefined;
  try {
    const url = new URL(href, window.location.href);
    return url.protocol === "https:" || url.protocol === "http:" ? url.href : undefined;
  } catch {
    return undefined;
  }
}

function collectionLink(url: string, collection = ""): string {
  const target = new URL(url, window.location.href);
  if (collection) target.searchParams.set("collection", collection);
  else target.searchParams.delete("collection");
  return target.href;
}

function Breadcrumb({ homeUrl, allPoliciesUrl, collection }: Pick<ReaderProps, "homeUrl" | "allPoliciesUrl"> & { collection: string }): React.ReactElement {
  return <nav className={styles.crumb} aria-label="Breadcrumb">
    <a data-interception="off" href={homeUrl}>Policy Hub</a>{" › "}<a data-interception="off" href={collectionLink(allPoliciesUrl)}>All Policies</a>
    {collection && <>{" › "}<a data-interception="off" href={collectionLink(allPoliciesUrl, collection)}>{collection}</a></>}
  </nav>;
}

function headingName(heading: Element): string {
  return (heading.textContent || "").trim().replace(/^\d+(?:\.\d+)*[.)]?\s+/, "").replace(/:\s*$/, "").toLowerCase();
}

function removeWordContents(fragment: DocumentFragment): void {
  fragment.querySelectorAll(".policy-word-toc").forEach(node => node.remove());
  for (const heading of Array.from(fragment.querySelectorAll("h1,h2,h3,h4,h5,h6,p"))) {
    if (!["table of contents", "contents"].includes(headingName(heading))) continue;
    let next = heading.nextElementSibling;
    while (next && !/^H[1-6]$/.test(next.tagName) &&
        (["TABLE", "OL", "UL"].includes(next.tagName) || next.querySelector('a[href^="#"]') ||
          (next.tagName === "P" && /(?:\t+|\.{2,}\s*)\d+\s*$/.test(next.textContent || "")))) {
      const entry = next;
      next = entry.nextElementSibling;
      entry.remove();
    }
    heading.remove();
  }
}

function purposeLabelEnd(node: Element): Element | undefined {
  if (headingName(node) === "document purpose") return node;
  const lineBreak = node.querySelector("br");
  if (!lineBreak) return undefined;
  const firstLine = node.cloneNode(true) as Element;
  const firstBreak = firstLine.querySelector("br") as Element;
  for (let part: Node = firstBreak; part !== firstLine; part = part.parentNode as Node) {
    while (part.nextSibling) part.nextSibling.parentNode?.removeChild(part.nextSibling);
  }
  firstBreak.remove();
  return headingName(firstLine) === "document purpose" ? lineBreak : undefined;
}
function moveDocumentPurpose(fragment: DocumentFragment): string {
  const heading = Array.from(fragment.querySelectorAll("h1,h2,h3,h4,h5,h6,strong,b")).find(node => {
    if (!purposeLabelEnd(node)) return false;
    return node instanceof HTMLHeadingElement || node.parentElement?.tagName === "P";
  });
  if (!heading) return "";
  const block = heading instanceof HTMLHeadingElement ? heading : heading.parentElement as HTMLElement;
  const cell = block.closest("td,th");
  const headingLevel = heading instanceof HTMLHeadingElement ? Number(heading.tagName.slice(1)) : undefined;
  const anchor = document.createElement("div");

  const id = heading.getAttribute("id") ?? block.getAttribute("id");
  if (id) anchor.id = id;

  if (heading !== block) {
    // Word can produce one paragraph containing both the bold label and the purpose.
    const paragraph = block.cloneNode(true) as HTMLElement;
    const label = Array.from(paragraph.querySelectorAll("strong,b")).map(purposeLabelEnd).find(Boolean);
    if (label) {
      for (let part: Node = label; part !== paragraph; part = part.parentNode as Node) {
        while (part.previousSibling) part.previousSibling.parentNode?.removeChild(part.previousSibling);
      }
      label.remove();
      while (paragraph.firstChild &&
          (paragraph.firstChild.nodeName === "BR" || (paragraph.firstChild.nodeType === Node.TEXT_NODE && !paragraph.firstChild.textContent?.trim()))) {
        paragraph.firstChild.remove();
      }
      if (paragraph.textContent?.trim()) anchor.appendChild(paragraph);
    }
  }

  let next = block.nextSibling;
  while (next) {
    if (next instanceof HTMLHeadingElement && (headingLevel === undefined || Number(next.tagName.slice(1)) <= headingLevel)) break;
    if (next instanceof Element && ((headingLevel === undefined && next.tagName === "TABLE") || headingName(next) === "purpose")) break;
    if (!cell && headingLevel === undefined && next instanceof Element && (next.tagName !== "P" || anchor.childElementCount > 0)) break;
    const node = next;
    next = node.nextSibling;
    anchor.appendChild(node);
  }

  if (!anchor.textContent?.trim() && !anchor.querySelector("img")) return "";

  block.remove();
  const table = cell?.closest("table");
  if (table && !table.textContent?.trim() && !table.querySelector("img")) table.remove();
  const container = document.createElement("div");
  container.appendChild(anchor);
  return container.innerHTML;
}

function styleWordTables(fragment: DocumentFragment): void {
  for (const table of Array.from(fragment.querySelectorAll("table"))) {
    const header = table.rows[0]?.cells;
    if (!header) continue;
    const headings = Array.from(header, headingName);
    const labels = headings.join("|");
    if (labels === "approving body / role|name|decision|date|signature / record reference") {
      table.classList.add("cwb-policy-approval-table");
    }
    if (labels === "field|description") {
      table.classList.add("cwb-policy-field-table");
    }
    if (Array.from(header).every(cell => cell.colSpan === 1)) {
      const columnClasses = headings.map(label => {
        if (/\bdate\b/.test(label)) return "cwb-policy-date-cell";
        return label === "version" || label === "status" ? "cwb-policy-compact-cell" : "";
      });
      for (const row of Array.from(table.rows)) {
        if (row.cells.length === header.length && Array.from(row.cells).every(cell => cell.colSpan === 1 && cell.rowSpan === 1)) {
          columnClasses.forEach((className, index) => {
            if (className) row.cells[index].classList.add(className);
          });
        }
      }
    }
    const wrap = document.createElement("div");
    wrap.className = "cwb-policy-table-wrap";
    table.replaceWith(wrap);
    wrap.appendChild(table);
  }
}

function PolicyBanner({ item, statusField, collection, purpose, homeUrl, allPoliciesUrl }: Pick<ReaderProps, "homeUrl" | "allPoliciesUrl" | "statusField"> & { item: LibraryItem; collection: string; purpose?: string }): React.ReactElement {
  const summary = textField(item, ["PolicySummary", "Summary", "Description"]);
  const badges = [
    textField(item, ["DocumentCode", "PolicyCode", "Document_x0020_Code"]),
    textField(item, ["DocumentLevel", "PolicyLevel"]),
    textField(item, ["Standard", "ISOStandard"])
  ].filter(Boolean);
  const rows = policyFields.map(([label, ...fields]) => ({ label, value: textField(item, fields) })).filter(row => row.value);
  const links = policyLinks.map(([label, field, color]) => ({ label, href: linkField(item[field]), color })).filter(link => link.href);
  const source = linkField(item.FileRef);
  if (source && !links.some(link => link.href === source)) links.push({ label: "Open original in SharePoint", href: source, color: "#002E72" });

  return <>
    <header className={styles.hero}>
      <Breadcrumb homeUrl={homeUrl} allPoliciesUrl={allPoliciesUrl} collection={collection} />
      <h1>{item.Title}</h1>
      {purpose && <div className={styles.purpose} dangerouslySetInnerHTML={{ __html: purpose }} />}
      {badges.length > 0 && <div className={styles.badges}>{badges.map((badge, index) => <span key={index}>{badge}</span>)}</div>}
      {!purpose && summary && <p>{summary}</p>}
      <div className={styles.tag}>Thinking beyond</div>
    </header>
    <div className={styles.z1}>
      <section className={styles.card}>
        <h3>Policy details</h3>
        <div className={styles.grid}>
          <div className={styles.kv}><span className={styles.k}>Status</span><span className={styles.v}><span className={styles.pill + " " + styles.ok}>{String(item[statusField])}</span></span></div>
          {rows.map(row => <div key={row.label} className={styles.kv}><span className={styles.k}>{row.label}</span><span className={styles.v}>{row.value}</span></div>)}
        </div>
      </section>
      {links.length > 0 && <nav className={styles.qlw} aria-label="Quick links">
        <h3>Quick links</h3>
        {links.map(link => <a key={link.label} className={styles.ql} href={link.href} style={{ "--c": link.color } as React.CSSProperties}><span aria-hidden="true" className={styles.chev}>›</span>{link.label}</a>)}
      </nav>}
    </div>
  </>;
}

function arrangeWordSections(fragment: DocumentFragment): HTMLDivElement {
  const nodes = Array.from(fragment.childNodes);
  const topLevelHeadings = nodes.filter((node): node is HTMLHeadingElement => node instanceof HTMLHeadingElement);
  const levels = topLevelHeadings.map(heading => Number(heading.tagName.slice(1)));
  const firstLevel = Math.min(...levels);
  const hasSingleTitle = levels.length > 1 && levels[0] === firstLevel && levels.lastIndexOf(firstLevel) === 0;
  const level = Math.min(...(hasSingleTitle ? levels.slice(1) : levels));
  const container = document.createElement("div");
  let body: HTMLElement | undefined;
  for (const node of nodes) {
    if (node instanceof HTMLHeadingElement && (Number(node.tagName.slice(1)) === level ||
        headingName(node) === "document control" || /^annex\b/.test(headingName(node)))) {
      const collapsible = /^annex\b/.test(headingName(node));
      const section = document.createElement(collapsible ? "details" : "section");
      section.className = "cwb-policy-sec";
      const heading = document.createElement("h2");
      for (const attribute of Array.from(node.attributes)) heading.setAttribute(attribute.name, attribute.value);
      heading.append(...Array.from(node.childNodes));
      if (collapsible) {
        const summary = document.createElement("summary");
        summary.appendChild(heading);
        section.appendChild(summary);
        body = document.createElement("div");
        body.className = "cwb-policy-inner";
        section.appendChild(body);
      } else {
        section.appendChild(heading);
        body = section;
      }
      container.appendChild(section);
    } else {
      if (!body && node.nodeType === Node.TEXT_NODE && !node.textContent?.trim()) continue;
      if (!body) {
        body = document.createElement("section");
        body.className = "cwb-policy-sec";
        container.appendChild(body);
      }
      body.appendChild(node);
    }
  }
  return container;
}

async function convertWord(bytes: ArrayBuffer): Promise<Extract<Preview, { kind: "word" }>> {
  const mammoth = await import(/* webpackChunkName: "policy-word-preview" */ "mammoth/mammoth.browser");
  const styleMap = ["TOC Heading", ...Array.from({ length: 9 }, (_, index) => "TOC " + (index + 1))]
    .map(name => "p[style-name='" + name + "'] => p.policy-word-toc:fresh");
  // Some Hub files use duplicate Word heading styles such as "heading 10" and "heading 20".
  for (let level = 1; level <= 6; level++) {
    styleMap.push("p[style-name='heading " + level + "0'] => h" + level + ":fresh");
  }
  const result = await mammoth.convertToHtml({ arrayBuffer: bytes }, { styleMap });
  const fragment = DOMPurify.sanitize(result.value, { USE_PROFILES: { html: true }, ALLOW_DATA_ATTR: false, RETURN_DOM_FRAGMENT: true });
  if (!fragment) throw new Error("Could not sanitize document content.");
  removeWordContents(fragment);
  const purpose = moveDocumentPurpose(fragment);
  const documentControl = Array.from(fragment.children).find(node => node instanceof HTMLHeadingElement && headingName(node) === "document control");
  if (documentControl) {
    while (documentControl.previousSibling) documentControl.previousSibling.remove();
  }
  const headings = Array.from(fragment.querySelectorAll("h1,h2,h3,h4,h5,h6"))
    .filter(heading => headingName(heading) !== "document purpose");
  const sections = headings.map((heading, target) => {
    heading.setAttribute("data-document-section", String(target));
    heading.setAttribute("tabindex", "-1");
    return { label: heading.textContent?.trim() || "Section " + (target + 1), target };
  });
  styleWordTables(fragment);
  const container = arrangeWordSections(fragment);
  if (!purpose && !container.textContent?.trim() && !container.querySelector("img")) {
    throw new Error("The Word file has no readable preview content.");
  }
  return { kind: "word", html: container.innerHTML, purpose, sections };
}

function WordContent({ word, reader }: { word: Extract<Preview, { kind: "word" }>; reader: React.RefObject<HTMLDivElement> }): React.ReactElement {
  return <div className={styles.main}>
    {word.sections.length > 0 && <Navigation sections={word.sections} select={target => {
      const heading = reader.current?.querySelector<HTMLElement>(`[data-document-section="${target}"]`);
      const section = heading?.closest("details");
      if (section) section.open = true;
      heading?.focus({ preventScroll: true });
      heading?.scrollIntoView({ block: "start" });
    }} />}
    <article dangerouslySetInnerHTML={{ __html: word.html }} />
  </div>;
}

export function ControlledDocument({ sp, data, policy, collection, related }: {
  sp: SPFI; data: PolicyHubData; policy: Policy; collection?: Collection; related: Policy[];
}): React.ReactElement {
  const [preview, setPreview] = React.useState<Preview>();
  const [changed, setChanged] = React.useState(false);
  const reader = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    if (!policy.operative) return;
    let current = true;
    setPreview(undefined);
    setChanged(false);
    const file = filePath(policy.file, data.webUrl);
    const load = async (): Promise<Preview> => {
      if (!file || !policy.itemVersion) return { kind: "unavailable" };
      const isWord = /\.docx$/i.test(file);
      const slides = /\.pptx$/i.test(file);
      const rendition = filePath(policy.rendition, data.webUrl);
      const source = /\.pdf$/i.test(file) ? file : rendition && /\.pdf$/i.test(rendition) ? rendition : undefined;
      let result: Preview | undefined;
      if (isWord) {
        result = await sp.web.getFileByServerRelativePath(file).getBuffer().then(convertWord).catch(() => undefined);
      }
      if (!result && source) result = { kind: "pdf", data: await sp.web.getFileByServerRelativePath(source).getBuffer(), slides };
      if (!result) return { kind: "unavailable" };
      const latest = await data.getPolicy(policy.id).catch(() => undefined);
      if (!latest || latest.itemVersion !== policy.itemVersion || latest.file !== policy.file || latest.rendition !== policy.rendition) {
        if (current) setChanged(true);
        return { kind: "unavailable" };
      }
      return result;
    };
    load().then(result => { if (current) setPreview(result); }, () => { if (current) setPreview({ kind: "unavailable" }); });
    return () => { current = false; };
  }, [sp, data, policy]);

  if (changed) return <p role="alert">This document changed while loading. <a href={data.page("reader", { itemId: policy.id })}>Reload the policy</a></p>;
  const metadata: [string, string][] = [...policy.metadata];
  if (collection) metadata.push(["Collection", collection.name]);
  return <div ref={reader} className={styles.reader + " cwb-hub-reader"}>
    <header className={styles.hero + " cwb-hub-reader-banner"}>
      <nav className={styles.crumb} aria-label="Breadcrumb">
        <a href={data.page("home")}>Policy Hub</a>{" › "}
        {collection && <><a href={data.page("collection", { collectionId: collection.id })}>{collection.name}</a>{" › "}</>}
        <span aria-current="page">{policy.name}</span>
      </nav>
      <h1>{policy.name}</h1>
      {preview?.kind === "word" && preview.purpose
        ? <div className={styles.purpose} dangerouslySetInnerHTML={{ __html: preview.purpose }} />
        : policy.summary && <p>{new DOMParser().parseFromString(policy.summary, "text/html").body.textContent}</p>}
      <div className={styles.badges}>
        {[policy.code, policy.category, policy.version && "Version " + policy.version, policy.status]
          .filter(Boolean).map((value, index) => <span key={index}>{value}</span>)}
      </div>
      {!policy.operative && <p>Document under review. <a href={policy.file}>Inspect the version you have access to in SharePoint.</a></p>}
    </header>
    <div className={styles.z1}>
      <section className={styles.card + " cwb-hub-reader-details"}>
        <h2>Policy details</h2>
        <dl className={styles.grid}>{metadata.map(([label, value]) => <div key={label} className={styles.kv}>
          <dt className={styles.k}>{label}</dt><dd className={styles.v}>{value}</dd>
        </div>)}</dl>
      </section>
      {policy.operative && policy.actions.length > 0 && <nav className={styles.qlw + " cwb-hub-reader-links"} aria-label="Quick links">
        <h2>Quick links</h2>
        {policy.actions.map(([label, href]) => {
          const accentLabel = label === "Ask Jarvis" ? "Ask Jarvis about this policy" : label;
          const accent = policyLinks.find(([title]) => title === accentLabel)?.[2];
          const row = { className: styles.ql + " cwb-hub-quick-row", style: { "--c": accent } as React.CSSProperties };
          const content = <><span aria-hidden="true">›</span>{label}</>;
          return href
            ? <a key={label} {...row} href={href}>{content}</a>
            : <div key={label} {...row} role="link" aria-disabled="true">{content}</div>;
        })}
      </nav>}
    </div>
    {policy.operative && !preview && <p role="status">Loading document preview…</p>}
    {preview?.kind === "word" && <WordContent word={preview} reader={reader} />}
    {preview?.kind === "pdf" && <PdfPreview key={policy.itemVersion} data={preview.data} slides={preview.slides} />}
    {preview?.kind === "unavailable" && <p>Open the approved <a href={policy.file}>original in SharePoint</a> to read this document.</p>}
    {related.length > 0 && <section><h2>Related documents</h2><ul>{related.map(item =>
      <li key={item.id}><a data-interception="off" href={data.page("reader", { itemId: item.id })}>{item.code} {item.name}</a></li>)}</ul></section>}
    <footer className={styles.foot}>{[policy.code, policy.version && "Version " + policy.version, policy.status,
      policy.metadata.find(([label]) => label === "Classification")?.[1]].filter(Boolean).join(" | ")}</footer>
  </div>;
}

export default function DocumentReader(props: ReaderProps): React.ReactElement {
  const { sp, webUrl, library, statusField, renditionField, queryParameter, collectionsHome, collectionField, homeUrl, allPoliciesUrl } = props;
  const [itemId, setItemId] = React.useState(() => readItemId(queryParameter));
  const [state, setState] = React.useState<{ items?: LibraryItem[]; item?: LibraryItem; preview?: Preview; error?: string; resolvedCollectionField?: string }>({});
  const [routeCollection, setRouteCollection] = React.useState(readCollection);
  const reader = React.useRef<HTMLDivElement>(null);
  const collection = collectionsHome ? "" : routeCollection;

  React.useEffect(() => {
    const onPop = (): void => {
      setItemId(readItemId(queryParameter));
      setRouteCollection(readCollection());
    };
    window.addEventListener("popstate", onPop);
    return () => window.removeEventListener("popstate", onPop);
  }, [queryParameter]);

  React.useEffect(() => {
    let active = true;
    setState({});
    if (!library) return;
    const load = async (): Promise<void> => {
      if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(statusField) || !/^[A-Za-z_][A-Za-z0-9_]*$/.test(renditionField) || (collectionField && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(collectionField))) {
        throw new Error("Enter valid SharePoint internal column names.");
      }
      const list = sp.web.lists.getByTitle(library);
      let resolvedCollectionField = collectionField;
      if (!resolvedCollectionField) {
        const fields = await list.fields
          .filter("Title eq 'Policy Collection' or InternalName eq 'Policy_x0020_Collection'")
          .select("InternalName", "Title")();
        const field = fields.find(candidate => candidate.Title === "Policy Collection") || fields[0];
        resolvedCollectionField = field?.InternalName || "";
        if (!active) return;
        if (!resolvedCollectionField && (collectionsHome || collection)) {
          setState({ error: "Could not find the Policy Collection column. Set its internal name in the web part settings." });
          return;
        }
      }
      const fields = Array.from(new Set(["Id", "Title", "FileLeafRef", "FileRef", statusField, resolvedCollectionField].filter(Boolean)));
      if (!itemId || collectionsHome) {
        const items: LibraryItem[] = [];
        const query = list.items.select(...fields).filter(
          `FSObjType eq 0 and (${statusField} eq 'Approved' or ${statusField} eq 'Published')`
        ).orderBy("Id", true).top(200);
        for await (const batch of query) {
          if (!active) return;
          items.push(...(batch as LibraryItem[]).filter(item => eligible(item, statusField) && supported(item)));
        }
        if (active) setState({ items, resolvedCollectionField });
        return;
      }

      const selectedItem = list.items.getById(itemId);
      const item: LibraryItem = await selectedItem.select("*", ...fields)();
      const source = filePath(item.FileRef, webUrl);
      if (!active || !source || !eligible(item, statusField) || !supported(item)) {
        if (active) setState({ error: "This document is unavailable." });
        return;
      }
      const title = item.Title || item.FileLeafRef;
      let preview: Preview;
      try {
        if (/\.docx$/i.test(source)) {
          preview = await convertWord(await sp.web.getFileByServerRelativePath(source).getBuffer());
        } else {
          const slides = /\.pptx$/i.test(source);
          const rendition = slides ? (await selectedItem.select(renditionField)())[renditionField] : undefined;
          const path = slides ? filePath(typeof rendition === "object" && rendition ? (rendition as { Url?: string }).Url : rendition, webUrl) : source;
          preview = path && /\.pdf$/i.test(path)
            ? { kind: "pdf", data: await sp.web.getFileByServerRelativePath(path).getBuffer(), slides }
            : { kind: "unavailable" };
        }
      } catch {
        preview = { kind: "unavailable" };
      }
      if (active) setState({ item: { ...item, Title: title }, preview, resolvedCollectionField });
    };
    load().catch(() => {
      if (active) setState({ error: itemId ? "This document is unavailable." : "Could not load the library. Check the Status column and library permissions." });
    });
    return () => { active = false; };
  }, [sp, webUrl, library, itemId, statusField, renditionField, collectionField, collectionsHome, collection]);

  const navigate = (id?: number): void => {
    const url = new URL(window.location.href);
    if (id) url.searchParams.set(queryParameter, String(id));
    else url.searchParams.delete(queryParameter);
    window.history.pushState(window.history.state, "", url.href);
    window.dispatchEvent(new Event("policy-hub:navigate"));
    setState({});
    setItemId(id);
  };
  if (!library) return <p>Select a document library in the web part settings.</p>;
  const { item, items, preview, error, resolvedCollectionField = "" } = state;
  const word = preview?.kind === "word" ? preview : undefined;
  const collectionName = (row: LibraryItem): string => getCollectionName(row, resolvedCollectionField);
  const selectedCollection = item ? collectionName(item) : "";
  const backToListing = (): void => {
    if (selectedCollection && selectedCollection !== collection) {
      window.location.assign(collectionLink(allPoliciesUrl, selectedCollection));
    } else {
      navigate();
    }
  };
  const visibleItems = items?.filter(row => !collection || collectionName(row) === collection);
  const groups = new Map<string, number>();
  if (collectionsHome) for (const row of items || []) {
    const name = collectionName(row);
    if (name) groups.set(name, (groups.get(name) || 0) + 1);
  }
  return <div ref={reader} className={styles.reader + " " + styles.wrap}>
    {itemId && !collectionsHome && <button className={styles.backLink} type="button" onClick={backToListing}>‹ All policies</button>}
    {error && <p role="alert">{error}</p>}
    {!error && !item && !items && <p role="status">Loading documents…</p>}
    {items && <>
      <header className={styles.hero}>
        {collectionsHome ? <div className={styles.crumb}>Policy Hub</div> : <Breadcrumb homeUrl={homeUrl} allPoliciesUrl={allPoliciesUrl} collection={collection} />}
        <h1>{collectionsHome ? "Policy collections" : collection || (resolvedCollectionField ? "All Policies" : library)}</h1>
      </header>
            {collectionsHome && (groups.size ? <ul className={styles.policyGrid}>
        {Array.from(groups).sort(([left], [right]) => left.localeCompare(right)).map(([name, count]) =>
          <li key={name}><a data-interception="off" className={styles.policyTile} href={collectionLink(allPoliciesUrl, name)}>
            <span className={styles.tileTitle}>{name}</span>
            <span>{count} {count === 1 ? "policy" : "policies"}</span>
            <span className={styles.tileArrow} aria-hidden="true">›</span>
          </a></li>)}
      </ul> : <p>No published or approved policy collections are available.</p>)}
      {!collectionsHome && (visibleItems?.length ? <ul className={styles.policyGrid}>{visibleItems.map(row => {
        const href = new URL(window.location.href);
        href.searchParams.set(queryParameter, String(row.Id));
        return <li key={row.Id}><a className={styles.policyTile} href={href.href} onClick={event => {
          if (event.button || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
          event.preventDefault();
          navigate(row.Id);
        }}>
          <span className={styles.tileStatus}>{String(row[statusField])}</span>
          <span className={styles.tileTitle}>{row.Title || row.FileLeafRef}</span>
          <span className={styles.tileArrow} aria-hidden="true">›</span>
        </a></li>;
      })}</ul> : <p>There are no approved or published documents in this view.</p>)}
    </>}
    {item && <>
      <PolicyBanner item={item} statusField={statusField} homeUrl={homeUrl} allPoliciesUrl={allPoliciesUrl} collection={selectedCollection} purpose={word?.purpose} />
      {word && <WordContent word={word} reader={reader} />}
      {preview?.kind === "pdf" && <PdfPreview data={preview.data} slides={preview.slides} />}
      {preview?.kind === "unavailable" && <p>Preview unavailable. <a href={item.FileRef} target="_blank" rel="noopener noreferrer">Open original in SharePoint</a></p>}
      <footer className={styles.foot}>
        <b>Thinking beyond.</b>{" "}
        {[
          textField(item, ["DocumentCode", "PolicyCode", "Document_x0020_Code"]),
          textField(item, ["PolicyVersion", "Version", "OData__UIVersionString"]) && "Version " + textField(item, ["PolicyVersion", "Version", "OData__UIVersionString"]),
          String(item[statusField]),
          textField(item, ["Classification"])
        ].filter(Boolean).join(" | ")}
      </footer>
    </>}
  </div>;
}

function Navigation({ sections, select }: { sections: Section[]; select: (target: number) => void }): React.ReactElement {
  return <nav className={styles.tocw} aria-label="On this page">
    <h3>On this page</h3>
    <ul>{sections.map((section, index) => <li key={index}><button type="button" onClick={() => select(section.target)}>{section.label}</button></li>)}</ul>
  </nav>;
}

function PdfPreview({ data, slides }: { data: ArrayBuffer; slides: boolean }): React.ReactElement {
  const canvas = React.useRef<HTMLCanvasElement>(null);
  const [pdf, setPdf] = React.useState<import("pdfjs-dist").PDFDocumentProxy>();
  const [sections, setSections] = React.useState<Section[]>([]);
  const [page, setPage] = React.useState(1);
  const [error, setError] = React.useState(false);

  React.useEffect(() => {
    let current = true;
    let task: import("pdfjs-dist").PDFDocumentLoadingTask | undefined;
    const load = async (): Promise<void> => {
      const engine = await import(/* webpackChunkName: "policy-pdf-preview" */ "pdfjs-dist/legacy/build/pdf.mjs");
      if (!current) return;
      engine.GlobalWorkerOptions.workerSrc = new URL("pdfjs-dist/legacy/build/pdf.worker.min.mjs", import.meta.url).href;
      task = engine.getDocument({ data: data.slice(0), isEvalSupported: false });
      const document = await task.promise;
      const menu: Section[] = [];
      const addBookmarks = async (bookmarks: Awaited<ReturnType<typeof document.getOutline>>): Promise<void> => {
        for (const bookmark of bookmarks || []) {
          const destination = typeof bookmark.dest === "string" ? await document.getDestination(bookmark.dest) : bookmark.dest;
          const reference = destination?.[0];
          if (reference !== undefined && reference !== null) {
            const index = typeof reference === "number" ? reference : await document.getPageIndex(reference);
            menu.push({ label: bookmark.title, target: index + 1 });
          }
          await addBookmarks(bookmark.items);
        }
      };
      if (!slides) await addBookmarks(await document.getOutline()).catch(() => { menu.length = 0; });
      if (!current) return;
      setSections(menu.length ? menu : Array.from({ length: document.numPages }, (_, index) => ({
        label: (slides ? "Slide " : "Page ") + (index + 1), target: index + 1
      })));
      setPdf(document);
    };
    load().catch(() => { if (current) setError(true); });
    return () => { current = false; task?.destroy().catch(() => undefined); };
  }, [data, slides]);

  React.useEffect(() => {
    if (!pdf) return;
    let current = true;
    let rendering: import("pdfjs-dist").RenderTask | undefined;
    const draw = async (): Promise<void> => {
      const selected = await pdf.getPage(page);
      const target = canvas.current;
      const context = target?.getContext("2d");
      if (!current || !target || !context) return;
      const size = selected.getViewport({ scale: 1 });
      const viewport = selected.getViewport({ scale: Math.min(2, 1400 / size.width) });
      target.width = Math.ceil(viewport.width);
      target.height = Math.ceil(viewport.height);
      rendering = selected.render({ canvasContext: context, viewport });
      await rendering.promise;
    };
    draw().catch(() => { if (current) setError(true); });
    return () => { current = false; rendering?.cancel(); };
  }, [pdf, page]);

  if (error) return <p role="alert">The PDF preview could not be displayed.</p>;
  if (!pdf) return <p role="status">Loading preview…</p>;
  return <div className={styles.main}>
    <Navigation sections={sections} select={setPage} />
    <section>
      <p aria-live="polite">{slides ? "Slide" : "Page"} {page} of {pdf.numPages}</p>
      <canvas ref={canvas} aria-label={(slides ? "Slide " : "Page ") + page} />
    </section>
  </div>;
}
