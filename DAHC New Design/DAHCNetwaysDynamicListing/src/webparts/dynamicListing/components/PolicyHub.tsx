import * as React from "react";
import { SPFI } from "@pnp/sp";
import DOMPurify from "dompurify";
import { ControlledDocument } from "./DocumentReader";
import { Clause, Collection, HubMode, Policy, PolicyHubData, Question, loadHubConfig, positiveId } from "./PolicyHubData";

const stylesheets = new Map<string, { link: HTMLLinkElement; references: number }>();

function useHubStylesheet(url?: string): void {
  React.useEffect(() => {
    if (!url) return;
    let entry = stylesheets.get(url);
    if (!entry) {
      const link = document.createElement("link");
      link.rel = "stylesheet";
      link.href = url;
      document.head.appendChild(link);
      entry = { link, references: 0 };
      stylesheets.set(url, entry);
    }
    const active = entry;
    active.references++;
    return () => {
      if (--active.references === 0) {
        active.link.remove();
        stylesheets.delete(url);
      }
    };
  }, [url]);
}

interface HubProps {
  sp: SPFI;
  webUrl: string;
  mode: HubMode;
  configPath: string;
  heading?: string;
  description?: string;
  definitionCategory: string;
  standard: string;
  recentLimit: number;
  editing: boolean;
  legacyParameter: string;
}

function useLoadResult<T>(load: () => Promise<T>, dependencies: React.DependencyList): { value?: T; error?: Error } | undefined {
  const [result, setResult] = React.useState<{ value?: T; error?: Error }>();
  React.useEffect(() => {
    let current = true;
    setResult(undefined);
    load().then(value => { if (current) setResult({ value }); }, error => {
      if (current) setResult({ error: error instanceof Error ? error : new Error(String(error)) });
    });
    return () => { current = false; };
  }, dependencies);
  return result;
}

function useLoad<T>(load: () => Promise<T>, dependencies: React.DependencyList): T | undefined {
  const result = useLoadResult(load, dependencies);
  if (result?.error) throw result.error;
  return result?.value;
}

class HubError extends React.Component<{ editing: boolean }, { error?: Error }> {
  public state: { error?: Error } = {};

  public static getDerivedStateFromError(error: Error): { error: Error } { return { error }; }

  public render(): React.ReactNode {
    if (!this.state.error) return this.props.children;
    return <p role="alert">{this.props.editing ? this.state.error.message : "This Policy Hub section could not be loaded."}{" "}
      <button type="button" onClick={() => this.setState({ error: undefined })}>Retry</button></p>;
  }
}

function Loading(): React.ReactElement { return <p role="status">Loading Policy Hub…</p>; }

function RichText({ value }: { value: string }): React.ReactElement {
  return <div className="cwb-hub-rich" dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(value, {
    ALLOWED_TAGS: ["p", "div", "br", "strong", "em", "b", "i", "ul", "ol", "li", "a", "table", "thead", "tbody", "tr", "th", "td", "blockquote"],
    ALLOWED_ATTR: ["href", "colspan", "rowspan"], ALLOW_DATA_ATTR: false
  }) }} />;
}

function plainText(value: string): string {
  return new DOMParser().parseFromString(value, "text/html").body.textContent || "";
}

function matches(query: string, ...fields: string[]): boolean {
  const needle = query.trim().toLocaleLowerCase();
  return !needle || fields.some(field => plainText(field).toLocaleLowerCase().includes(needle));
}

function Banner({ title, description, children, home }: React.PropsWithChildren<{ title: string; description?: string; home?: boolean }>): React.ReactElement {
  return <header className={"cwb-hub-banner" + (home ? " cwb-hub-home-banner" : "")}><h1>{title}</h1>{description && <p>{description}</p>}{children}</header>;
}

function Links({ title, links }: { title: string; links: Array<[string, string | undefined]> }): React.ReactElement {
  const available = links.filter((link): link is [string, string] => !!link[1]);
  return available.length ? <section className="cwb-hub-help"><h2>{title}</h2><ul>
    {available.map(([label, url]) => <li key={label}><a href={url}>{label}</a></li>)}
  </ul></section> : <></>;
}

function SupportCard({ title, description, label, href, speakUp }: {
  title: string; description: string; label?: string; href: string; speakUp?: boolean;
}): React.ReactElement {
  return <li className={speakUp ? "cwb-hub-speak-up" : undefined}>
    <a className="cwb-hub-tile-link" href={href}>
      <h3>{title}</h3>
      <p>{description}</p>
      {label && <span className="cwb-hub-home-cta">{label} <span aria-hidden="true">›</span></span>}
    </a>
  </li>;
}

function Help({ data, mode, alignment }: {
  data: PolicyHubData; mode: "home" | "collection" | "questions"; alignment?: { title: string; href: string };
}): React.ReactElement {
  const { links, integrations } = data.config;
  const jarvis = integrations?.jarvis ? data.link(links?.jarvis) : undefined;
  const qa = data.page("questions");
  if (mode === "questions") return <>
    <Links title="Didn't find your answer?" links={[["Viva Engage", data.link(links?.viva)], ["Ask Jarvis", jarvis], ["Contact the relevant policy owner", data.link(links?.owner)]]} />
    <Links title="Report a concern" links={[["Speak-Up", data.link(links?.speakUp)]]} />
  </>;
  const viva = data.link(links?.viva);
  const speakUp = data.link(links?.speakUp);
  if (mode === "home") {
    return <section className="cwb-hub-home-support">
      <h2>Questions and concerns</h2>
      <ul className="cwb-hub-grid cwb-hub-home-grid">
        <li className="cwb-hub-home-static-card">
          <h3>Have a question about a policy?</h3>
          <p>Start with the Compliance Q&amp;A{viva ? ", or ask in the Compliance & Governance community." : "."}</p>
          <div className="cwb-hub-support-links">
            <a href={qa}>Compliance Q&amp;A <span aria-hidden="true">›</span></a>
            {viva && <a href={viva}>Viva Engage <span aria-hidden="true">›</span></a>}
          </div>
        </li>
        {jarvis && <SupportCard title="Need a quick answer?" description="Ask Jarvis. It answers from approved policies only." label="Ask Jarvis" href={jarvis} />}
        {speakUp && <SupportCard title="Think something’s wrong?" description="Raise it through Speak-Up. You can report confidentially, and CWB does not tolerate retaliation for concerns raised in good faith." label="Speak-Up" href={speakUp} speakUp />}
        <SupportCard title="Think a policy needs changing?" description="Submit a change request and the policy owner will review it." label="Request a change" href={data.page("change")} />
      </ul>
    </section>;
  }
  return <section className="cwb-hub-collection-support">
    <h2>Need help with this collection?</h2>
    <ul className="cwb-hub-grid cwb-hub-collection-support-grid">
      <li>
        <h3>Have a question?</h3>
        <p>Common questions are answered in the Compliance Q&amp;A{viva ? ", or ask in the Compliance & Governance community." : "."}</p>
        <div className="cwb-hub-support-links">
          <a href={qa}>Compliance Q&amp;A <span aria-hidden="true">›</span></a>
          {viva && <a href={viva}>Viva Engage <span aria-hidden="true">›</span></a>}
        </div>
      </li>
      {speakUp && <SupportCard title="Speak-Up" description="Raise a concern confidentially" href={speakUp} speakUp />}
      <SupportCard title="Request a change" description="Suggest an update to a document in this collection" href={data.page("change")} />
      {alignment && <SupportCard title={alignment.title} description="For auditors and reviewers" href={alignment.href} />}
    </ul>
  </section>;
}

function DirectoryFooter({ data }: { data: PolicyHubData }): React.ReactElement {
  const viva = data.link(data.config.links?.viva);
  const jarvis = data.config.integrations?.jarvis ? data.link(data.config.links?.jarvis) : undefined;
  return <>
    {(viva || jarvis) && <p className="cwb-hub-directory-support">
      Can’t find what you’re looking for?{" "}
      {viva && <>Ask in the Compliance &amp; Governance community on <a href={viva}>Viva Engage ›</a></>}
      {viva && jarvis && " or "}
      {jarvis && <a href={jarvis}>{viva ? "ask Jarvis" : "Ask Jarvis"} ›</a>}
    </p>}
    <footer className="cwb-hub-home-document-control">
      <em>Thinking beyond.</em> Owned by the Group Compliance Function | Maintained under CWB-CMS-DOC-001 | Internal / Confidential
    </footer>
  </>;
}

function Search({ label, value, change }: { label: string; value: string; change: (value: string) => void }): React.ReactElement {
  return <label>{label}<input type="search" value={value} onChange={event => change(event.currentTarget.value)} /></label>;
}

function Select({ label, value, options, change }: {
  label: string; value: string; options: Array<[string, string]>; change: (value: string) => void;
}): React.ReactElement {
  return <label>{label}<select value={value} onChange={event => change(event.currentTarget.value)}>
    {options.map(([key, name]) => <option key={key} value={key}>{name}</option>)}
  </select></label>;
}

function options(values: string[], all: string): Array<[string, string]> {
  return [["", all], ...Array.from(new Set(values.filter(Boolean))).sort((left, right) => left.localeCompare(right)).map((value): [string, string] => [value, value])];
}

function collectionOptions(collections: Collection[]): Array<[string, string]> {
  return [["", "All collections"], ...collections.map((row): [string, string] => [String(row.id), row.name])];
}

function CollectionPolicyCards({ data, items }: { data: PolicyHubData; items: Policy[] }): React.ReactElement {
  if (!items.length) return <p>No matching policies.</p>;
  return <ul className="cwb-hub-grid cwb-hub-collection-cards">
    {items.map(item => <li key={item.id}>
      <a className="cwb-hub-collection-card" href={data.page("reader", item.operative ? { itemId: item.id } : { itemId: item.id, review: 1 })}>
        <span className="cwb-hub-home-status">{item.status}</span>
        <h3>{item.name}</h3>
        {item.summary && <p>{plainText(item.summary)}</p>}
        <div className="cwb-hub-collection-meta">
          <span>{item.code}</span><span>{item.category}</span><span>{item.version}</span>
          {item.review && <span>Review <time dateTime={item.review}>{new Date(item.review).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" })}</time></span>}
        </div>
        <span className="cwb-hub-collection-chevron" aria-hidden="true">›</span>
      </a>
    </li>)}
  </ul>;
}

function Directory({ data, props, route }: PageProps): React.ReactElement {
  const [query, setQuery] = React.useState(route.get("q") || "");
  const [collection, setCollection] = React.useState(route.get("collectionId") || "");
  const [category, setCategory] = React.useState("");
  const [status, setStatus] = React.useState("Published");
  const [order, setOrder] = React.useState("name");
  const [cards, setCards] = React.useState(false);
  const statusControl = React.useRef<HTMLSelectElement>(null);
  const source = useLoad(() => Promise.all([data.policies(), data.collections()]), [data]);
  const review = useLoadResult(async () => (await data.canReview()) ? data.policies(undefined, true, "directory") : undefined, [data]);
  const [published, collections] = source || [[], []];
  const policies = review?.value || published;
  const validCollection = collections.some(row => String(row.id) === collection) ? collection : "";
  const results = policies.filter(row => (!status || row.status === status) && (!validCollection || String(row.collectionId) === validCollection) &&
    (!category || row.category === category) && matches(query, row.name, row.code, row.summary));
  results.sort((left, right) => {
    const primary = order === "review" ? (left.review || "9999").localeCompare(right.review || "9999")
      : order === "code" ? left.code.localeCompare(right.code, undefined, { numeric: true }) : 0;
    return primary || left.name.localeCompare(right.name) || left.id - right.id;
  });
  const names = new Map(collections.map(row => [row.id, row.name]));
  const details = (row: Policy): string[] => [
    names.get(row.collectionId || 0) || "—", row.category || "—", row.version || "—",
    row.review ? new Date(row.review).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" }) : "—"
  ];
  const columns = ["Document", "Collection", "Policy category", "Version", "Review date", "Status"];
  const policyHref = (row: Policy): string => data.page("reader", row.operative ? { itemId: row.id } : { itemId: row.id, review: 1 });
  return <>
    <nav className="cwb-hub-directory-crumb" aria-label="Breadcrumb"><a href={data.page("home")}>Policy Hub</a> › <span aria-current="page">All Policies</span></nav>
    <Banner title={props.heading || "All Policies"} description={props.description || "Every current, published policy, procedure and framework in the Hub, across all collections. Search by name, ID or summary, or filter to find what applies to you."}>
      <input type="search" aria-label="Search all policies" placeholder="Search by name, ID or summary" value={query} onChange={event => setQuery(event.currentTarget.value)} />
    </Banner>
    {source ? <>
      <div className="cwb-hub-controls">
        <Select label="Collection" value={validCollection} options={collectionOptions(collections)} change={setCollection} />
        <Select label="Type" value={category} options={options(policies.map(row => row.category), "All types")} change={setCategory} />
        <label>Status<select ref={statusControl} value={status} onChange={event => setStatus(event.currentTarget.value)}>
          <option>Published</option><option value="">All statuses</option><option>Approved</option><option>Under Review</option>
        </select></label>
        <Select label="Sort by" value={order} options={[["name", "Title A–Z"], ["code", "Policy ID"], ["review", "Next review"]]} change={setOrder} />
        <div className="cwb-hub-directory-actions">
          <button type="button" aria-pressed={!cards} onClick={() => setCards(false)}>List</button>
          <button type="button" aria-pressed={cards} onClick={() => setCards(true)}>Cards</button>
          <button type="button" onClick={() => { setQuery(""); setCollection(""); setCategory(""); setStatus("Published"); setOrder("name"); }}>Clear filters</button>
        </div>
      </div>
      <p className="cwb-hub-directory-count">
        <span role="status"><strong>{results.length}</strong> of {policies.length} documents{status === "Published" && " · showing Published only."}</span>
        {status === "Published" && <>{" "}<button type="button" className="cwb-hub-directory-show-all" onClick={() => {
          setStatus("");
          statusControl.current?.focus();
        }}>Show all statuses</button></>}
      </p>
      {status !== "Published" && !review && <p role="status">Checking available statuses…</p>}
      {status !== "Published" && review?.error && <p role="status">Additional statuses could not be loaded.</p>}
      {!results.length ? <p className="cwb-hub-directory-empty">No matching policies.</p> : cards ?
        <ul className="cwb-hub-directory-cards">{results.map(row => <li key={row.id}>
          <span className="cwb-hub-home-status">{row.status}</span>
          <h3><a href={policyHref(row)}>{row.name}</a></h3>
          <span className="cwb-hub-directory-code">{row.code}</span>
          {row.summary && <p>{plainText(row.summary)}</p>}
          <dl>{details(row).map((value, index) => <div key={columns[index + 1]}><dt>{columns[index + 1]}</dt><dd>{value}</dd></div>)}</dl>
        </li>)}</ul> :
        <div className="cwb-hub-directory-list" role="region" aria-label="All Policies results" tabIndex={0}>
          <table aria-label="Policy documents"><thead><tr>{columns.map(label => <th key={label} scope="col">{label}</th>)}</tr></thead>
            <tbody>{results.map(row => <tr key={row.id}>
              <th scope="row"><a href={policyHref(row)}>{row.name}</a>
                {row.summary && <span className="cwb-hub-directory-summary">{plainText(row.summary)}</span>}
                <span className="cwb-hub-directory-code">{row.code}</span>
              </th>
              {details(row).map((value, index) => <td key={columns[index + 1]}>{value}</td>)}
              <td><span className="cwb-hub-home-status">{row.status}</span></td>
            </tr>)}</tbody>
          </table>
        </div>}
    </> : <Loading />}
    <DirectoryFooter data={data} />
  </>;
}

function CollectionPage({ data, route }: PageProps): React.ReactElement {
  const id = positiveId(route.get("collectionId"));
  const [query, setQuery] = React.useState("");
  const [publishedOnly, setPublishedOnly] = React.useState(true);
  const source = useLoad(async () => {
    const collection = (await data.collections()).find(row => row.id === id && row.live);
    if (!id || !collection) return { collection: undefined, groups: [], policies: [] };
    const [groups, policies] = await Promise.all([data.groups(id), data.policies(id, false, "collection")]);
    return { collection, groups, policies };
  }, [data, id]);
  const canReview = useLoad(() => data.canReview().catch(() => false), [data]);
  const includeReview = !!id && !!source?.collection && canReview === true && !publishedOnly;
  const review = useLoadResult(() => includeReview ? data.policies(id, true, "collection") : Promise.resolve(undefined), [data, id, includeReview]);
  if (!source) return <Loading />;
  const { collection, groups, policies } = source;
  if (!collection) return <p>This collection is unavailable. <a href={data.page("directory")}>Browse all policies</a></p>;
  const visiblePolicies = includeReview ? review?.value || policies : policies;
  const ordered = visiblePolicies.filter(row => matches(query, row.name, row.code, row.summary))
    .sort((left, right) => left.order - right.order || left.name.localeCompare(right.name) || left.id - right.id);
  const ids = new Set(groups.map(group => group.id));
  const unassigned = ordered.filter(row => !row.groupId || !ids.has(row.groupId));
  const sections = groups.map(group => ({ id: "policy-group-" + group.id, name: group.name, summary: group.summary, items: ordered.filter(row => row.groupId === group.id) }));
  if (unassigned.length) sections.push({ id: "policy-group-unassigned", name: "Not yet assigned to a group", summary: "", items: unassigned });
  const isoStandard = /^ISO(?:\s*\/\s*IEC)?\s+\d+(?:-\d+)?(?:\s*:\s*\d{4})?$/i.test(collection.standard.trim()) ? collection.standard.trim() : "";
  const alignment = isoStandard ? {
    title: isoStandard.replace(/\s*:\s*\d{4}$/, "") + " alignment view",
    href: collection.alignment || data.page("alignment", { collectionId: collection.id })
  } : undefined;
  return <>
    <nav className="cwb-hub-directory-crumb" aria-label="Breadcrumb"><a href={data.page("home")}>Policy Hub</a> › <span aria-current="page">{collection.name}</span></nav>
    <Banner title={collection.name} description={plainText(collection.summary)}>
      {alignment && <a className="cwb-hub-collection-alignment" href={alignment.href}>{alignment.title} <span aria-hidden="true">›</span></a>}
    </Banner>
    {sections.length > 0 && <nav aria-label="Collection groups" className="cwb-hub-jumps"><ul>
      {sections.map(section => <li key={section.id}><a href={"#" + section.id}>{section.name} ({section.items.length})</a></li>)}
    </ul></nav>}
    <div className="cwb-hub-controls">
      <input type="search" aria-label="Search this collection" placeholder="Filter this collection by name, ID or summary" value={query} onChange={event => setQuery(event.currentTarget.value)} />
      <label className="cwb-hub-collection-published">
        <input type="checkbox" checked={publishedOnly} onChange={event => setPublishedOnly(event.currentTarget.checked)} /> Published only
      </label>
    </div>
    {!publishedOnly && canReview === false && <p role="status">Only published policies are available to you.</p>}
    {includeReview && !review && <p role="status">Loading policies under review…</p>}
    {includeReview && review?.error && <p role="status">Policies under review could not be loaded. Showing published policies.</p>}
    {!ordered.length && !sections.length && <p>No matching policies.</p>}
    {sections.map(section => <section key={section.id} id={section.id}><h2>{section.name} <span className="cwb-hub-collection-count">{section.items.length}</span></h2>
      {section.summary && <p className="cwb-hub-collection-lede">{plainText(section.summary)}</p>}
      <CollectionPolicyCards data={data} items={section.items} />
    </section>)}
    <Help data={data} mode="collection" alignment={alignment} />
    <footer className="cwb-hub-home-document-control">
      <em>Thinking beyond.</em> Owned by the Group Compliance Function | Maintained under CWB-CMS-DOC-001 | Internal / Confidential
      {isoStandard && " | Aligned to " + isoStandard}
    </footer>
  </>;
}

function Home({ data, props }: PageProps): React.ReactElement {
  const [policyAttempt, retryPolicies] = React.useReducer((attempt: number) => attempt + 1, 0);
  const [collectionAttempt, retryCollections] = React.useReducer((attempt: number) => attempt + 1, 0);
  const policies = useLoadResult(() => data.policies(undefined, false, "home"), [data, policyAttempt]);
  const collectionData = useLoadResult(() => data.collections(), [data, collectionAttempt]);
  const [query, setQuery] = React.useState("");
  const policyRows = policies?.value || [];
  const collections = (collectionData?.value || []).slice().sort((left, right) =>
    Number(right.live) - Number(left.live) || (left.order ?? left.id) - (right.order ?? right.id) || left.id - right.id);
  const collectionCounts = new Map<number, number>();
  for (const row of policyRows) {
    if (row.collectionId) collectionCounts.set(row.collectionId, (collectionCounts.get(row.collectionId) || 0) + 1);
  }
  const essential = policyRows.filter(row => row.required).sort((left, right) => left.name.localeCompare(right.name));
  const recent = policyRows.filter(row => row.recent).sort((left, right) =>
    right.effectiveTime - left.effectiveTime || right.version.localeCompare(left.version, undefined, { numeric: true }) ||
    left.name.localeCompare(right.name)).slice(0, props.recentLimit);
  const { integrations, links } = data.config;
  const acknowledgements = integrations?.acknowledgements ? data.link(links?.acknowledgements) : undefined;
  const training = integrations?.academy ? data.link(links?.academy) : undefined;
  const loadMessage = (message: string, error: Error | undefined, retry: () => void): React.ReactElement =>
    <p role="alert">{message}{props.editing && error ? " " + error.message : ""}{" "}
      <button type="button" onClick={retry}>Retry</button>
    </p>;
  return <>
    <Banner title={props.heading || "Policy Hub"} home description={props.description ||
      "CWB Group’s approved policies, procedures and frameworks, all in one place. If a document is published here, this is the version that applies. Questions about a policy go to its listed owner. The Group Compliance Function manages changes under the Document Control Procedure."}>
      <form action={data.page("directory")} onSubmit={event => { event.preventDefault(); window.location.assign(data.page("directory", { q: query.trim() })); }}>
        <input type="search" name="q" aria-label="Search published policies" placeholder="Search policies by name, summary or ID" value={query} onChange={event => setQuery(event.currentTarget.value)} />
        <button type="submit">Search</button>
      </form>
    </Banner>
      <section className="cwb-hub-start"><h2>Start here</h2>
        <p className="cwb-hub-home-lede">These apply to everyone at CWB, whatever your role or location.</p>
        {!policies ? <p role="status">Loading required policies…</p>
          : policies.error ? loadMessage("Policies could not be loaded.", policies.error, retryPolicies)
          : essential.length ? <ul className="cwb-hub-grid cwb-hub-home-grid">{essential.map(row => <li key={row.id}>
            <a className="cwb-hub-tile-link" href={data.page("reader", { itemId: row.id })}>
              {row.code && <span className="cwb-hub-card-code">{row.code}</span>}
              <h3>{row.name}</h3>
              {row.summary && <p>{plainText(row.summary)}</p>}
            </a>
          </li>)}</ul> : <p>No policies are marked as required for all staff.</p>}
      </section>
      <section className="cwb-hub-collections"><h2>Browse by collection</h2>
        <p className="cwb-hub-home-lede">Policies are grouped by subject. We’ll add more collections as they’re published.</p>
        {!collectionData ? <p role="status">Loading collections…</p>
          : collectionData.error ? loadMessage("Collections could not be loaded.", collectionData.error, retryCollections)
          : collections.length ? <ul className="cwb-hub-grid cwb-hub-home-grid">{collections.map(row => <li key={row.id} aria-disabled={!row.live}
            title={!row.live && row.summary ? plainText(row.summary) : undefined}>
            {row.live ? <a className="cwb-hub-tile-link" href={data.page("collection", { collectionId: row.id })}>
              <h3>{row.name}</h3>{row.summary && <p>{plainText(row.summary)}</p>}
              <span className="cwb-hub-collection-cta">Open collection{policies?.value ? " (" + (collectionCounts.get(row.id) || 0) + ")" : ""} <span aria-hidden="true">›</span></span>
            </a> : <><h3>{row.name}</h3><span>Coming soon</span></>}
          </li>)}</ul> : <p>No collections are available.</p>}
      </section>
      <section><h2>What’s new and changed</h2>
        <p className="cwb-hub-home-lede">Policies published or updated in the last 90 days. Please check anything that affects your role.</p>
        {!policies ? <p role="status">Loading recent policies…</p>
          : policies.error ? <p>Recent policies are unavailable. Retry loading policies in Start here.</p>
          : recent.length > 0 ? <div className="cwb-hub-table" role="region" tabIndex={0} aria-label="Recently effective policies">
          <table><thead><tr>{["Document", "ID", "Version", "Effective", "Status"].map(label => <th key={label} scope="col">{label}</th>)}</tr></thead>
            <tbody>{recent.map(row => <tr key={row.id}>
              <th scope="row"><a href={data.page("reader", { itemId: row.id })}>{row.name}</a></th>
              <td className="cwb-hub-card-code">{row.code}</td><td>{row.version}</td>
              <td>{row.effective && <time dateTime={row.effective}>{new Date(row.effective).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" })}</time>}</td>
              <td><span className="cwb-hub-home-status">{row.status}</span></td>
            </tr>)}</tbody>
          </table>
        </div> : <p>No policies became effective within the last 90 days.</p>}
      </section>
    <Help data={data} mode="home" />
    {acknowledgements && training && <section><h2>My obligations</h2>
      <p className="cwb-hub-home-lede">Check for policies that need your confirmation and any related training.</p>
      <ul className="cwb-hub-grid cwb-hub-home-grid">
        <li><a className="cwb-hub-tile-link" href={acknowledgements}><h3>My acknowledgements</h3><p>Policies awaiting your confirmation</p></a></li>
        <li><a className="cwb-hub-tile-link" href={training}><h3>My compliance training</h3><p>Governance &amp; Compliance in CWB Academy</p></a></li>
      </ul>
    </section>}
    {data.config.homeDocumentControl && <footer className="cwb-hub-home-document-control"><em>Thinking beyond.</em> {data.config.homeDocumentControl}</footer>}
  </>;
}

function Definitions({ data, props }: PageProps): React.ReactElement {
  const rows = useLoad(() => data.definitions(props.definitionCategory), [data, props.definitionCategory]);
  if (!rows) return <Loading />;
  return <section><h2>{props.heading || (props.definitionCategory === "Document status" ? "Document statuses" : "Document types")}</h2>
    {rows.length ? <dl className="cwb-hub-definitions">{rows.map(row => <div key={row.id}>
      <dt>{row.name}</dt><dd><RichText value={row.definition} /></dd>
    </div>)}</dl> : <p>No definitions are available.</p>}
  </section>;
}

function AboutDefinitionTable({ data, status = false }: { data: PolicyHubData; status?: boolean }): React.ReactElement {
  const category = status ? "Document status" : "Document type";
  const rows = useLoad(() => data.definitions(category), [data, category]);
  if (!rows) return <Loading />;
  if (!rows.length) return <p>No definitions are available.</p>;
  return <div className="cwb-hub-about-table-wrap">
    <table aria-label={status ? "Document statuses" : "Document types"}>
      <tbody>{rows.map(row => <tr key={row.id}>
        <th scope="row">{status ? <span className="cwb-hub-about-status" data-status={row.name.trim().toLowerCase()}>{row.name}</span> : row.name}</th>
        <td><RichText value={row.definition} /></td>
      </tr>)}</tbody>
    </table>
  </div>;
}

function About({ data, props }: PageProps): React.ReactElement {
  const { about, integrations, links } = data.config;
  const support = data.link(about?.supportUrl);
  const speakUp = data.link(links?.speakUp);
  const classification = typeof about?.classificationCopy === "string" ? about.classificationCopy.trim() : "";
  const jarvisReady = about?.jarvisReady === true && integrations?.jarvis === true && !!data.link(links?.jarvis);
  const showJarvis = jarvisReady || props.editing;
  const policies = useLoadResult(() => data.policies(), [data]);
  const procedure = policies?.value?.find(row => row.code.toUpperCase() === "CWB-CMS-DOC-001");
  const procedureName = "Document Control & Records Management Procedure (CWB-CMS-DOC-001)";
  return <>
    <nav className="cwb-hub-directory-crumb" aria-label="Breadcrumb"><a href={data.page("home")}>Policy Hub</a> › <span aria-current="page">About</span></nav>
    <Banner title={props.heading || "About the Policy Hub"} description={props.description || "How the Hub works, how to tell whether a document is current, and who to ask."} />
    <nav className="cwb-hub-about-jumps" aria-label="On this page">
      <a href="#what">What the Hub is</a>
      <a href="#org">How it’s organised</a>
      <a href="#status">Document status</a>
      <a href="#approval">Approval and change</a>
      <a href="#owners">Ownership and contacts</a>
      <a href="#class">Classification</a>
      {showJarvis && <a href="#ai">Jarvis</a>}
    </nav>
    <section id="what" className="cwb-hub-about-box">
      <h2>What the Hub is</h2>
      <p>The Policy Hub holds CWB Group’s approved policies, procedures and frameworks. If a document is published here, that is the version that applies. Use the version in the Hub for your work.</p>
      <p>The final approved record of each document is held in iManage. The Hub is where you read and use them.</p>
    </section>
    <section id="org" className="cwb-hub-about-box">
      <h2>How documents are organised</h2>
      <p>Documents are grouped into collections by subject. Within each collection they’re grouped in a recommended reading order. Further collections will be added as they’re published.</p>
      <p>Every document is one of the following types:</p>
      <HubError editing={props.editing}><AboutDefinitionTable data={data} /></HubError>
    </section>
    <section id="status" className="cwb-hub-about-box">
      <h2>What each status means</h2>
      <p>Every document shows a status. Only Published documents should be relied on in day-to-day work.</p>
      <HubError editing={props.editing}><AboutDefinitionTable data={data} status /></HubError>
    </section>
    <section id="approval" className="cwb-hub-about-box">
      <h2>How documents are approved and changed</h2>
      <p>Each document is approved by the Board of CWB Group Holdings Ltd or by another body formally authorised under the Group governance framework. The approving body and approval reference are shown on every document.</p>
      <p>Documents are reviewed at least once a year, and sooner if there’s a material change such as new law, an audit finding or a change to how we operate. The next review date is shown on every document.</p>
      <p>If you think a document is wrong, out of date or unclear, use <a href={data.page("change")}>Request a change</a>. The document owner will review your request. The full rules are in the {procedure ? <a href={data.page("reader", { itemId: procedure.id })}>{procedureName}</a> : procedureName}.</p>
    </section>
    <section id="owners" className="cwb-hub-about-box">
      <h2>Ownership and contacts</h2>
      <ul>
        <li><strong>The Hub</strong> is owned by the Group Compliance Function.</li>
        <li><strong>Each document</strong> has a named owner, shown on the document. Questions about what a document means or how it applies go to that owner.</li>
        {(support || props.editing) && <li><strong>Problems with the Hub itself</strong>, such as a broken link or incorrect details, go to {support ? <a href={support}>Policy Hub support</a> : <span className="cwb-hub-about-pending">[contact route to confirm]</span>}.</li>}
        <li><strong>Concerns about misconduct</strong> go through {speakUp ? <a href={speakUp}>Speak-Up</a> : "Speak-Up"}, not through the Hub.</li>
      </ul>
    </section>
    <section id="class" className="cwb-hub-about-box">
      <h2>Classification and sharing</h2>
      {classification ? <p>{classification}</p> : props.editing
        ? <p>Documents in the Hub are classified Internal / Confidential unless marked otherwise. Don’t share them outside CWB, including with clients, agents or suppliers, without the document owner’s approval. <span className="cwb-hub-about-pending">[Check against CWB-CMS-DOC-001]</span></p>
        : <p>Follow the classification shown on each document and the sharing requirements in CWB-CMS-DOC-001.</p>}
    </section>
    {showJarvis && <section id="ai" className="cwb-hub-about-box">
      <h2>Jarvis</h2>
      <p>{!jarvisReady && <><span className="cwb-hub-about-pending">[Publish only once AI-grounding controls are live]</span>{" "}</>}Jarvis can answer questions about documents in the Hub. It draws only on approved documents and links to its sources. If Jarvis and a document appear to differ, the document is authoritative.</p>
    </section>}
    <footer className="cwb-hub-home-document-control">
      <em>Thinking beyond.</em> Owned by the Group Compliance Function | Maintained under CWB-CMS-DOC-001 | Internal / Confidential
    </footer>
  </>;
}

function Questions({ data, props }: PageProps): React.ReactElement {
  const [query, setQuery] = React.useState("");
  const [collection, setCollection] = React.useState("");
  const [topic, setTopic] = React.useState("");
  const source = useLoad(async () => {
    const [collections, review] = await Promise.all([data.collections(), props.editing ? data.canReview() : Promise.resolve(false)]);
    return { collections, ...await data.questions(review) };
  }, [data, props.editing]);
  const questions = source?.questions || [];
  const filtered = questions.filter(row => (!collection || row.collectionIds.includes(Number(collection))) &&
    (!topic || row.topic === topic) && matches(query, row.question, row.answer));
  const groups = new Map<string, Question[]>();
  for (const row of filtered) {
    const key = row.topic || "General";
    groups.set(key, [...groups.get(key) || [], row]);
  }
  const feature = filtered.filter(row => row.featured);
  const instanceId = React.useRef("cwb-hub-question-" + Math.random().toString(36).slice(2) + "-");
  const open = (id: number): void => {
    const entry = document.getElementById(instanceId.current + id);
    if (entry instanceof HTMLDetailsElement) {
      entry.open = true;
      entry.querySelector("summary")?.focus();
    }
  };
  return <>
    <Banner title={props.heading || "Policy Q&A"} description={props.description || "Approved answers explain the policies. The underlying policy takes precedence."}>
      <Search label="Search questions and approved answers" value={query} change={setQuery} />
    </Banner>
    {source ? <>
      <div className="cwb-hub-controls">
        <Select label="Collection" value={collection} options={collectionOptions(source.collections)} change={setCollection} />
        <Select label="Topic" value={topic} options={options(questions.map(row => row.topic), "All topics")} change={setTopic} />
        <button type="button" onClick={() => { setQuery(""); setCollection(""); setTopic(""); }}>Clear filters</button>
      </div>
      {source.review.length > 0 && <section><h2>Answers needing review</h2><ul>{source.review.map(row =>
        <li key={row.id}>{row.url ? <a href={row.url}>{row.question}</a> : row.question}{row.owner && " · " + row.owner}</li>)}</ul></section>}
      {feature.length > 0 && <section><h2>Most asked</h2><ul className="cwb-hub-jumps">{feature.map(row => <li key={row.id}>
        <button type="button" onClick={() => open(row.id)}>{row.question}</button>
      </li>)}</ul></section>}
      <section><h2>All questions</h2>
        {!groups.size && <p>No matching answers.</p>}
        {Array.from(groups).sort(([left], [right]) => left.localeCompare(right)).map(([name, rows]) => <section key={name}>
          <h3>{name}</h3>
          {rows.map(row => <details key={row.id} id={instanceId.current + row.id}>
            <summary>{row.question}</summary>
            <RichText value={row.answer} />
            <dl><div><dt>Answer owner</dt><dd>{row.owner}</dd></div><div><dt>Last reviewed</dt><dd>{row.reviewed}</dd></div></dl>
            <ul>{row.policies.map(policy => <li key={policy.id}><a href={data.page("reader", { itemId: policy.id })}>{policy.code} {policy.name}</a></li>)}</ul>
          </details>)}
        </section>)}
      </section>
    </> : <Loading />}
    <Help data={data} mode="questions" />
  </>;
}

function Alignment({ data, props, route }: PageProps): React.ReactElement {
  const id = positiveId(route.get("collectionId"));
  const [published, setPublished] = React.useState(true);
  const [gaps, setGaps] = React.useState(false);
  const [coverage, setCoverage] = React.useState("");
  const source = useLoad(async () => {
    if (!(await data.canReview())) return { denied: true, clauses: [], policies: [], standard: "" };
    if (!id) throw new Error("Open the alignment view from a collection or supply a collectionId.");
    const collection = (await data.collections()).find(row => row.id === id);
    if (!collection) throw new Error("The alignment collection does not exist.");
    const standard = collection.standard || props.standard;
    const [clauses, policies] = await Promise.all([data.clauses(standard), data.policies(id, true, "alignment")]);
    return { denied: false, clauses, policies, standard };
  }, [data, id, props.standard]);
  if (!source) return <Loading />;
  if (source.denied) return <p>This view is for authorised Compliance and audit reviewers.</p>;
  const { clauses, policies, standard } = source;
  const byParent = new Map<number | undefined, Clause[]>();
  const byId = new Set(clauses.map(row => row.id));
  for (const row of clauses) {
    const parent = row.parentId && byId.has(row.parentId) ? row.parentId : undefined;
    byParent.set(parent, [...byParent.get(parent) || [], row]);
  }
  const direct = new Map<number, Policy[]>();
  for (const policy of policies.filter(row => !published || row.operative)) {
    for (const clause of policy.clauseIds) direct.set(clause, [...direct.get(clause) || [], policy]);
  }
  const applicable = clauses.filter(row => row.applicable && !byParent.get(row.id)?.length);
  const taggable = applicable.filter(row => row.taggable);
  const mapped = taggable.filter(row => direct.has(row.id)).length;
  const evidence = applicable.filter(row => row.coverage === "Records or evidence").length;
  const visit = (row: Clause, path: Set<number>): { node?: React.ReactElement; rollup: Policy[] } => {
    if (path.has(row.id)) return { rollup: [] };
    const next = new Set(Array.from(path).concat(row.id));
    const children = (byParent.get(row.id) || []).map(child => visit(child, next));
    const own = row.taggable ? direct.get(row.id) || [] : [];
    const rollup = Array.from(new Map(own.concat(...children.map(child => child.rollup)).map(policy => [policy.id, policy])).values());
    const isGap = row.taggable && row.applicable && !children.length && !own.length;
    const visible = (!coverage || row.coverage === coverage) && (!gaps || isGap);
    if (!visible && !children.some(child => child.node)) return { rollup };
    return { rollup, node: <li key={row.id}>
      <h3>{row.code} {row.heading}</h3>
      {row.coverage && <p>Coverage expected: {row.coverage}</p>}
      {row.coverage === "Records or evidence" && <p>Supporting records or evidence require a separate review.</p>}
      {rollup.length ? <ul>{rollup.map(policy => <li key={policy.id}>
        {policy.file ? <a href={data.page("reader", { itemId: policy.id, ...(policy.operative ? {} : { review: "1" }) })}>
          {policy.code} {policy.name}
        </a> : policy.name}
        {" · "}{policy.status}{policy.status === "Published" && !policy.operative && " (not operative)"}
      </li>)}</ul> : isGap && <p>No document mapping.</p>}
      {children.some(child => child.node) && <ol>{children.map(child => child.node)}</ol>}
    </li> };
  };
  const roots = (byParent.get(undefined) || []).map(row => visit(row, new Set<number>())).map(row => row.node).filter(Boolean);
  return <>
    <Banner title={props.heading || standard.replace(/:.*$/, "") + " Alignment View"}
      description={props.description || "Review the controlled documents mapped to " + standard + " and the clauses that require supporting evidence."} />
    <dl className="cwb-hub-counts">
      <div><dt>Applicable clauses</dt><dd>{applicable.length}</dd></div>
      <div><dt>With mapped documents</dt><dd>{mapped}</dd></div>
      <div><dt>Without mapped documents</dt><dd>{taggable.length - mapped}</dd></div>
      <div><dt>Requiring records or evidence</dt><dd>{evidence}</dd></div>
    </dl>
    <div className="cwb-hub-controls">
      <label><input type="checkbox" checked={gaps} onChange={event => setGaps(event.currentTarget.checked)} /> Show mapping gaps</label>
      <label><input type="checkbox" checked={published} onChange={event => setPublished(event.currentTarget.checked)} /> Published documents only</label>
      <Select label="Coverage expected" value={coverage} options={options(clauses.map(row => row.coverage), "All coverage types")} change={setCoverage} />
    </div>
    {roots.length ? <ol className="cwb-hub-clauses">{roots}</ol> : <p>No matching clauses.</p>}
  </>;
}

function Reader({ data, props, route }: PageProps): React.ReactElement {
  const explicitId = route.get("itemId");
  const legacyKeys = legacyParameters(route);
  const id = explicitId !== null ? positiveId(explicitId)
    : positiveId(route.get(props.legacyParameter)) || (legacyKeys.length === 1 ? positiveId(route.get(legacyKeys[0])) : undefined);
  const reviewer = route.get("review") === "1";
  const source = useLoad(async () => {
    if (!id) return undefined;
    const policy = await data.getPolicy(id, reviewer).catch(() => undefined);
    if (!policy) return { policy: undefined, collection: undefined, related: [] };
    const [collections, related] = await Promise.all([
      data.collections(), Promise.all(policy.relatedIds.filter(relatedId => relatedId !== id).map(relatedId => data.getPolicy(relatedId).catch(() => undefined)))
    ]);
    return { policy, collection: collections.find(row => row.id === policy.collectionId),
      related: related.filter((row): row is Policy => !!row) };
  }, [data, id, reviewer]);
  if (!id || (source && !source.policy)) return <p>This document is unavailable. <a href={data.page("directory")}>Browse all policies</a></p>;
  if (!source?.policy) return <Loading />;
  return <ControlledDocument sp={props.sp} data={data} policy={source.policy} collection={source.collection} related={source.related} />;
}

interface PageProps { data: PolicyHubData; props: HubProps; route: URLSearchParams }

function legacyParameters(route: URLSearchParams): string[] {
  const keys: string[] = [];
  route.forEach((_value, key) => { if (/^document-[0-9a-f-]+$/i.test(key)) keys.push(key); });
  return keys;
}

function HubContent({ props, route }: { props: HubProps; route: URLSearchParams }): React.ReactElement {
  const data = useLoad(async () => new PolicyHubData(props.sp, props.webUrl, await loadHubConfig(props.sp, props.webUrl, props.configPath)),
    [props.sp, props.webUrl, props.configPath]);
  useHubStylesheet(data?.stylesheet);
  if (!data) return <Loading />;
  const page = { home: Home, directory: Directory, collection: CollectionPage, reader: Reader,
    about: About, definitions: Definitions, questions: Questions, alignment: Alignment }[props.mode];
  const legacy = legacyParameters(route).length > 0;
  const legacyCollection = route.get("collection");
  if (props.mode === "directory" && legacy) return <Reader data={data} props={props} route={route} />;
  if (props.mode === "directory" && legacyCollection && !route.has("collectionId")) {
    return <LegacyCollection data={data} props={props} route={route} name={legacyCollection} />;
  }
  return React.createElement(page, { data, props, route });
}

function LegacyCollection({ data, props, route, name }: PageProps & { name: string }): React.ReactElement {
  const rows = useLoad(() => data.collections(), [data]);
  if (!rows) return <Loading />;
  const collection = rows.find(row => row.name.toLocaleLowerCase() === name.toLocaleLowerCase());
  const updated = new URLSearchParams(route);
  if (collection) updated.set("collectionId", String(collection.id));
  return <Directory data={data} props={props} route={updated} />;
}

export default function PolicyHub(props: HubProps): React.ReactElement {
  const [query, setQuery] = React.useState(window.location.search);
  React.useEffect(() => {
    const update = (): void => setQuery(window.location.search);
    window.addEventListener("popstate", update);
    return () => window.removeEventListener("popstate", update);
  }, []);
  const pageClass = ["home", "directory", "collection", "about"].includes(props.mode) ? " cwb-policy-hub-" + props.mode : "";
  return <div className={"cwb-policy-hub" + pageClass}>
    <HubError key={props.mode + props.configPath + query} editing={props.editing}>
      <HubContent props={props} route={new URLSearchParams(query)} />
    </HubError>
  </div>;
}
