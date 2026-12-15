# dynamic-listing

## Policy Hub setup

Build Dynamic Listing and `Extensions/SideNav` from their respective solution folders with the Node version declared in each project's `package.json`.

```powershell
npx gulp bundle --ship
npx gulp package-solution --ship
```

These projects currently report pre-existing lint findings during the shipping bundle. Before running package-solution, verify that TypeScript and Webpack finished and that the bundle has no compilation errors.

Install `dynamic-listing.sppkg` and `side-nav.sppkg` for the Hub. Under **Site Contents**, use an `ExtensionCSS` document library for the three files below. Give Hub readers read access and give configuration and stylesheet editing access to the Hub maintainers.

| Source asset | Purpose |
|---|---|
| `sharepoint/assets/policy-hub.json` | Shared lists, field mappings, page URLs, and integration settings |
| `sharepoint/assets/policy-hub-pages.css` | Shared Montserrat, brand styles and responsive page layouts. Update this asset in SharePoint for visual changes. |
| `Extensions/SideNav/sharepoint/assets/policy-hub-sidenav.html` | Shared left rail. Preserve `data-policy-slot="collections"` so SharePoint supplies the collection links. |

Register the existing SideNav application customizer on the Hub web with `policyHub: true`. Both packages use `ExtensionCSS/policy-hub.json` by default. If the configuration file lives elsewhere on the same web, set **Site-relative configuration file** on the web part instances and `policyConfigPath` on SideNav. If the left-rail HTML moves, set `policyTemplatePath` on SideNav. HeaderFooter is independent of these steps.

Set **ShownToStaffByDefault** to **Yes** on each staff-facing definition in **Policy Hub Definitions**. The Collection page starts with **Published only** checked and everyone can toggle it. When it is cleared, members of the configured `reviewerGroup` can see additional library items allowed by their SharePoint permissions.

On individual policies, `quickLinks` in the shared JSON controls the destinations for `acknowledgement`, `training`, `sourceRecord`, `jarvis`, `faqs`, `speakUp`, and `requestChange`. Set a key to a web URL or a site-relative path to override the destination, omit it or use an empty string to use the policy's existing link or the Hub default, or set it to `null` to display a non-clickable row. Acknowledgement and training require the applicable integration and policy settings. When Jarvis is enabled, policies without grounding approval use the shared `links.jarvis` launcher. Approved policies can use the policy's Jarvis URL or a `quickLinks.jarvis` override.

### Wire the pages

Use the page URLs in the shared JSON or edit those URLs to match the actual site. Add the same **Dynamic Listing** web part and set **Policy Hub page mode** on each page.

| Page | Mode and settings |
|---|---|
| Home | **Home**. Leave the heading and description overrides blank to use the mockup copy. Choose five, six or seven recent items. Set `homeDocumentControl` in the shared JSON for the page ownership note. Keep the site's inherited header and footer. |
| All Policies | **All Policies**. Keep the existing administrative library view available to authorised users. A legacy directory reader's `?document-…=<ID>` links continue to open operative policies through this mode. |
| Collection | **Collection landing page**. Use one page. Each live collection is linked as `Collection.aspx?collectionId=<SharePoint item ID>`. |
| Policy | **Individual policy**. Links use `Policy.aspx?itemId=<Policies library item ID>`. |
| About | Use one Dynamic Listing web part in **About page** mode. On an existing About page, switch one **About definitions** instance to **About page** and remove the other instance. The layout embeds both tables from **Policy Hub Definitions**. Verify the definitions against CWB-CMS-DOC-001 and keep the library choice columns for both concepts. Edit mode previews pending mockup copy. Set `about.supportUrl` to the confirmed Hub support link and `about.classificationCopy` to the approved classification wording in Policy Hub configuration. Set `about.jarvisReady` to `true` once AI-grounding controls are operational and the Jarvis integration is enabled. |
| Policy Q&A | **Policy Q&A**. Point Viva Engage, Jarvis, policy-owner contact and Speak-Up to their actual destinations in `links`. |
| Alignment | **Standards alignment**. For an ISO-aligned collection, set **Standard** on its Collections item to the matching Standard Clauses value, such as `ISO 37301:2021`. The Collection banner and help card then link to `ISOAlignment.aspx?collectionId=<SharePoint item ID>` or to the collection's configured alignment URL. |

### Verify the list schema and access

- The web part discovers common display names and supports internal-name overrides. For example, `"fields": {"policies": {"code": "DocumentCode", "collection": "PolicyCollectionLookup"}}`. See [PolicyHubData.ts](src/webparts/dynamicListing/components/PolicyHubData.ts) for the field keys and aliases. An explicit mapping takes precedence.
- If Home reports **Map the collections.status column**, open **Collections → List settings → Columns**. Open the column that stores **Live** and **Coming soon** and copy the internal name from `Field=` in the URL. In the site's existing `policy-hub.json`, set `fields.collections.status` to that name. For example, use `"fields": {"collections": {"status": "CollectionStatus"}}` if the internal name is `CollectionStatus`. If the list has no such column, add a **Status** choice column with **Live** and **Coming soon**, then populate it. Save or publish the site file and refresh Home. Both Home and SideNav read this mapping from the same file.
- Home sorts live collections first. Use the optional **Display Order** number column on Collections to control the sequence within each status. If omitted, Home and its navigation use the list item IDs. Collection counts reflect the operative documents the current visitor can read.
- Keep Policies, Collection Groups and Policy Q&A linked to the Collections list using lookups. Group on Policies must look up Collection Groups. Standard Clauses on Policies and Related Policies on Q&A are multi-lookup columns targeting Standard Clauses and Policies respectively. Parent Clause is a self-lookup on Standard Clauses. Set Collections to **Live** or **Coming soon**, and populate Display Order and Order in Group. Keep Policy Category, Governance Level, Document Type and Approval Authority distinct.
- For large lists, verify threshold behavior against production-sized data. Index the source fields used for filters, including policy Status and Collection, group Collection, Answer Status and Standard.
- Use library draft visibility, content approval where applicable, and item or library permissions to enforce access and Classification. Configure alignment page permissions and set `reviewerGroup` to the site's SharePoint group of authorised Compliance and audit reviewers. The web part also checks membership for alignment and non-operative policy review routes. Reviewers need the appropriate library permissions.
- Put document actions in their mapped columns. In `integrations`, enable Jarvis, acknowledgements and CWB Academy when operational. Acknowledgement links also require the document flag. The Individual Policy Jarvis link requires separate AI Grounding approval. The shared My obligations links come from `links.acknowledgements` and `links.academy`.
- The reader renders operative Word files inline. It generates the left-side contents from the document headings and moves Document Purpose beneath the policy title. Verify headings, numbering, tables and annexes against the approved original in staging. The reader can fall back to an approved PDF rendition with matching **PDF Rendition Version**, or offer the approved SharePoint original if the preview is unavailable.
- On Q&A, use a plain-text **Reviewed Policy Versions** field with a JSON object mapping related Policies item IDs to business versions, such as `{"17":"1.0","25":"2.1"}`. Populate it with Answer Owner and Last Reviewed as part of approval. Authorised reviewers with page edit access see **Answers needing review** and can open the source records. After review, record the updated snapshot and re-approve the answer through the existing approval process.
- Publication cutoffs use SharePoint's regional time zone. For date display, optionally set `timeZone` to the matching browser IANA name, such as `Europe/London` for a site configured for UK time.
- The CWB Hub site is configured for Abu Dhabi and Muscat, so the supplied JSON uses `Asia/Dubai`. It also maps the policy's business Version column explicitly, because the Policies library exposes both that column and SharePoint's file version with the display name **Version**.
- Before publishing Home, open every destination URL in the shared JSON. An existing page must have the expected Policy Hub mode to consume `?q=`, `?collectionId=`, or `?itemId=`. If a URL returns 404, create and configure that destination or point the setting at an existing page with the matching mode.
- Before publication, verify access as both an employee and a reviewer. Cover a policy effective today, a future-effective policy, a superseded direct link, a policy with multiple related records, and a clause requiring supporting evidence.

## Summary

Short summary on functionality and used technologies.

[picture of the solution in action, if possible]

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.20.0-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

> Any special pre-requisites?

## Solution

| Solution    | Author(s)                                               |
| ----------- | ------------------------------------------------------- |
| folder name | Author details (name, company, twitter alias with link) |

## Version history

| Version | Date             | Comments        |
| ------- | ---------------- | --------------- |
| 1.1     | March 10, 2021   | Update comment  |
| 1.0     | January 29, 2021 | Initial release |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

- Clone this repository
- Ensure that you are at the solution folder
- in the command-line run:
  - **npm install**
  - **gulp serve**

> Include any additional steps as needed.

## Features

Description of the extension that expands upon high-level summary above.

This extension illustrates the following concepts:

- topic 1
- topic 2
- topic 3

> Notice that better pictures and documentation will increase the sample usage and the value you are providing for others. Thanks for your submissions advance.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
