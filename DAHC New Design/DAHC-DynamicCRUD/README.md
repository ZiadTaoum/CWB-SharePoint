# dynamic-crud

## Summary

Short summary on functionality and used technologies.

[picture of the solution in action, if possible]

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.21.1-green.svg)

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

A powerful SharePoint Framework web part for dynamic CRUD (Create, Read, Update, Delete) operations with customizable templates, conditional form logic, and advanced data management capabilities.

### Key Features

- **Dynamic Table Display** with customizable templates
- **CRUD Operations** (Create, Edit, Delete, Export)
- **Tab-based Filtering** using lookup fields or choice fields
- **Advanced Search** functionality
- **Customizable Pagination** with dropdown selector (10, 25, 50, 100, or All)
- **Tooltips** showing item descriptions on hover
- **Form Conditions** for dynamic field behavior:
  - Show/hide fields conditionally
  - Make fields required conditionally
  - Disable fields until conditions are met
  - Date validation and comparisons
  - Limit dates to today and earlier
- **Rich Text Editor** support (TinyMCE)
- **File Upload** support for document libraries
- **Comments System** for related lists
- **History Tracking** for audit trails
- **Multi-language Support** (Arabic/English)
- **Custom CSS** support for styling

### Recent Updates

- **Items Per Page Dropdown:** Replaced property pane setting with UI dropdown for better user experience
- **Tooltip Support:** Automatic tooltips showing Description field when hovering over item titles
- **Enhanced Form Conditions:** Added support for showing/hiding fields and max date validation
- **Improved Pagination:** Fixed "Showing 1 to 0 of 0 entries" message when no items found

This extension illustrates the following concepts:

- Dynamic form generation from SharePoint lists
- Conditional form logic and validation
- Custom template rendering
- Client-side data manipulation and filtering

> Notice that better pictures and documentation will increase the sample usage and the value you are providing for others. Thanks for your submissions advance.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
