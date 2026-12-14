design for the Collection page - it should be the same structure for each collection

Each collection requires a landing page using one reusable design. Ethics, Risk & Compliance is the first implementation.
Data sources
Collections list
Collection Groups list
Policies document library
Standard Clauses list, where the collection supports a management system standard
Sections and functionality
Collection banner: Display Collection Name and Summary from the Collections list.
Management system link: Where applicable, show the relevant ISO alignment view. For Ethics, Risk & Compliance, this is ISO 37301.
Group navigation: Generate jump links from Collection Groups, ordered by Display Order.
Document cards: Display policies belonging to the selected collection, organised by Group and Order in Group.
Each card displays:
Policy Name
Summary
Policy ID
Policy Category
Version
Status
Review Date
Search and filtering: Search within the collection, with a Published-only default.
Help: Links to Policy Q&A, Viva Engage, Speak-Up and Request a Change.
Implementation requirements
The collection must be identified through its lookup value.
Groups must come from Collection Groups, not Sequence ranges.
Document cards must be generated dynamically from the Policies library.
New collections should use the same page template.
Only operative Published documents should appear to ordinary employees.
ISO alignment links must appear only where relevant to the collection.