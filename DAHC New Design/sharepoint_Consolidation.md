PAGE 1 OF 201
SharePoint-Consolidation-Portal Scan Report
Project Name SharePoint-Consolidation-Portal
Scan Start Tuesday, September 8, 2026 8:53:50 AM
Preset OWASP TOP 10 - 2025
Scan Time 00h:08m:30s
Lines Of Code Scanned 3343482
Files Scanned 1310
Report Creation Time Tuesday, September 8, 2026 9:04:08 AM
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=100
1601&projectid=606
Team CxServer
Checkmarx Version 9.7.7.1000 HF12
Scan Type Full
Source Origin LocalPath
Density 10/100000 (Vulnerabilities/LOC)
Visibility Public
Scan Custom Fields
Filter Settings
Severity
Included: Critical, High, Medium, Low, Information
Excluded: None
Result State
Included: To Verify, Not Exploitable, Confirmed, Urgent, Proposed Not Exploitable
Excluded: None
Assigned to
Included: All
Categories
Included:
Uncategorized None
Custom None
PCI DSS v3.2.1 None
OWASP Top 10
2013
None
FISMA 2014 None
NIST SP 800-53 None
OWASP Top 10
2017
None
OWASP Mobile Top
10 2016
None
ASD STIG 4.10 None
OWASP Top 10 API None
OWASP Top 10
2010
None
CWE top 25 None
MOIS(KISA) Secure
Coding 2021
None
PAGE 2 OF 201
OWASP ASVS None
OWASP Top 10
2021
None
SANS top 25 None
ASA Mobile
Premium
None
ASA Premium None
Top Tier None
Base Preset None
OWASP Top 10 API
2023
None
PCI DSS v4.0 None
ASD STIG 6.1 None
OWASP Mobile Top
10 2024
None
OWASP Top 10
2025
All
Excluded:
Uncategorized All
Custom All
PCI DSS v3.2.1 All
OWASP Top 10
2013
All
FISMA 2014 All
NIST SP 800-53 All
OWASP Top 10
2017
All
OWASP Mobile Top
10 2016
All
ASD STIG 4.10 All
OWASP Top 10 API All
OWASP Top 10
2010
All
CWE top 25 All
MOIS(KISA) Secure
Coding 2021
All
OWASP ASVS All
OWASP Top 10
2021
All
SANS top 25 All
ASA Mobile
Premium
All
ASA Premium All
PAGE 3 OF 201
Top Tier All
Base Preset All
OWASP Top 10 API
2023
All
PCI DSS v4.0 All
ASD STIG 6.1 All
OWASP Mobile Top
10 2024
All
OWASP Top 10
2025
None
Results Limit
Results limit per query was set to 50
Selected Queries
Selected queries are listed in Result Summary
PAGE 4 OF 201
Result Summary Most Vulnerable Files
Critical
High
Medium
Low
owl.carousel.min.js
DynamicModalServic
e.ts
DahcTeamCelebratio
n.tsx
DahcStatictics.tsx
DahcNetwaysDynami
cListing.tsx
Top 5 Vulnerabilities
PAGE 5 OF 201
Scan Summary - OWASP Top 10 2025
Category Issues
Found
Best Fix
Locations
A01-Broken Access Control 43 11
A02-Security Misconfiguration 0 0
A03-Software Supply Chain Failures 177 177
A04-Cryptographic Failures 15 15
A05-Injection* 16 7
A06-Insecure Design 27 22
A07-Authentication Failures* 1 1
A08-Software or Data Integrity Failures 2 2
A09-Security Logging and Alerting Failures 45 22
A10-Mishandling of Exceptional Conditions 7 4
* Please note, the report only includes the presets/filters you applied to the scan results.
PAGE 6 OF 201
Results Distribution By Status Compared to project scan from 9/7/2026 7:52 AM
Critical High Medium Low Information Total
New Issues 0 15 10 308 0 333
Recurrent
Issues 0 0 0 0 0 0
Total 0 15 10 308 0 333
Fixed Issues 0 0 2 603 0 605
New Scan
Previous Scan
Results Distribution By State
Critical High Medium Low Information Total
To Verify 0 15 10 308 0 333
Not Exploitable 0 0 0 0 0 0
Confirmed 0 0 0 0 0 0
Urgent 0 0 0 0 0 0
Proposed Not
Exploitable 0 0 0 0 0 0
Total 0 15 10 308 0 333
Result Summary
Vulnerability Type Occurrences Severity
Client DOM XSS from AJAX 9 High
Client DOM XSS 6 High
Unchecked Input For Loop Condition 7 Medium
Client DOM Open Redirect 2 Medium
Missing HSTS Header 1 Medium
React Deprecated 104 Low
PAGE 7 OF 201
Client JQuery Deprecated Symbols 73 Low
Client Potential DOM Open Redirect 41 Low
Privacy Violation in Logs 31 Low
Use of Insufficiently Random Values 15 Low
Secret Leak in Logs 14 Low
Unsafe Use Of Target blank 11 Low
Privacy Violation in Error Messages 7 Low
Secret Leak in URL 6 Low
Privacy Violation in URL 3 Low
Client Dangerous File Inclusion 1 Low
Client Use Of Iframe Without Sandbox 1 Low
Potential Clickjacking on Legacy Browsers 1 Low
10 Most Vulnerable Files
Critical High and Medium Vulnerabilities
File Name Issues Found
Assets/JS/common2.js 6
Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbAppli
cationCustomizer.ts 4
DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDyna
micListing/components/DahcNetwaysDynamicListing.tsx
3
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx 3
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModal
Service.ts
3
Assets/JS/owl.carousel.min.js 2
Assets/JS/all-quick-links5.js 2
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerD
ahc/services/PrayerTimesService.ts 1
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerD
ahc/ExtensionCustomizerDahcApplicationCustomizer.ts 1
Assets/JS/all-team-celebrations1.js 1
PAGE 8 OF 201
Scan Results Details
Client DOM XSS from AJAX
Query Path:
JavaScript\Cx\JavaScript High Risk\Client DOM XSS from AJAX Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A3-Injection
SANS top 25: SANS top 25
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A05-Injection
Description
Client DOM XSS from AJAX\Path 1:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=1
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with after, at line 706 of
Assets/JS/owl.carousel.min.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by a in Assets/JS/owl.carousel.min.js at line 717.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 717 706
Object a after
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method success: function(a) {
....
717. success: function(a) {
File Name Assets/JS/owl.carousel.min.js
Method l = function(c) {
....
706. }), b.after(d), b.after(e)
Client DOM XSS from AJAX\Path 2:
PAGE 9 OF 201
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=2
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with after, at line 706 of
Assets/JS/owl.carousel.min.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by a in Assets/JS/owl.carousel.min.js at line 725.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 725 706
Object a after
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method success: function(a) {
....
725. success: function(a) {
File Name Assets/JS/owl.carousel.min.js
Method l = function(c) {
....
706. }), b.after(d), b.after(e)
Client DOM XSS from AJAX\Path 3:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=3
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 49 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 49
Object data replaceWith
PAGE 10 OF 201
Code Snippet
File Name Assets/JS/common2.js
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
49. $('#logo-test').replaceWith(img);
Client DOM XSS from AJAX\Path 4:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=4
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 50 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 50
Object data replaceWith
Code Snippet
File Name Assets/JS/common2.js
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
50. $('#logo').replaceWith(img);
Client DOM XSS from AJAX\Path 5:
Severity High
Result State To Verify
PAGE 11 OF 201
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=5
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 51 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 51
Object data replaceWith
Code Snippet
File Name Assets/JS/common2.js
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
51. $('#logo2').replaceWith(img);
Client DOM XSS from AJAX\Path 6:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=6
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 52 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 52
Object data replaceWith
Code Snippet
File Name Assets/JS/common2.js
PAGE 12 OF 201
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
52. $('#logo3').replaceWith(img);
Client DOM XSS from AJAX\Path 7:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=7
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 53 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 53
Object data replaceWith
Code Snippet
File Name Assets/JS/common2.js
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
53. $('#logo4').replaceWith(img);
Client DOM XSS from AJAX\Path 8:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=8
PAGE 13 OF 201
Status New
Detection Date 9/8/2026 9:01:29 AM
The method function embeds untrusted data in generated output with replaceWith, at line 54 of
Assets/JS/common2.js. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in Assets/JS/common2.js at line 30.
Source Destination
File Assets/JS/common2.js Assets/JS/common2.js
Line 30 54
Object data replaceWith
Code Snippet
File Name Assets/JS/common2.js
Method success: function (data) {
....
30. success: function (data) {
File Name Assets/JS/common2.js
Method img.onload = function () {
....
54. $('.footer-logo img').replaceWith(img);
Client DOM XSS from AJAX\Path 9:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=9
Status New
Detection Date 9/8/2026 9:01:29 AM
The method _updateAllPrayersDisplay embeds untrusted data in generated output with
innerHTML, at line 3061 of
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/ExtensionCustomizer
DahcApplicationCustomizer.ts. This untrusted data is embedded into the output without proper
sanitization or encoding, enabling an attacker to inject malicious code into the generated webpage.
The data is retrieved via an AJAX request by data in
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/PrayerTime
sService.ts at line 115.
Source Destination
File Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
es/PrayerTimesService.ts
Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/Exten
sionCustomizerDahcApplicationCustomiz
er.ts
Line 115 3061
PAGE 14 OF 201
Object data innerHTML
Code Snippet
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/PrayerTimesService.ts
Method public async fetchPrayerTimes(): Promise<IPrayerTimes | null> {
....
115. return response.data.data.timings as IPrayerTimes;
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/Extens
ionCustomizerDahcApplicationCustomizer.ts
Method private _updateAllPrayersDisplay(): void {
....
3061. allPrayersEl.innerHTML = allPrayers.map((prayer) => {
Client DOM XSS
Query Path:
JavaScript\Cx\JavaScript High Risk\Client DOM XSS Version:9
Categories
PCI DSS v3.2.1: PCI DSS (3.2.1) - 6.5.7 - Cross-site scripting (XSS)
OWASP Top 10 2013: A3-Cross-Site Scripting (XSS)
FISMA 2014: Access Control
NIST SP 800-53: SI-15 Information Output Filtering (P0)
OWASP Top 10 2017: A7-Cross-Site Scripting (XSS)
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A3-Injection
SANS top 25: SANS top 25
ASA Premium: ASA Premium
Top Tier: Top Tier
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002490 - CAT I The application must protect from Cross-Site Scripting
(XSS) vulnerabilities.
OWASP Top 10 2025: A05-Injection
Description
Client DOM XSS\Path 1:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=10
Status New
Detection Date 9/8/2026 9:01:30 AM
The method form.addEventListener embeds untrusted data in generated output with
innerHTML, at line 140 of Assets/JS/all-team-celebrations1.js. This untrusted data is embedded
into the output without proper sanitization or encoding, enabling an attacker to inject malicious
code into the generated web-page.
PAGE 15 OF 201
Source Destination
File Assets/JS/all-team-celebrations1.js Assets/JS/all-team-celebrations1.js
Line 107 140
Object value innerHTML
Code Snippet
File Name Assets/JS/all-team-celebrations1.js
Method form.addEventListener('submit', async (e) => {
....
107. const query = input.value.trim();
....
140. resultsContainer.innerHTML = `
Client DOM XSS\Path 2:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=11
Status New
Detection Date 9/8/2026 9:01:30 AM
The method form.addEventListener embeds untrusted data in generated output with
innerHTML, at line 205 of Assets/JS/all-quick-links5.js. This untrusted data is embedded into
the output without proper sanitization or encoding, enabling an attacker to inject malicious code
into the generated web-page.
Source Destination
File Assets/JS/all-quick-links5.js Assets/JS/all-quick-links5.js
Line 185 205
Object value innerHTML
Code Snippet
File Name Assets/JS/all-quick-links5.js
Method form.addEventListener('submit', async (e) => {
....
185. const query = input.value.trim();
....
205. resultsContainer.innerHTML = `<p class="text-center">No results
found for "${query}".</p>`;
Client DOM XSS\Path 3:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=12
Status New
Detection Date 9/8/2026 9:01:30 AM
PAGE 16 OF 201
The method _renderBreadcrumb embeds untrusted data in generated output with innerHTML,
at line 700 of
Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCustomizer.ts. This
untrusted data is embedded into the output without proper sanitization or encoding, enabling
an attacker to inject malicious code into the generated web-page.
Source Destination
File Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Line 829 700
Object get innerHTML
Code Snippet
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _getBreadcrumbHtml(): Promise<string> {
....
829. const jobId = urlParams.get("JobID");
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _renderBreadcrumb(): Promise<void> {
....
700. container.innerHTML = breadcrumbHtml;
Client DOM XSS\Path 4:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=13
Status New
Detection Date 9/8/2026 9:01:30 AM
The method _renderBreadcrumb embeds untrusted data in generated output with innerHTML,
at line 700 of
Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCustomizer.ts. This
untrusted data is embedded into the output without proper sanitization or encoding, enabling
an attacker to inject malicious code into the generated web-page.
Source Destination
File Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Line 830 700
Object get innerHTML
Code Snippet
PAGE 17 OF 201
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _getBreadcrumbHtml(): Promise<string> {
....
830. const jobAppId = urlParams.get("JobApp");
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _renderBreadcrumb(): Promise<void> {
....
700. container.innerHTML = breadcrumbHtml;
Client DOM XSS\Path 5:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=14
Status New
Detection Date 9/8/2026 9:01:30 AM
The method _renderBreadcrumb embeds untrusted data in generated output with innerHTML,
at line 700 of
Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCustomizer.ts. This
untrusted data is embedded into the output without proper sanitization or encoding, enabling
an attacker to inject malicious code into the generated web-page.
Source Destination
File Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Line 1067 700
Object get innerHTML
Code Snippet
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _getBreadcrumbHtml(): Promise<string> {
....
1067. const listTitleParam = urlParams.get("$List");
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _renderBreadcrumb(): Promise<void> {
PAGE 18 OF 201
....
700. container.innerHTML = breadcrumbHtml;
Client DOM XSS\Path 6:
Severity High
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=15
Status New
Detection Date 9/8/2026 9:01:30 AM
The method _renderBreadcrumb embeds untrusted data in generated output with innerHTML,
at line 700 of
Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCustomizer.ts. This
untrusted data is embedded into the output without proper sanitization or encoding, enabling
an attacker to inject malicious code into the generated web-page.
Source Destination
File Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Extensions/BreadCrumb/src/extensions/
breadCrumb/BreadCrumbApplicationCust
omizer.ts
Line 828 700
Object get innerHTML
Code Snippet
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _getBreadcrumbHtml(): Promise<string> {
....
828. const customId = urlParams.get("CustomID");
File Name Extensions/BreadCrumb/src/extensions/breadCrumb/BreadCrumbApplicationCust
omizer.ts
Method private async _renderBreadcrumb(): Promise<void> {
....
700. container.innerHTML = breadcrumbHtml;
Unchecked Input For Loop Condition
Query Path:
JavaScript\Cx\JavaScript Medium Threat\Unchecked Input For Loop Condition Version:8
Categories
OWASP Top 10 2021: A4-Insecure Design
ASA Premium: ASA Premium
OWASP Top 10 API 2023: API4-Unrestricted Resource Consumption
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A06-Insecure Design
PAGE 19 OF 201
Description
Unchecked Input For Loop Condition\Path 1:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=19
Status New
Detection Date 9/8/2026 9:01:54 AM
Method loadItems at line 3807 of DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx obtains user input from select - the range of this value is not
validated, and is eventually used in a loop condition in enrichItemsWithSocialCounts at line
7856 of DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, allowing attackers to provide a very high number of iterations.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 3807 7856
Object select <
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private async loadItems(tabId?: number) {
....
3807. .select(...selectFields)
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private async enrichItemsWithSocialCounts(items: any[]): Promise<any[]> {
....
7856. for (let i = 0; i < itemIds.length; i += chunkSize) {
Unchecked Input For Loop Condition\Path 2:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=20
Status New
Detection Date 9/8/2026 9:01:54 AM
PAGE 20 OF 201
Method = at line 4982 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx obtains user input from
value - the range of this value is not validated, and is eventually used in a loop condition in = at
line 4802 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, allowing attackers to
provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 4982 4802
Object value daysInMonth
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const showCalendar = (input: HTMLInputElement): void => {
....
4982. const currentValue = parseInputValue(input.value);
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
4802. for (let i = 1; i <= daysInMonth; i++) {
Unchecked Input For Loop Condition\Path 3:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=21
Status New
Detection Date 9/8/2026 9:01:54 AM
Method = at line 4982 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx obtains user input from
value - the range of this value is not validated, and is eventually used in a loop condition in = at
line 4797 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, allowing attackers to
provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
PAGE 21 OF 201
Line 4982 4797
Object value i
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const showCalendar = (input: HTMLInputElement): void => {
....
4982. const currentValue = parseInputValue(input.value);
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
4797. for (let i = adjustedStartingDay - 1; i >= 0; i--) {
Unchecked Input For Loop Condition\Path 4:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=22
Status New
Detection Date 9/8/2026 9:01:54 AM
Method = at line 4982 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx obtains user input from
value - the range of this value is not validated, and is eventually used in a loop condition in = at
line 4808 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, allowing attackers to
provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 4982 4808
Object value remainingCells
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const showCalendar = (input: HTMLInputElement): void => {
....
4982. const currentValue = parseInputValue(input.value);
PAGE 22 OF 201
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
4808. for (let i = 1; i <= remainingCells; i++) {
Unchecked Input For Loop Condition\Path 5:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=23
Status New
Detection Date 9/8/2026 9:01:54 AM
Method = at line 12864 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts obtains user
input from value - the range of this value is not validated, and is eventually used in a loop
condition in = at line 12684 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts, allowing
attackers to provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 12864 12684
Object value daysInMonth
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const showCalendar = (input: HTMLInputElement): void => {
....
12864. const currentValue = parseInputValue(input.value);
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
12684. for (let i = 1; i <= daysInMonth; i++) {
PAGE 23 OF 201
Unchecked Input For Loop Condition\Path 6:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=24
Status New
Detection Date 9/8/2026 9:01:54 AM
Method = at line 12864 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts obtains user
input from value - the range of this value is not validated, and is eventually used in a loop
condition in = at line 12679 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts, allowing
attackers to provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 12864 12679
Object value i
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const showCalendar = (input: HTMLInputElement): void => {
....
12864. const currentValue = parseInputValue(input.value);
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
12679. for (let i = adjustedStartingDay - 1; i >= 0; i--) {
Unchecked Input For Loop Condition\Path 7:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=25
Status New
Detection Date 9/8/2026 9:01:54 AM
Method = at line 12864 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts obtains user
input from value - the range of this value is not validated, and is eventually used in a loop
condition in = at line 12690 of DAHC New Design/DAHCPAGE
24 OF 201
DynamicCRUD/src/webparts/dynamicCrud/components/DynamicModalService.ts, allowing
attackers to provide a very high number of iterations.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 12864 12690
Object value remainingCells
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const showCalendar = (input: HTMLInputElement): void => {
....
12864. const currentValue = parseInputValue(input.value);
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method const renderCalendar = (viewDate: Date, selectedDate: Date | null, input:
HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM'
}): string => {
....
12690. for (let i = 1; i <= remainingCells; i++) {
Client DOM Open Redirect
Query Path:
JavaScript\Cx\JavaScript Medium Threat\Client DOM Open Redirect Version:6
Categories
OWASP Top 10 2013: A10-Unvalidated Redirects and Forwards
FISMA 2014: System And Information Integrity
NIST SP 800-53: SI-10 Information Input Validation (P1)
OWASP Top 10 2010: A10-Unvalidated Redirects and Forwards
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A1-Broken Access Control
ASA Premium: ASA Premium
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002560 - CAT I The application must not be subject to input handling
vulnerabilities.
OWASP Top 10 2025: A01-Broken Access Control
Description
Client DOM Open Redirect\Path 1:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=16
PAGE 25 OF 201
Status New
Detection Date 9/8/2026 9:01:34 AM
The potentially tainted value provided by search in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 4969 is used as a destination URL by href in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 4995, potentially allowing attackers to perform an open
redirection.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 4969 4995
Object search href
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private getSearchTermFromUrl(): string | null {
....
4969. const searchParams = new URLSearchParams(window.location.search);
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private handleSearchSubmit = (e: React.FormEvent, submittedValue?: string) =>
{
....
4995. window.location.href = this.buildSearchRedirectUrl(term);
Client DOM Open Redirect\Path 2:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=17
Status New
Detection Date 9/8/2026 9:01:34 AM
The potentially tainted value provided by hash in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 4973 is used as a destination URL by href in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 4995, potentially allowing attackers to perform an open
redirection.
PAGE 26 OF 201
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 4973 4995
Object hash href
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private getSearchTermFromUrl(): string | null {
....
4973. const hash = window.location.hash.replace(/^#/, '');
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private handleSearchSubmit = (e: React.FormEvent, submittedValue?: string) =>
{
....
4995. window.location.href = this.buildSearchRedirectUrl(term);
Missing HSTS Header
Query Path:
JavaScript\Cx\JavaScript Medium Threat\Missing HSTS Header Version:5
Categories
OWASP ASVS: V14 Configuration
OWASP Top 10 2021: A7-Identification and Authentication Failures
ASA Premium: ASA Premium
Base Preset: Base Preset
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A07-Authentication Failures
Description
Missing HSTS Header\Path 1:
Severity Medium
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=18
Status New
Detection Date 9/8/2026 9:01:42 AM
The web-application does not define an HSTS header, leaving it vulnerable to attack.
Source Destination
PAGE 27 OF 201
File Assets/JS/all-quick-links5.js Assets/JS/all-quick-links5.js
Line 60 60
Object json json
Code Snippet
File Name Assets/JS/all-quick-links5.js
Method .then(response => response.json())
....
60. .then(response => response.json())
React Deprecated
Query Path:
JavaScript\Cx\JavaScript Low Visibility\React Deprecated Version:2
Categories
OWASP ASVS: V01 Architecture, Design and Threat Modeling
OWASP Top 10 2021: A6-Vulnerable and Outdated Components
OWASP Top 10 2025: A03-Software Supply Chain Failures
Description
React Deprecated\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=230
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahcAnnoucementsEmails/DahcAnnoucementsEmailsWebPa
rt.ts, at line 36, calls an obsolete API, render. This has been deprecated, and should not be
used in a modern codebase.
Source Destination
File DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahc
AnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahc
AnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
Line 36 36
Object render render
Code Snippet
File Name DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahcAnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
Method public render(): void {
....
36. ReactDom.render(element, this.domElement);
PAGE 28 OF 201
React Deprecated\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=231
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahcAnnoucementsEmails/DahcAnnoucementsEmailsWebPa
rt.ts, at line 93, calls an obsolete API, unmountComponentAtNode. This has been deprecated,
and should not be used in a modern codebase.
Source Destination
File DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahc
AnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahc
AnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
Line 93 93
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/Dahc-
AnnoucementsEmails/src/webparts/dahcAnnoucementsEmails/DahcAnnoucement
sEmailsWebPart.ts
Method protected onDispose(): void {
....
93. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=232
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCAnnouncementsListing/
src/webparts/announcementsListing/AnnouncementsListingWebPart.ts,
at line 39, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCAnnouncementsListing/
src/webparts/ann
ouncementsListing/AnnouncementsListin
gWebPart.ts
DAHC New Design/DAHCAnnouncementsListing/
src/webparts/ann
ouncementsListing/AnnouncementsListin
gWebPart.ts
Line 39 39
Object render render
PAGE 29 OF 201
Code Snippet
File Name DAHC New Design/DAHCAnnouncementsListing/
src/webparts/announcementsListing/AnnouncementsListin
gWebPart.ts
Method public render(): void {
....
39. ReactDom.render(element, this.domElement);
React Deprecated\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=233
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCAnnouncementsListing/
src/webparts/announcementsListing/AnnouncementsListingWebPart.ts,
at line 96, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and
should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCAnnouncementsListing/
src/webparts/ann
ouncementsListing/AnnouncementsListin
gWebPart.ts
DAHC New Design/DAHCAnnouncementsListing/
src/webparts/ann
ouncementsListing/AnnouncementsListin
gWebPart.ts
Line 96 96
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCAnnouncementsListing/
src/webparts/announcementsListing/AnnouncementsListin
gWebPart.ts
Method protected onDispose(): void {
....
96. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=234
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/dahccontactus/
src/webparts/dahcContactus/DahcContactusWebPart.ts, at line 40, calls an obsolete
API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
PAGE 30 OF 201
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/D
ahcContactusWebPart.ts
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/D
ahcContactusWebPart.ts
Line 40 40
Object render render
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/DahcContactusWebPart.ts
Method public render(): void {
....
40. ReactDom.render(element, this.domElement);
React Deprecated\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=235
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/dahccontactus/
src/webparts/dahcContactus/DahcContactusWebPart.ts, at line 97, calls an obsolete
API, unmountComponentAtNode. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/D
ahcContactusWebPart.ts
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/D
ahcContactusWebPart.ts
Line 97 97
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/DahcContactusWebPart.ts
Method protected onDispose(): void {
....
97. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=236
Status New
Detection Date 9/8/2026 9:02:14 AM
PAGE 31 OF 201
Method initializeRichText in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts, at line 11150,
calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 11150 11150
Object render render
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private async initializeRichText(container: HTMLElement, customRichTextFields?:
string[]): Promise<void> {
....
11150. ReactDOM.render(element, mountPoint);
React Deprecated\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=237
Status New
Detection Date 9/8/2026 9:02:14 AM
Method this.activeRichTextRoots.forEach in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts, at line 13395,
calls an obsolete API, unmountComponentAtNode. This has been deprecated, and should not be
used in a modern codebase.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 13395 13395
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method this.activeRichTextRoots.forEach((mountPoint) => {
....
13395. ReactDOM.unmountComponentAtNode(mountPoint);
React Deprecated\Path 9:
Severity Low
PAGE 32 OF 201
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=238
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/DynamicCrudWebPart.ts, at line 197, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/DynamicCrudWebPart.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/DynamicCrudWebPart.ts
Line 197 197
Object render render
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/DynamicCrudWebPart.ts
Method public render(): void {
....
197. ReactDom.render(element, this.domElement);
React Deprecated\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=239
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/DynamicCrudWebPart.ts, at line 621, calls an
obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used in
a modern codebase.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/DynamicCrudWebPart.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/DynamicCrudWebPart.ts
Line 621 621
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/DynamicCrudWebPart.ts
Method protected onDispose(): void {
PAGE 33 OF 201
....
621. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=240
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/EvaluationScoreFormWebPart.ts, at
line 48, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/EvaluationScoreFormWe
bPart.ts
DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/EvaluationScoreFormWe
bPart.ts
Line 48 48
Object render render
Code Snippet
File Name DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/EvaluationScoreFormWe
bPart.ts
Method public render(): void {
....
48. ReactDom.render(element, this.domElement);
React Deprecated\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=241
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/EvaluationScoreFormWebPart.ts, at
line 105, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and
should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/EvaluationScoreFormWe
bPart.ts
DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/EvaluationScoreFormWe
bPart.ts
PAGE 34 OF 201
Line 105 105
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/EvaluationScoreFormWe
bPart.ts
Method protected onDispose(): void {
....
105. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 13:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=242
Status New
Detection Date 9/8/2026 9:02:14 AM
Method setTimeout in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx, at
line 1152, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
Line 1152 1152
Object render render
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method setTimeout(() => {
....
1152. ReactDOM.render(
React Deprecated\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=243
Status New
Detection Date 9/8/2026 9:02:14 AM
PAGE 35 OF 201
Method render in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/GenericItemsDetailsWebPart.ts, at line
378, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/GenericItemsDetailsWebPa
rt.ts
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/GenericItemsDetailsWebPa
rt.ts
Line 378 378
Object render render
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/GenericItemsDetailsWebP
art.ts
Method public render(): void {
....
378. ReactDom.render(element, this.domElement);
React Deprecated\Path 15:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=244
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/GenericItemsDetailsWebPart.ts, at line
382, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and should
not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/GenericItemsDetailsWebPa
rt.ts
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/GenericItemsDetailsWebPa
rt.ts
Line 382 382
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/GenericItemsDetailsWebP
art.ts
Method protected onDispose(): void {
....
382. ReactDom.unmountComponentAtNode(this.domElement);
PAGE 36 OF 201
React Deprecated\Path 16:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=245
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/GetUpdatedWebPart.ts, at line 59, calls an obsolete API,
render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/G
etUpdatedWebPart.ts
DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/G
etUpdatedWebPart.ts
Line 59 59
Object render render
Code Snippet
File Name DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/GetUpdatedWebPart.ts
Method public render(): void {
....
59. ReactDom.render(element, this.domElement);
React Deprecated\Path 17:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=246
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/GetUpdatedWebPart.ts, at line 116, calls an obsolete
API, unmountComponentAtNode. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/G
etUpdatedWebPart.ts
DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/G
etUpdatedWebPart.ts
Line 116 116
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCGetUpdated/
src/webparts/getUpdated/GetUpdatedWebPart.ts
Method protected onDispose(): void {
PAGE 37 OF 201
....
116. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 18:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=247
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLatestSurveysListing/DahcLatestSurveysListingWebPart.t
s, at line 77, calls an obsolete API, render. This has been deprecated, and should not be used in
a modern codebase.
Source Destination
File DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLa
testSurveysListing/DahcLatestSurveysLis
tingWebPart.ts
DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLa
testSurveysListing/DahcLatestSurveysLis
tingWebPart.ts
Line 77 77
Object render render
Code Snippet
File Name DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLatestSurveysListing/DahcLatestSurveysLi
stingWebPart.ts
Method public render(): void {
....
77. ReactDom.render(element, this.domElement);
React Deprecated\Path 19:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=248
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLatestSurveysListing/DahcLatestSurveysListingWebPart.t
s, at line 81, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and
should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLa
testSurveysListing/DahcLatestSurveysLis
tingWebPart.ts
DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLa
testSurveysListing/DahcLatestSurveysLis
tingWebPart.ts
PAGE 38 OF 201
Line 81 81
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCLatestSurveyListing/
src/webparts/dahcLatestSurveysListing/DahcLatestSurveysLi
stingWebPart.ts
Method protected onDispose(): void {
....
81. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 20:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=249
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurveys/LatestSurveysWebPart.ts, at line 85, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurvey
s/LatestSurveysWebPart.ts
DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurvey
s/LatestSurveysWebPart.ts
Line 85 85
Object render render
Code Snippet
File Name DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurveys/LatestSurveysWebPart.ts
Method public render(): void {
....
85. ReactDom.render(element, this.domElement);
React Deprecated\Path 21:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=250
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurveys/LatestSurveysWebPart.ts, at line 89, calls an
obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used in
a modern codebase.
PAGE 39 OF 201
Source Destination
File DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurvey
s/LatestSurveysWebPart.ts
DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurvey
s/LatestSurveysWebPart.ts
Line 89 89
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCLatestSurveys/
src/webparts/latestSurveys/LatestSurveysWebPart.ts
Method protected onDispose(): void {
....
89. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 22:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=251
Status New
Detection Date 9/8/2026 9:02:14 AM
Method requestAnimationFrame in DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx, at line 134, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 134 134
Object render render
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method requestAnimationFrame(() => {
....
134. ReactDOM.render(
React Deprecated\Path 23:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=252
Status New
Detection Date 9/8/2026 9:02:14 AM
PAGE 40 OF 201
Method render in DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/DahcMyCoursesWebPart.ts, at line 48, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/DahcMyCoursesWebPart.ts
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/DahcMyCoursesWebPart.ts
Line 48 48
Object render render
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/DahcMyCoursesWebPart.ts
Method public render(): void {
....
48. ReactDom.render(element, this.domElement);
React Deprecated\Path 24:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=253
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/DahcMyCoursesWebPart.ts, at line 105, calls an
obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used in
a modern codebase.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/DahcMyCoursesWebPart.ts
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/DahcMyCoursesWebPart.ts
Line 105 105
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/DahcMyCoursesWebPart.ts
Method protected onDispose(): void {
....
105. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 25:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
PAGE 41 OF 201
projectid=606&pathid=254
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/MyRewardsWebPart.ts, at line 81, calls an obsolete API,
render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/My
RewardsWebPart.ts
DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/My
RewardsWebPart.ts
Line 81 81
Object render render
Code Snippet
File Name DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/MyRewardsWebPart.ts
Method public render(): void {
....
81. ReactDom.render(el, this.domElement);
React Deprecated\Path 26:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=255
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/MyTasksWithAgendaWebPart.ts, at line
62, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/MyTasksWithAgendaWeb
Part.ts
DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/MyTasksWithAgendaWeb
Part.ts
Line 62 62
Object render render
Code Snippet
File Name DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/MyTasksWithAgendaWeb
Part.ts
Method public render(): void {
PAGE 42 OF 201
....
62. ReactDom.render(element, this.domElement);
React Deprecated\Path 27:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=256
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/MyTasksWithAgendaWebPart.ts, at line
119, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and should
not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/MyTasksWithAgendaWeb
Part.ts
DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/MyTasksWithAgendaWeb
Part.ts
Line 119 119
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/MyTasksWithAgendaWeb
Part.ts
Method protected onDispose(): void {
....
119. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 28:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=257
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/NewsDetailsWebPart.ts, at line 40, calls an obsolete
API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/N
ewsDetailsWebPart.ts
DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/N
ewsDetailsWebPart.ts
Line 40 40
PAGE 43 OF 201
Object render render
Code Snippet
File Name DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/NewsDetailsWebPart.ts
Method public render(): void {
....
40. ReactDom.render(element, this.domElement);
React Deprecated\Path 29:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=258
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/NewsDetailsWebPart.ts, at line 97, calls an obsolete
API, unmountComponentAtNode. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/N
ewsDetailsWebPart.ts
DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/N
ewsDetailsWebPart.ts
Line 97 97
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCNewsDetails/
src/webparts/NewsDetails/NewsDetailsWebPart.ts
Method protected onDispose(): void {
....
97. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 30:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=259
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCServicesCount/
src/webparts/dahcServicescount/DahcServicescountWebPart.ts, at line 36, calls
an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
PAGE 44 OF 201
File DAHC New Design/DAHCServicesCount/
src/webparts/dahcService
scount/DahcServicescountWebPart.ts
DAHC New Design/DAHCServicesCount/
src/webparts/dahcService
scount/DahcServicescountWebPart.ts
Line 36 36
Object render render
Code Snippet
File Name DAHC New Design/DAHCServicesCount/
src/webparts/dahcServicescount/DahcServicescountWebPart.ts
Method public render(): void {
....
36. ReactDom.render(element, this.domElement);
React Deprecated\Path 31:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=260
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCServicesCount/
src/webparts/dahcServicescount/DahcServicescountWebPart.ts, at line 93, calls
an obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used
in a modern codebase.
Source Destination
File DAHC New Design/DAHCServicesCount/
src/webparts/dahcService
scount/DahcServicescountWebPart.ts
DAHC New Design/DAHCServicesCount/
src/webparts/dahcService
scount/DahcServicescountWebPart.ts
Line 93 93
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCServicesCount/
src/webparts/dahcServicescount/DahcServicescountWebPart.ts
Method protected onDispose(): void {
....
93. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 32:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=261
Status New
Detection Date 9/8/2026 9:02:14 AM
PAGE 45 OF 201
Method filePickerHost.forEach in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, at line 2436, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 2436 2436
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method filePickerHost.forEach(host => {
....
2436. ReactDOM.render(
React Deprecated\Path 33:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=262
Status New
Detection Date 9/8/2026 9:02:14 AM
Method filePickerHost.forEach in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, at line 3378, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 3378 3378
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method filePickerHost.forEach(host => {
....
3378. ReactDOM.render(
React Deprecated\Path 34:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=263
PAGE 46 OF 201
Status New
Detection Date 9/8/2026 9:02:14 AM
Method this.activeRichTextRoots.forEach in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, at line 5792, calls an
obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used in
a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 5792 5792
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method this.activeRichTextRoots.forEach((mountPoint) => {
....
5792. ReactDOM.unmountComponentAtNode(mountPoint);
React Deprecated\Path 35:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=264
Status New
Detection Date 9/8/2026 9:02:14 AM
Method closeModal in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, at line 5828, calls an
obsolete API, unmountComponentAtNode. This has been deprecated, and should not be used in
a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 5828 5828
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method public closeModal(): void {
....
5828. ReactDOM.unmountComponentAtNode(filePickerHost);
PAGE 47 OF 201
React Deprecated\Path 36:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=265
Status New
Detection Date 9/8/2026 9:02:14 AM
Method initializeRichText in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx, at line 6983, calls an
obsolete API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 6983 6983
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method private async initializeRichText(container: HTMLElement, customRichTextFields?:
string[]): Promise<void> {
....
6983. ReactDOM.render(element, mountPoint);
React Deprecated\Path 37:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=266
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/DahcStaticticsWebPart.ts, at line 42, calls an obsolete
API, render. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/Da
hcStaticticsWebPart.ts
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/Da
hcStaticticsWebPart.ts
Line 42 42
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/DahcStaticticsWebPart.ts
Method public render(): void {
PAGE 48 OF 201
....
42. ReactDom.render(element, this.domElement);
React Deprecated\Path 38:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=267
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/DahcStaticticsWebPart.ts, at line 99, calls an obsolete
API, unmountComponentAtNode. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/Da
hcStaticticsWebPart.ts
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/Da
hcStaticticsWebPart.ts
Line 99 99
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/DahcStaticticsWebPart.ts
Method protected onDispose(): void {
....
99. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 39:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=268
Status New
Detection Date 9/8/2026 9:02:14 AM
Method charts.forEach in DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/components/StatisticsDashboard.tsx, at
line 112, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/components/StatisticsDash
board.tsx
DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/components/StatisticsDash
board.tsx
Line 112 112
PAGE 49 OF 201
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/components/StatisticsDash
board.tsx
Method charts.forEach((chart, index) => {
....
112. ReactDOM.render(
React Deprecated\Path 40:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=269
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/StatisticsDashboardWebPart.ts, at line
53, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/StatisticsDashboardWebPar
t.ts
DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/StatisticsDashboardWebPar
t.ts
Line 53 53
Object render render
Code Snippet
File Name DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/StatisticsDashboardWebPa
rt.ts
Method public render(): void {
....
53. ReactDom.render(element, this.domElement);
React Deprecated\Path 41:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=270
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/StatisticsDashboardWebPart.ts, at line
PAGE 50 OF 201
111, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and should
not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/StatisticsDashboardWebPar
t.ts
DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisti
csDashboard/StatisticsDashboardWebPar
t.ts
Line 111 111
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCStatisticsDashboard/
src/webparts/statisticsDashboard/StatisticsDashboardWebPa
rt.ts
Method protected onDispose(): void {
....
111. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 42:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=271
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/DahcTeamCelebrationWebPart.ts, at line
49, calls an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/DahcTeamCelebrationWeb
Part.ts
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/DahcTeamCelebrationWeb
Part.ts
Line 49 49
Object render render
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/DahcTeamCelebrationWebP
art.ts
Method public render(): void {
....
49. ReactDom.render(element, this.domElement);
React Deprecated\Path 43:
PAGE 51 OF 201
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=272
Status New
Detection Date 9/8/2026 9:02:14 AM
Method onDispose in DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/DahcTeamCelebrationWebPart.ts, at line
106, calls an obsolete API, unmountComponentAtNode. This has been deprecated, and should
not be used in a modern codebase.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/DahcTeamCelebrationWeb
Part.ts
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/DahcTeamCelebrationWeb
Part.ts
Line 106 106
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/DahcTeamCelebrationWebP
art.ts
Method protected onDispose(): void {
....
106. ReactDom.unmountComponentAtNode(this.domElement);
React Deprecated\Path 44:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=273
Status New
Detection Date 9/8/2026 9:02:14 AM
Method = in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, at line 5355, calls an obsolete API, unmountComponentAtNode.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 5355 5355
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
PAGE 52 OF 201
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private unmountSearchComponent = (): void => {
....
5355. ReactDOM.unmountComponentAtNode(container);
React Deprecated\Path 45:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=274
Status New
Detection Date 9/8/2026 9:02:14 AM
Method requestAnimationFrame in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, at line 5391, calls an obsolete API, render. This has been
deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 5391 5391
Object render render
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method requestAnimationFrame(() => {
....
5391. ReactDOM.render(
React Deprecated\Path 46:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=275
Status New
Detection Date 9/8/2026 9:02:14 AM
Method = in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, at line 5558, calls an obsolete API, unmountComponentAtNode.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
PAGE 53 OF 201
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 5558 5558
Object unmountComponentAtNode unmountComponentAtNode
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private unmountCustomDateFilter = () => {
....
5558. ReactDOM.unmountComponentAtNode(this.dateFilterContainer);
React Deprecated\Path 47:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=276
Status New
Detection Date 9/8/2026 9:02:14 AM
Method requestAnimationFrame in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, at line 5576, calls an obsolete API, render. This has been
deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 5576 5576
Object render render
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method requestAnimationFrame(() => {
....
5576. ReactDOM.render(this.renderDateFilterElement(), container);
React Deprecated\Path 48:
Severity Low
Result State To Verify
PAGE 54 OF 201
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=277
Status New
Detection Date 9/8/2026 9:02:14 AM
Method renderSocialComponentInto in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx, at line 7925, calls an obsolete API, render. This has been
deprecated, and should not be used in a modern codebase.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 7925 7925
Object render render
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private renderSocialComponentInto(containerId: string, item: any): void {
....
7925. ReactDOM.render(
React Deprecated\Path 49:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=278
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/DahcNetwaysD
ynamicListingWebPart.ts, at line 348, calls an obsolete API, render. This has been deprecated,
and should not be used in a modern codebase.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/
DahcNetwaysDynamicListingWebPart.ts
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/
DahcNetwaysDynamicListingWebPart.ts
Line 348 348
Object render render
Code Snippet
PAGE 55 OF 201
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/
DahcNetwaysDynamicListingWebPart.ts
Method public render(): void {
....
348. ReactDom.render(element, this.domElement);
React Deprecated\Path 50:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=279
Status New
Detection Date 9/8/2026 9:02:14 AM
Method render in DAHC New
Design/dynamiclisting/src/webparts/dynamiclisting/DynamiclistingWebPart.ts, at line 130, calls
an obsolete API, render. This has been deprecated, and should not be used in a
modern codebase.
Source Destination
File DAHC New
Design/dynamiclisting/src/webparts/dyn
amiclisting/DynamiclistingWebPart.ts
DAHC New
Design/dynamiclisting/src/webparts/dyn
amiclisting/DynamiclistingWebPart.ts
Line 130 130
Object render render
Code Snippet
File Name DAHC New
Design/dynamiclisting/src/webparts/dynamiclisting/DynamiclistingWebPart.ts
Method public render(): void {
....
130. ReactDom.render(element, this.domElement);
Client JQuery Deprecated Symbols
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Client JQuery Deprecated Symbols Version:8
Categories
OWASP Top 10 2013: A9-Using Components with Known Vulnerabilities
OWASP Top 10 2017: A9-Using Components with Known Vulnerabilities
OWASP ASVS: V01 Architecture, Design and Threat Modeling
OWASP Top 10 2021: A6-Vulnerable and Outdated Components
ASA Premium: ASA Premium
OWASP Top 10 2025: A03-Software Supply Chain Failures
Description
Client JQuery Deprecated Symbols\Path 1:
Severity Low
Result State To Verify
PAGE 56 OF 201
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=27
Status New
Detection Date 9/8/2026 9:01:56 AM
Method !this.isNumeric in Assets/JS/owl.carousel.min.js, at line 335, calls an obsolete API,
isNumeric. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 335 335
Object isNumeric isNumeric
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method return !this.isNumeric(a) || c < 1 ? a = d : (a < 0 || a >= c + e) && (a = ((a - e
/ 2) % c + c) % c + e / 2), a
....
335. return !this.isNumeric(a) || c < 1 ? a = d : (a < 0 || a >= c + e)
&& (a = ((a - e / 2) % c + c) % c + e / 2), a
Client JQuery Deprecated Symbols\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=28
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 827, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 827 827
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.play = function(c, d) {
....
827. this._core.is("rotating") || this._core.enter("rotating"), c = c
|| this._core.settings.autoplayTimeout, e = Math.min(this._time %
(this._timeout || c), c), this._paused ? (this._time = this.read(),
this._paused = !1) : b.clearTimeout(this._call), this._time +=
this.read() % c - e, this._timeout = c, this._call =
b.setTimeout(a.proxy(this._next, this, d), c - e)
Client JQuery Deprecated Symbols\Path 3:
Severity Low
PAGE 57 OF 201
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=29
Status New
Detection Date 9/8/2026 9:01:56 AM
Method && in Assets/JS/owl.carousel.min.js, at line 480, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 480 480
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method } else b.type === e.Type.State && (this._states.tags[b.name] ?
this._states.tags[b.name] = this._states.tags[b.name].concat(b.tags) :
this._states.tags[b.name] = b.tags, this._states.tags[b.name] =
a.grep(this._states.tags[b.name], a.proxy(function(c, d) {
....
480. } else b.type === e.Type.State && (this._states.tags[b.name] ?
this._states.tags[b.name] = this._states.tags[b.name].concat(b.tags) :
this._states.tags[b.name] = b.tags, this._states.tags[b.name] =
a.grep(this._states.tags[b.name], a.proxy(function(c, d) {
Client JQuery Deprecated Symbols\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=30
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 484, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 484 484
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.suppress = function(b) {
....
484. a.each(b, a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 5:
PAGE 58 OF 201
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=31
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 488, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 488 488
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.release = function(b) {
....
488. a.each(b, a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=32
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 932, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 932 932
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.current = function() {
....
932. return a.grep(this._pages, a.proxy(function(a, c) {
Client JQuery Deprecated Symbols\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=33
Status New
PAGE 59 OF 201
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 545, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 545 545
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
545. "initialized.owl.carousel change.owl.carousel
resized.owl.carousel": a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=34
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.proxy in Assets/JS/owl.carousel.min.js, at line 552, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 552 552
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method "initialized.owl.carousel change.owl.carousel resized.owl.carousel":
a.proxy(function(b) {
....
552. i = a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=35
Status New
Detection Date 9/8/2026 9:01:56 AM
PAGE 60 OF 201
Method function in Assets/JS/owl.carousel.min.js, at line 369, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 369 369
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.coordinates = function(b) {
....
369. return b === d ? a.map(this._coordinates, a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=36
Status New
Detection Date 9/8/2026 9:01:56 AM
Method || in Assets/JS/owl.carousel.min.js, at line 513, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 513 513
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method f || (f = new e(this, "object" == typeof b && b), d.data("owl.carousel", f),
a.each(["next", "prev", "to", "destroy", "refresh", "replace", "add", "remove"],
function(b, c) {
....
513. }), f.$element.on(c + ".owl.carousel.core", a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=37
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 240, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
PAGE 61 OF 201
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 240 240
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.update = function() {
....
240. for (var b = 0, c = this._pipe.length, d = a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=38
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.inArray in Assets/JS/owl.carousel.min.js, at line 566, calls an obsolete API, proxy.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 566 566
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method !e || a.inArray(d.get(0), this._loaded) > -1 || (e.each(a.proxy(function(c, d) {
....
566. !e || a.inArray(d.get(0), this._loaded) > -1 ||
(e.each(a.proxy(function(c, d) {
Client JQuery Deprecated Symbols\Path 13:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=39
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.inArray in Assets/JS/owl.carousel.min.js, at line 572, calls an obsolete API, proxy.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
PAGE 62 OF 201
Line 572 572
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method !e || a.inArray(d.get(0), this._loaded) > -1 || (e.each(a.proxy(function(c, d) {
....
572. }, "lazy"), f.is("img") ? f.one("load.owl.lazy",
a.proxy(function() {
Client JQuery Deprecated Symbols\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=40
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.inArray in Assets/JS/owl.carousel.min.js, at line 577, calls an obsolete API, proxy.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 577 577
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method !e || a.inArray(d.get(0), this._loaded) > -1 || (e.each(a.proxy(function(c, d) {
....
577. }, this)).attr("src", g) : f.is("source") ? f.one("load.owl.lazy",
a.proxy(function() {
Client JQuery Deprecated Symbols\Path 15:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=41
Status New
Detection Date 9/8/2026 9:01:56 AM
Method this)).attr in Assets/JS/owl.carousel.min.js, at line 582, calls an obsolete API, proxy.
This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 582 582
Object proxy proxy
PAGE 63 OF 201
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, this)).attr("srcset", g) : (e = new Image, e.onload = a.proxy(function() {
....
582. }, this)).attr("srcset", g) : (e = new Image, e.onload =
a.proxy(function() {
Client JQuery Deprecated Symbols\Path 16:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=42
Status New
Detection Date 9/8/2026 9:01:56 AM
Method e in Assets/JS/owl.carousel.min.js, at line 24, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 24 24
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method function e(b, c) {
....
24. }, a.each(["onResize", "onThrottledResize"], a.proxy(function(b, c)
{
Client JQuery Deprecated Symbols\Path 17:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=43
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 259, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 259 259
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
PAGE 64 OF 201
Method }, e.prototype.registerEventHandlers = function() {
....
259. a.support.transition && this.$stage.on(a.support.transition.end +
".owl.core", a.proxy(this.onTransitionEnd, this)), !1 !==
this.settings.responsive && this.on(b, "resize",
this._handlers.onThrottledResize), this.settings.mouseDrag &&
(this.$element.addClass(this.options.dragClass),
this.$stage.on("mousedown.owl.core", a.proxy(this.onDragStart, this)),
this.$stage.on("dragstart.owl.core selectstart.owl.core", function() {
Client JQuery Deprecated Symbols\Path 18:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=44
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.each in Assets/JS/owl.carousel.min.js, at line 25, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 25 25
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, a.each(["onResize", "onThrottledResize"], a.proxy(function(b, c) {
....
25. this._handlers[c] = a.proxy(this[c], this)
Client JQuery Deprecated Symbols\Path 19:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=45
Status New
Detection Date 9/8/2026 9:01:56 AM
Method e in Assets/JS/owl.carousel.min.js, at line 26, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 26 26
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
PAGE 65 OF 201
Method function e(b, c) {
....
26. }, this)), a.each(e.Plugins, a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 20:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=46
Status New
Detection Date 9/8/2026 9:01:56 AM
Method this.$stage.on in Assets/JS/owl.carousel.min.js, at line 259, calls an obsolete API,
proxy. This has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 259 259
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method ...t.addClass(this.options.dragClass), this.$stage.on("mousedown.owl.core",
a.proxy(this.onDragStart, this)), this.$stage.on("drags...
....
259. ...t.addClass(this.options.dragClass),
this.$stage.on("mousedown.owl.core", a.proxy(this.onDragStart, this)),
this.$stage.on("drags...
Client JQuery Deprecated Symbols\Path 21:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=47
Status New
Detection Date 9/8/2026 9:01:56 AM
Method e in Assets/JS/owl.carousel.min.js, at line 28, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 28 28
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method function e(b, c) {
PAGE 66 OF 201
....
28. }, this)), a.each(e.Workers, a.proxy(function(b, c) {
Client JQuery Deprecated Symbols\Path 22:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=48
Status New
Detection Date 9/8/2026 9:01:56 AM
Method && in Assets/JS/owl.carousel.min.js, at line 261, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 261 261
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method })), this.settings.touchDrag && (this.$stage.on("touchstart.owl.core",
a.proxy(this.onDragStart, this)), this.$stage.on("touchcancel.owl.core",
a.proxy(this.onDragEnd, this)))
....
261. })), this.settings.touchDrag &&
(this.$stage.on("touchstart.owl.core", a.proxy(this.onDragStart, this)),
this.$stage.on("touchcancel.owl.core", a.proxy(this.onDragEnd, this)))
Client JQuery Deprecated Symbols\Path 23:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=49
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 601, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 601 601
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
PAGE 67 OF 201
....
601. "initialized.owl.carousel refreshed.owl.carousel":
a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 24:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=50
Status New
Detection Date 9/8/2026 9:01:56 AM
Method && in Assets/JS/owl.carousel.min.js, at line 261, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 261 261
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method })), this.settings.touchDrag && (this.$stage.on("touchstart.owl.core",
a.proxy(this.onDragStart, this)), this.$stage.on("touchcancel.owl.core",
a.proxy(this.onDragEnd, this)))
....
261. })), this.settings.touchDrag &&
(this.$stage.on("touchstart.owl.core", a.proxy(this.onDragStart, this)),
this.$stage.on("touchcancel.owl.core", a.proxy(this.onDragEnd, this)))
Client JQuery Deprecated Symbols\Path 25:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=51
Status New
Detection Date 9/8/2026 9:01:56 AM
Method a.each in Assets/JS/owl.carousel.min.js, at line 31, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 31 31
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, this)), a.each(e.Workers, a.proxy(function(b, c) {
PAGE 68 OF 201
....
31. run: a.proxy(c.run, this)
Client JQuery Deprecated Symbols\Path 26:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=52
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 604, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 604 604
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
604. "changed.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 27:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=53
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 607, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 607 607
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
607. "loaded.owl.lazy": a.proxy(function(a) {
PAGE 69 OF 201
Client JQuery Deprecated Symbols\Path 28:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=54
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 642, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 642 642
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
642. "initialized.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 29:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=55
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 951, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 951 951
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
951. "initialized.owl.carousel": a.proxy(function(c) {
Client JQuery Deprecated Symbols\Path 30:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=56
PAGE 70 OF 201
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 649, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 649 649
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
649. "resize.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 31:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=57
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 954, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 954 954
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
954. "prepared.owl.carousel": a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 32:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=58
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 396, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
PAGE 71 OF 201
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 396 396
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.replace = function(b) {
....
396. }).each(a.proxy(function(a, b) {
Client JQuery Deprecated Symbols\Path 33:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=59
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 652, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 652 652
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
652. "refreshed.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 34:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=60
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 961, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 961 961
PAGE 72 OF 201
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
961. "changed.owl.carousel": a.proxy(function(c) {
Client JQuery Deprecated Symbols\Path 35:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=61
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 655, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 655 655
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
655. "changed.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 36:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=62
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 658, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 658 658
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
PAGE 73 OF 201
Method var e = function(b) {
....
658. "prepared.owl.carousel": a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 37:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=63
Status New
Detection Date 9/8/2026 9:01:56 AM
Method && in Assets/JS/owl.carousel.min.js, at line 270, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 270 270
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method 3 !== b.which && (a.support.transform ? (d =
this.$stage.css("transform").replace(/.*\(|\)| /g, "").split(","), d = {
....
270. }), this.is("animating") && (a.support.transform ?
this.animate(d.x) : this.$stage.stop(), this.invalidate("position")),
this.$element.toggleClass(this.options.grabClass, "mousedown" ===
b.type), this.speed(0), this._drag.time = (new Date).getTime(),
this._drag.target = a(b.target), this._drag.stage.start = d,
this._drag.stage.current = d, this._drag.pointer = this.pointer(b),
a(c).on("mouseup.owl.core touchend.owl.core", a.proxy(this.onDragEnd,
this)), a(c).one("mousemove.owl.core touchmove.owl.core",
a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 38:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=64
Status New
Detection Date 9/8/2026 9:01:56 AM
Method && in Assets/JS/owl.carousel.min.js, at line 270, calls an obsolete API, proxy. This has
been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 270 270
Object proxy proxy
PAGE 74 OF 201
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method 3 !== b.which && (a.support.transform ? (d =
this.$stage.css("transform").replace(/.*\(|\)| /g, "").split(","), d = {
....
270. }), this.is("animating") && (a.support.transform ?
this.animate(d.x) : this.$stage.stop(), this.invalidate("position")),
this.$element.toggleClass(this.options.grabClass, "mousedown" ===
b.type), this.speed(0), this._drag.time = (new Date).getTime(),
this._drag.target = a(b.target), this._drag.stage.start = d,
this._drag.stage.current = d, this._drag.pointer = this.pointer(b),
a(c).on("mouseup.owl.core touchend.owl.core", a.proxy(this.onDragEnd,
this)), a(c).one("mousemove.owl.core touchmove.owl.core",
a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 39:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=65
Status New
Detection Date 9/8/2026 9:01:56 AM
Method this.is in Assets/JS/owl.carousel.min.js, at line 272, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 272 272
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method ... && (a.support.transform ? thisproxyate(d.x) : this.$stage.stop(),
this.invalidate("position")), this.$element....
....
272. a(c).on("mousemove.owl.core touchmove.owl.core",
a.proxy(this.onDragMove, this)), Math.abs(d.x) < Math.abs(d.y) &&
this.is("valid") || (b.preventDefault(), this.enter("dragging"),
this.trigger("drag"))
Client JQuery Deprecated Symbols\Path 40:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=66
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 971, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
PAGE 75 OF 201
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 971 971
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(c) {
....
971. }, this._core.options = a.extend({}, e.Defaults,
this._core.options), this.$element.on(this._handlers),
a(b).on("hashchange.owl.navigation", a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 41:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=67
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 664, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 664 664
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
664. }, this._core.options = a.extend({}, e.Defaults,
this._core.options), this._core.$element.on(this._handlers),
this._core.$element.on("click.owl.video", ".owl-video-play-icon",
a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 42:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=68
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 847, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
PAGE 76 OF 201
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 847 847
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
847. "prepared.owl.carousel": a.proxy(function(b) {
Client JQuery Deprecated Symbols\Path 43:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=69
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 850, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 850 850
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
850. "added.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 44:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=70
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 853, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 853 853
PAGE 77 OF 201
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
853. "remove.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 45:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=71
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 417, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 417 417
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method }, e.prototype.preloadAutoWidthImages = function(b) {
....
417. b.each(a.proxy(function(b, c) {
Client JQuery Deprecated Symbols\Path 46:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=72
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 856, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 856 856
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
PAGE 78 OF 201
Method var e = function(b) {
....
856. "changed.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 47:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=73
Status New
Detection Date 9/8/2026 9:01:56 AM
Method b.each in Assets/JS/owl.carousel.min.js, at line 418, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 418 418
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method b.each(a.proxy(function(b, c) {
....
418. this.enter("pre-loading"), c = a(c), a(new Image).one("load",
a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 48:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=74
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 859, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 859 859
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
PAGE 79 OF 201
....
859. "initialized.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 49:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=75
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 751, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 751 751
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
751. "change.owl.carousel": a.proxy(function(a) {
Client JQuery Deprecated Symbols\Path 50:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=76
Status New
Detection Date 9/8/2026 9:01:56 AM
Method function in Assets/JS/owl.carousel.min.js, at line 862, calls an obsolete API, proxy. This
has been deprecated, and should not be used in a modern codebase.
Source Destination
File Assets/JS/owl.carousel.min.js Assets/JS/owl.carousel.min.js
Line 862 862
Object proxy proxy
Code Snippet
File Name Assets/JS/owl.carousel.min.js
Method var e = function(b) {
....
862. "refreshed.owl.carousel": a.proxy(function(a) {
PAGE 80 OF 201
Client Potential DOM Open Redirect
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Client Potential DOM Open Redirect Version:5
Categories
OWASP Top 10 2013: A10-Unvalidated Redirects and Forwards
FISMA 2014: System And Information Integrity
NIST SP 800-53: SI-10 Information Input Validation (P1)
OWASP Top 10 2010: A10-Unvalidated Redirects and Forwards
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A1-Broken Access Control
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002560 - CAT I The application must not be subject to input handling
vulnerabilities.
OWASP Top 10 2025: A01-Broken Access Control
Description
Client Potential DOM Open Redirect\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=100
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1706 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 5768, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1706 5768
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1706. var selectedItemId = ele.getAttribute("data-item-id") ?? "0";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method PreviewBTN.addEventListener('click', () => {
PAGE 81 OF 201
....
5768.
window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSour
ce}${selectedLink?.link}${itemId}`, '_blank');
Client Potential DOM Open Redirect\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=101
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1708 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 5768, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1708 5768
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1708. var selectedItemSource = ele.getAttribute("data-item-source") ??
"";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method PreviewBTN.addEventListener('click', () => {
....
5768.
window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSour
ce}${selectedLink?.link}${itemId}`, '_blank');
Client Potential DOM Open Redirect\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=102
Status New
PAGE 82 OF 201
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1720 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 2429, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1720 2429
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1720. var selectedItemId = ele.getAttribute("data-item-id") ?? "0";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method PreviewBTN.addEventListener('click', () => {
....
2429.
window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSour
ce}${selectedLink?.link}${itemId}`, '_blank');
Client Potential DOM Open Redirect\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=103
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1722 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 2429, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1722 2429
PAGE 83 OF 201
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1722. var selectedItemSource = ele.getAttribute("data-item-source") ??
"";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method PreviewBTN.addEventListener('click', () => {
....
2429.
window.open(`${this.props.context.pageContext.web.absoluteUrl}${itemSour
ce}${selectedLink?.link}${itemId}`, '_blank');
Client Potential DOM Open Redirect\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=104
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 295 is used as a destination URL by open in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 282, potentially allowing attackers to perform an open
redirection.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 295 282
Object getAttribute open
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private onLocationInteractionClick = (ev: MouseEvent): void => {
PAGE 84 OF 201
....
295. const href = String(locationTrigger.getAttribute('data-locationmap-
pin') || '').trim();
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private openLocationMapPin = (rawHref: string): void => {
....
282. window.open(href, '_blank', 'noopener,noreferrer');
Client Potential DOM Open Redirect\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=105
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 326 is used as a destination URL by open in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 282, potentially allowing attackers to perform an open
redirection.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 326 282
Object getAttribute open
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private onLocationInteractionKeyDown = (ev: KeyboardEvent): void => {
....
326. const href = String(locationTrigger.getAttribute('data-locationmap-
pin') || '').trim();
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
PAGE 85 OF 201
Method private openLocationMapPin = (rawHref: string): void => {
....
282. window.open(href, '_blank', 'noopener,noreferrer');
Client Potential DOM Open Redirect\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=106
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 295 is used as a destination URL by open in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 284, potentially allowing attackers to perform an open
redirection.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 295 284
Object getAttribute open
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private onLocationInteractionClick = (ev: MouseEvent): void => {
....
295. const href = String(locationTrigger.getAttribute('data-locationmap-
pin') || '').trim();
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private openLocationMapPin = (rawHref: string): void => {
....
284. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 8:
Severity Low
Result State To Verify
PAGE 86 OF 201
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=107
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 326 is used as a destination URL by open in DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx at line 284, potentially allowing attackers to perform an open
redirection.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 326 284
Object getAttribute open
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private onLocationInteractionKeyDown = (ev: KeyboardEvent): void => {
....
326. const href = String(locationTrigger.getAttribute('data-locationmap-
pin') || '').trim();
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private openLocationMapPin = (rawHref: string): void => {
....
284. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=108
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3618 is used as a destination URL by open in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3605, potentially allowing attackers to perform an open redirection.
PAGE 87 OF 201
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
Line 3618 3605
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const handleLocationClick = (event: MouseEvent): void => {
....
3618. const href = String(trigger.getAttribute('data-location-map-pin')
|| '').trim();
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const openLocationMapPin = (rawHref: string): void => {
....
3605. window.open(href, '_blank', 'noopener,noreferrer');
Client Potential DOM Open Redirect\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=109
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3634 is used as a destination URL by open in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3605, potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
Line 3634 3605
Object getAttribute open
Code Snippet
PAGE 88 OF 201
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const handleLocationKeyDown = (event: KeyboardEvent): void => {
....
3634. const href = String(trigger.getAttribute('data-location-map-pin')
|| '').trim();
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const openLocationMapPin = (rawHref: string): void => {
....
3605. window.open(href, '_blank', 'noopener,noreferrer');
Client Potential DOM Open Redirect\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=110
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3618 is used as a destination URL by open in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3607, potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
Line 3618 3607
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const handleLocationClick = (event: MouseEvent): void => {
....
3618. const href = String(trigger.getAttribute('data-location-map-pin')
|| '').trim();
PAGE 89 OF 201
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const openLocationMapPin = (rawHref: string): void => {
....
3607. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=111
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3634 is used as a destination URL by open in DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItemsDetails.tsx at
line 3607, potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
DAHC New Design/DAHCGenericItemsDetails/
src/webparts/generi
cItemsDetails/components/GenericItems
Details.tsx
Line 3634 3607
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const handleLocationKeyDown = (event: KeyboardEvent): void => {
....
3634. const href = String(trigger.getAttribute('data-location-map-pin')
|| '').trim();
File Name DAHC New Design/DAHCGenericItemsDetails/
src/webparts/genericItemsDetails/components/GenericItems
Details.tsx
Method const openLocationMapPin = (rawHref: string): void => {
....
3607. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 13:
Severity Low
PAGE 90 OF 201
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=112
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHCSiteMap/
src/webparts/dahcSiteMap/components/services/HeaderMenuService.ts at line 540 is
used as a destination URL by replace in DAHCSiteMap/
src/webparts/dahcSiteMap/components/services/HeaderMenuService.ts at line 274,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHCSiteMap/
src/webparts/dahcSiteMap/com
ponents/services/HeaderMenuService.ts
DAHCSiteMap/
src/webparts/dahcSiteMap/com
ponents/services/HeaderMenuService.ts
Line 540 274
Object getAttribute replace
Code Snippet
File Name DAHCSiteMap/
src/webparts/dahcSiteMap/components/services/HeaderMenuService.ts
Method item.addEventListener('click', (e) => {
....
540. const subChildrenData = item.getAttribute('data-sub-children');
File Name DAHCSiteMap/
src/webparts/dahcSiteMap/components/services/HeaderMenuService.ts
Method function escapeHtml(text: string): string {
....
274. .replace(/</g, '&lt;')
Client Potential DOM Open Redirect\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=113
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute
in Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/HeaderM
enuService.ts at line 938 is used as a destination URL by replace in
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/HeaderMen
uService.ts at line 312, potentially allowing attackers to perform an open redirection.
Source Destination
File Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
PAGE 91 OF 201
es/HeaderMenuService.ts es/HeaderMenuService.ts
Line 938 312
Object getAttribute replace
Code Snippet
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Method item.addEventListener('click', (e) => {
....
938. const subChildrenData = item.getAttribute('data-sub-children');
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Method function escapeHtml(text: string): string {
....
312. .replace(/</g, '&lt;')
Client Potential DOM Open Redirect\Path 15:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=114
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute
in Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/HeaderM
enuService.ts at line 862 is used as a destination URL by replace in
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/HeaderMen
uService.ts at line 312, potentially allowing attackers to perform an open redirection.
Source Destination
File Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Line 862 312
Object getAttribute replace
Code Snippet
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Method item.addEventListener('mouseenter', () => {
....
862. const subChildrenData = item.getAttribute('data-sub-children');
PAGE 92 OF 201
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/HeaderMenuService.ts
Method function escapeHtml(text: string): string {
....
312. .replace(/</g, '&lt;')
Client Potential DOM Open Redirect\Path 16:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=115
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute
in Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/HeaderMenuService
.ts at line 962 is used as a destination URL by replace in
Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/HeaderMenuService.ts
at line 315, potentially allowing attackers to perform an open redirection.
Source Destination
File Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/Header
MenuService.ts
Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/Header
MenuService.ts
Line 962 315
Object getAttribute replace
Code Snippet
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/Header
MenuService.ts
Method item.addEventListener('click', (e) => {
....
962. const subChildrenData = item.getAttribute('data-sub-children');
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/Header
MenuService.ts
Method function escapeHtml(text: string): string {
....
315. .replace(/</g, '&lt;')
Client Potential DOM Open Redirect\Path 17:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=116
Status New
PAGE 93 OF 201
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute
in Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/HeaderMenuService
.ts at line 886 is used as a destination URL by replace in
Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/HeaderMenuService.ts
at line 315, potentially allowing attackers to perform an open redirection.
Source Destination
File Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/Header
MenuService.ts
Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/Header
MenuService.ts
Line 886 315
Object getAttribute replace
Code Snippet
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/Header
MenuService.ts
Method item.addEventListener('mouseenter', () => {
....
886. const subChildrenData = item.getAttribute('data-sub-children');
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/Header
MenuService.ts
Method function escapeHtml(text: string): string {
....
315. .replace(/</g, '&lt;')
Client Potential DOM Open Redirect\Path 18:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=117
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1721 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 2251, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1721 2251
Object getAttribute open
PAGE 94 OF 201
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1721. var selectedItemtype = ele.getAttribute("data-item-type") ?? "";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method btn.addEventListener('click', () => {
....
2251. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 19:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=118
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1722 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 2251, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1722 2251
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1722. var selectedItemSource = ele.getAttribute("data-item-source") ??
"";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method btn.addEventListener('click', () => {
PAGE 95 OF 201
....
2251. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 20:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=119
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1707 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 5655, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1707 5655
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1707. var selectedItemtype = ele.getAttribute("data-item-type") ??
null;
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method btn.addEventListener('click', () => {
....
5655. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 21:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=120
Status New
Detection Date 9/8/2026 9:01:58 AM
PAGE 96 OF 201
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 1708 is used as a
destination URL by open in DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx at line 5655, potentially
allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 1708 5655
Object getAttribute open
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method ele.addEventListener('click', (e) => {
....
1708. var selectedItemSource = ele.getAttribute("data-item-source") ??
"";
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method btn.addEventListener('click', () => {
....
5655. window.open(href, '_blank');
Client Potential DOM Open Redirect\Path 22:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=121
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3258 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3258 5336
Object getAttribute replace
PAGE 97 OF 201
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3258. element.getAttribute('data-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 23:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=122
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3259 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3259 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3259. element.getAttribute('data-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
PAGE 98 OF 201
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 24:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=123
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3260 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3260 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3260. element.getAttribute('data-modal-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 25:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=124
Status New
Detection Date 9/8/2026 9:01:58 AM
PAGE 99 OF 201
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3261 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3261 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3261. element.getAttribute('data-delete-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 26:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=125
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3262 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3262 5336
Object getAttribute replace
PAGE 100 OF 201
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3262. element.getAttribute('data-crud-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 27:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=126
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3263 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3263 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3263. element.closest('[data-item-id]')?.getAttribute('data-item-id')
||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
PAGE 101 OF 201
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 28:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=127
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3264 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3264 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3264. element.closest('[data-modal-item-id]')?.getAttribute('datamodal-
item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 29:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=128
Status New
Detection Date 9/8/2026 9:01:58 AM
PAGE 102 OF 201
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3265 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3265 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3265. element.closest('[data-delete-item-id]')?.getAttribute('datadelete-
item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 30:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=129
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3266 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3266 5336
Object getAttribute replace
PAGE 103 OF 201
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3266. element.closest('[data-crud-item-id]')?.getAttribute('data-cruditem-
id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 31:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=130
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3267 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5336,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3267 5336
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3267. element.closest('tr')?.getAttribute('data-item-id');
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
PAGE 104 OF 201
Method private checkEnglishTemplateRequired(template: string): boolean {
....
5336. const hasTextContent = template ? template.replace(/<[^>]*>?/gm,
'').replace(/&nbsp;/g, '').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 32:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=131
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3258 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3258 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3258. element.getAttribute('data-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 33:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=132
PAGE 105 OF 201
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3259 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3259 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3259. element.getAttribute('data-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 34:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=133
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3260 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
PAGE 106 OF 201
d/components/DynamicModalService.ts d/components/DynamicModalService.ts
Line 3260 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3260. element.getAttribute('data-modal-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 35:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=134
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3261 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3261 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
PAGE 107 OF 201
....
3261. element.getAttribute('data-delete-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 36:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=135
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3262 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3262 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3262. element.getAttribute('data-crud-item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
PAGE 108 OF 201
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 37:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=136
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3263 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3263 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3263. element.closest('[data-item-id]')?.getAttribute('data-item-id')
||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 38:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=137
PAGE 109 OF 201
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3264 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3264 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3264. element.closest('[data-modal-item-id]')?.getAttribute('datamodal-
item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 39:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=138
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3265 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
PAGE 110 OF 201
d/components/DynamicModalService.ts d/components/DynamicModalService.ts
Line 3265 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3265. element.closest('[data-delete-item-id]')?.getAttribute('datadelete-
item-id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 40:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=139
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3266 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3266 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
PAGE 111 OF 201
....
3266. element.closest('[data-crud-item-id]')?.getAttribute('data-cruditem-
id') ||
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Client Potential DOM Open Redirect\Path 41:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=140
Status New
Detection Date 9/8/2026 9:01:58 AM
The potentially tainted value provided by getAttribute in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 3267 is
used as a destination URL by replace in DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts at line 5348,
potentially allowing attackers to perform an open redirection.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 3267 5348
Object getAttribute replace
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private getItemIdFromElement(element: Element): number | null {
....
3267. element.closest('tr')?.getAttribute('data-item-id');
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private PrepareEmailBody(template: string, ArabicTemplate: string,
departmentText: string): string {
PAGE 112 OF 201
....
5348. const hasTextContent = ArabicTemplate ?
ArabicTemplate.replace(/<[^>]*>?/gm, '').replace(/&nbsp;/g,
'').trim().length > 0 : false;
Privacy Violation in Logs
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Privacy Violation in Logs Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V08 Data Protection
OWASP Top 10 2021: A1-Broken Access Control
SANS top 25: SANS top 25
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A09-Security Logging and Alerting Failures
Description
Privacy Violation in Logs\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=149
Status New
Detection Date 9/8/2026 9:02:02 AM
Method .then at line 139 of Assets/JS/faq-support-contact-script.js writes the PII from log to
the log. This may result in a Privacy Violation.
Source Destination
File Assets/JS/faq-support-contact-script.js Assets/JS/faq-support-contact-script.js
Line 139 139
Object email log
Code Snippet
File Name Assets/JS/faq-support-contact-script.js
Method .then(function(data) {
....
139. console.log('FAQ support contact loaded successfully:', { email:
email, phone: phone, isArabic: isArabic });
Privacy Violation in Logs\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=150
Status New
Detection Date 9/8/2026 9:02:02 AM
PAGE 113 OF 201
Method .then at line 139 of Assets/JS/faq-support-contact-script.js writes the PII from log to
the log. This may result in a Privacy Violation.
Source Destination
File Assets/JS/faq-support-contact-script.js Assets/JS/faq-support-contact-script.js
Line 139 139
Object phone log
Code Snippet
File Name Assets/JS/faq-support-contact-script.js
Method .then(function(data) {
....
139. console.log('FAQ support contact loaded successfully:', { email:
email, phone: phone, isArabic: isArabic });
Privacy Violation in Logs\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=151
Status New
Detection Date 9/8/2026 9:02:02 AM
Method componentDidMount at line 216 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx writes the PII from
log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 216 216
Object email log
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method public async componentDidMount() {
....
216. console.log('Email >>>>', email)
Privacy Violation in Logs\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=152
Status New
Detection Date 9/8/2026 9:02:02 AM
PAGE 114 OF 201
Method componentDidMount at line 745 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 745 745
Object email log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method public async componentDidMount(): Promise<void> {
....
745. console.log(`[componentDidMount] Current logged-in user:
${email}`);
Privacy Violation in Logs\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=153
Status New
Detection Date 9/8/2026 9:02:02 AM
Method logLibraryPermissionDiagnostics at line 7235 of DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx writes the PII from error
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/co
mponents/DahcStatictics.tsx
Line 7242 7235
Object email error
Code Snippet
File Name DAHC New Design/DAHCStatistics/
src/webparts/dahcStatictics/components/DahcStatictics.tsx
Method private async logLibraryPermissionDiagnostics(listTitleCandidates: string[]):
Promise<void> {
....
7242. email: String(currentUser?.Email || ''),
....
7235. console.error('[DynamicModalService] Library permission
diagnostic', {
PAGE 115 OF 201
Privacy Violation in Logs\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=154
Status New
Detection Date 9/8/2026 9:02:02 AM
Method logLibraryPermissionDiagnostics at line 11371 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts writes the PII
from error to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/DynamicModalService.ts
Line 11378 11371
Object email error
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/DynamicModalService.ts
Method private async logLibraryPermissionDiagnostics(listTitleCandidates: string[]):
Promise<void> {
....
11378. email: String(currentUser?.Email || ''),
....
11371. console.error('[DynamicModalService] Library permission
diagnostic', {
Privacy Violation in Logs\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=155
Status New
Detection Date 9/8/2026 9:02:02 AM
Method ensureUserSettingsRecord at line 294 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 762 294
Object email log
Code Snippet
PAGE 116 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method public async componentDidMount(): Promise<void> {
....
762. await this.ensureUserSettingsRecord(targetSP, employeeNumber,
email);
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber:
string, userEmail: string): Promise<void> {
....
294. console.log(`[ensureUserSettingsRecord] No record found. Creating
new default record for: ${employeeNumber} (${userEmail})`);
Privacy Violation in Logs\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=156
Status New
Detection Date 9/8/2026 9:02:02 AM
Method ensureUserSettingsRecord at line 294 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 294
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
PAGE 117 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber:
string, userEmail: string): Promise<void> {
....
294. console.log(`[ensureUserSettingsRecord] No record found. Creating
new default record for: ${employeeNumber} (${userEmail})`);
Privacy Violation in Logs\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=157
Status New
Detection Date 9/8/2026 9:02:02 AM
Method handleSubmit at line 466 of DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx writes the PII from log
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 460 466
Object FullName log
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method private async handleSubmit(
....
460. FullName: fullName,
....
466. console.log("Add Item :: ", addResult);
Privacy Violation in Logs\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=158
Status New
Detection Date 9/8/2026 9:02:02 AM
Method handleSubmit at line 466 of DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx writes the PII from log
to the log. This may result in a Privacy Violation.
Source Destination
PAGE 118 OF 201
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 461 466
Object Phone log
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method private async handleSubmit(
....
461. Phone: phone,
....
466. console.log("Add Item :: ", addResult);
Privacy Violation in Logs\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=159
Status New
Detection Date 9/8/2026 9:02:02 AM
Method handleSubmit at line 466 of DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx writes the PII from log
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 455 466
Object fullName log
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method private async handleSubmit(
....
455. Title: fullName || "Contact Request",
....
466. console.log("Add Item :: ", addResult);
Privacy Violation in Logs\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=160
Status New
PAGE 119 OF 201
Detection Date 9/8/2026 9:02:02 AM
Method handleSubmit at line 466 of DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx writes the PII from log
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 462 466
Object email log
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method private async handleSubmit(
....
462. Email: email,
....
466. console.log("Add Item :: ", addResult);
Privacy Violation in Logs\Path 13:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=161
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getCurrentUserEmployeeNumber at line 256 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from error to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 256
Object Authorization error
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
PAGE 120 OF 201
....
250. Authorization: token,
....
256. console.error('[getCurrentUserEmployeeNumber] Failed to fetch GRP
profile, status:', res.status);
Privacy Violation in Logs\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=162
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getApiData at line 331 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from warn to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 331
Object Authorization warn
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
....
326. Authorization: token,
....
331. console.warn('[getApiData] API returned status:', res.status, 'for
URL:', url);
Privacy Violation in Logs\Path 15:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=163
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getCurrentUserEmployeeNumber at line 261 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
PAGE 121 OF 201
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 261
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
....
261. console.log('[getCurrentUserEmployeeNumber] API Response:', data);
Privacy Violation in Logs\Path 16:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=164
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getApiData at line 351 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from warn to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 351
Object Authorization warn
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
....
326. Authorization: token,
....
351. console.warn('[getApiData] Unexpected response format:',
responseData);
PAGE 122 OF 201
Privacy Violation in Logs\Path 17:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=165
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getToken at line 216 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from error to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 200 216
Object client_secret error
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getToken(): Promise<string> {
....
200. body.append('client_secret', this.client_secret);
....
216. console.error('[getToken] Token endpoint returned status:',
res.status);
Privacy Violation in Logs\Path 18:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=166
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getToken at line 217 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from error to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 200 217
Object client_secret error
PAGE 123 OF 201
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getToken(): Promise<string> {
....
200. body.append('client_secret', this.client_secret);
....
217. console.error('[getToken] Response body:', errTxt);
Privacy Violation in Logs\Path 19:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=167
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getToken at line 224 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from error to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 200 224
Object client_secret error
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getToken(): Promise<string> {
....
200. body.append('client_secret', this.client_secret);
....
224. console.error('[getToken] Token missing from response:', data);
Privacy Violation in Logs\Path 20:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=168
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getCurrentUserEmployeeNumber at line 267 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
PAGE 124 OF 201
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 267
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
....
267. console.log('[getCurrentUserEmployeeNumber] Found employee
number:', employeeNumber);
Privacy Violation in Logs\Path 21:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=169
Status New
Detection Date 9/8/2026 9:02:02 AM
Method fetchTotalCounts at line 371 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 371
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
....
326. Authorization: token,
PAGE 125 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async fetchTotalCounts(token: string): Promise<void> {
....
371. console.log('[fetchTotalCounts] birthday totalCount:',
bdResult.totalCount, '| anniversary totalCount:', anResult.totalCount);
Privacy Violation in Logs\Path 22:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=170
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getUserId at line 365 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx writes the PII from
log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 344 365
Object email log
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
....
344. const res = await
fetch(`${this.state.baseUrl}/api/v1/fuselms/users?email=${email}`, {
....
365. console.log("✅ User ID >>>>", userId);
Privacy Violation in Logs\Path 23:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=171
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getUserId at line 365 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx writes the PII from
log to the log. This may result in a Privacy Violation.
PAGE 126 OF 201
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 346 365
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
....
346. Authorization: `${token}`,
....
365. console.log("✅ User ID >>>>", userId);
Privacy Violation in Logs\Path 24:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=172
Status New
Detection Date 9/8/2026 9:02:02 AM
Method componentDidMount at line 765 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 765
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
PAGE 127 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method public async componentDidMount(): Promise<void> {
....
765. console.log('[componentDidMount] empNum:', this._currentEmpNum, '|
settings rows:', this._settingsMap.size);
Privacy Violation in Logs\Path 25:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=173
Status New
Detection Date 9/8/2026 9:02:02 AM
Method ensureUserSettingsRecord at line 286 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
writes the PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 286
Object Authorization log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber:
string, userEmail: string): Promise<void> {
....
286. console.log(`[ensureUserSettingsRecord] Checking for existing
settings for EmployeeNumber: ${employeeNumber}`);
Privacy Violation in Logs\Path 26:
PAGE 128 OF 201
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=174
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getGRPProfile at line 172 of DAHC New
Design/MyInformation/src/webparts/myInformation/components/MyInformation.tsx writes the
PII from log to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New
Design/MyInformation/src/webparts/myI
nformation/components/MyInformation.t
sx
DAHC New
Design/MyInformation/src/webparts/myI
nformation/components/MyInformation.t
sx
Line 117 172
Object client_secret log
Code Snippet
File Name DAHC New
Design/MyInformation/src/webparts/myInformation/components/MyInformation.t
sx
Method private async getToken(): Promise<string> {
....
117. body.append("client_secret", this.state.client_secret);
File Name DAHC New
Design/MyInformation/src/webparts/myInformation/components/MyInformation.t
sx
Method private async getGRPProfile(token: string): Promise<void> {
....
172. console.log('Auth Token [MI] ,', token)
Privacy Violation in Logs\Path 27:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=175
Status New
Detection Date 9/8/2026 9:02:02 AM
Method findLatestEmployeeImageUrl at line 341 of DAHC New
Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx writes the PII from error
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New
Design/NewJoiner/src/webparts/newJoin
DAHC New
Design/NewJoiner/src/webparts/newJoin
PAGE 129 OF 201
er/components/NewJoiner.tsx er/components/NewJoiner.tsx
Line 159 341
Object Authorization error
Code Snippet
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async fetchNewJoiners(token: string): Promise<void> {
....
159. Authorization: token,
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async findLatestEmployeeImageUrl(employeeNumber: string):
Promise<string> {
....
341. console.error(`[findLatestEmployeeImageUrl] Failed to resolve
image for employee ${trimmedEmployeeNumber}:`, error);
Privacy Violation in Logs\Path 28:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=176
Status New
Detection Date 9/8/2026 9:02:02 AM
Method findLatestEmployeeImageUrl at line 341 of DAHC New
Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx writes the PII from error
to the log. This may result in a Privacy Violation.
Source Destination
File DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
Line 226 341
Object Authorization error
Code Snippet
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async fetchNewJoinersPage(token: string, page: number, pageSize:
number): Promise<{ items: INewJoinerAPIItem[]; totalCount: number }> {
....
226. Authorization: token,
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
PAGE 130 OF 201
Method private async findLatestEmployeeImageUrl(employeeNumber: string):
Promise<string> {
....
341. console.error(`[findLatestEmployeeImageUrl] Failed to resolve
image for employee ${trimmedEmployeeNumber}:`, error);
Privacy Violation in Logs\Path 29:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=177
Status New
Detection Date 9/8/2026 9:02:02 AM
Method function at line 1641 of netways-customwebpart_
templates/career/jobdetails/ar/customjs.js writes the PII from warn to the log. This
may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
Line 596 1641
Object email warn
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method async function getPageWebSiteUserIdByEmail(email) {
....
596. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method window.toggleInterestedJob = async function () {
....
1641. console.warn('[JobDetails] Interested Jobs EmployeeID changed
after create (possible flow/automation):', window.__jobInterestedDebug);
Privacy Violation in Logs\Path 30:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=178
Status New
Detection Date 9/8/2026 9:02:02 AM
Method function at line 1641 of netways-custom-webpart_templates/career/JobApply.js writes
the PII from warn to the log. This may result in a Privacy Violation.
PAGE 131 OF 201
Source Destination
File netways-customwebpart_
templates/career/JobApply.js
netways-customwebpart_
templates/career/JobApply.js
Line 596 1641
Object email warn
Code Snippet
File Name netways-custom-webpart_templates/career/JobApply.js
Method async function getPageWebSiteUserIdByEmail(email) {
....
596. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/JobApply.js
Method window.toggleInterestedJob = async function () {
....
1641. console.warn('[JobDetails] Interested Jobs EmployeeID changed
after create (possible flow/automation):', window.__jobInterestedDebug);
Privacy Violation in Logs\Path 31:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=179
Status New
Detection Date 9/8/2026 9:02:02 AM
Method function at line 1704 of netways-customwebpart_
templates/career/jobdetails/en/customjs.js writes the PII from warn to the log. This
may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
Line 638 1704
Object email warn
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method async function getPageWebSiteUserIdByEmail(email) {
....
638. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
PAGE 132 OF 201
Method window.toggleInterestedJob = async function () {
....
1704. console.warn('[JobDetails] Interested Jobs EmployeeID changed
after create (possible flow/automation):', window.__jobInterestedDebug);
Use of Insufficiently Random Values
Query Path:
JavaScript\Cx\JavaScript Server Side Vulnerabilities\Use of Insufficiently Random Values Version:5
Categories
PCI DSS v3.2.1: PCI DSS (3.2.1) - 6.5.3 - Insecure cryptographic storage
OWASP Top 10 2013: A5-Security Misconfiguration
FISMA 2014: Media Protection
NIST SP 800-53: SC-28 Protection of Information at Rest (P1)
OWASP Top 10 2017: A6-Security Misconfiguration
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V02 Authentication
OWASP Top 10 2021: A2-Cryptographic Failures
ASA Premium: ASA Premium
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002010 - CAT II The application must implement NSA-approved
cryptography to protect classified information in accordance with applicable federal laws,
Executive Orders, directives, policies, regulations, and standards.
OWASP Top 10 2025: A04-Cryptographic Failures
Description
Use of Insufficiently Random Values\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=215
Status New
Detection Date 9/8/2026 9:02:14 AM
Method cvInput.addEventListener at line 495 of Assets/JS/applyjob.js uses a weak method
random to produce random values. These values might be used as personal identifiers, session
tokens or cryptographic input; however, due to their insufficient randomness, an attacker may
be able to derive their value.
Source Destination
File Assets/JS/applyjob.js Assets/JS/applyjob.js
Line 495 495
Object random random
Code Snippet
File Name Assets/JS/applyjob.js
Method cvInput.addEventListener('change', async function () {
....
495. const newName =
`${sanitizeFilePart(user.Title)}_${user.Id}_CV_${Math.floor(Math.random(
) * 1000)}.${file.name.split('.').pop()}`;
PAGE 133 OF 201
Use of Insufficiently Random Values\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=216
Status New
Detection Date 9/8/2026 9:02:14 AM
Method function at line 147 of Assets/JS/applyjob.js uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File Assets/JS/applyjob.js Assets/JS/applyjob.js
Line 147 147
Object random random
Code Snippet
File Name Assets/JS/applyjob.js
Method window.handleFormSubmit = async function (e, isDraft = false) {
....
147. const uniqueName = `Attach_${user.Id}_${Math.floor(Math.random() *
100000)}.${ext}`;
Use of Insufficiently Random Values\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=217
Status New
Detection Date 9/8/2026 9:02:14 AM
Method cvInput.addEventListener at line 500 of netways-customwebpart_
templates/career/form_apply_job.html uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File netways-customwebpart_
templates/career/form_apply_j
ob.html
netways-customwebpart_
templates/career/form_apply_j
ob.html
Line 500 500
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/form_apply_job.html
Method cvInput.addEventListener('change', async function () {
PAGE 134 OF 201
....
500. const newName =
`${sanitizeFilePart(user.Title)}_${user.Id}_CV_${Math.floor(Math.random(
) * 1000)}.${file.name.split('.').pop()}`;
Use of Insufficiently Random Values\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=218
Status New
Detection Date 9/8/2026 9:02:14 AM
Method function at line 282 of netways-custom-webpart_templates/career/form_apply_job.html
uses a weak method random to produce random values. These values might be used as
personal identifiers, session tokens or cryptographic input; however, due to their insufficient
randomness, an attacker may be able to derive their value.
Source Destination
File netways-customwebpart_
templates/career/form_apply_j
ob.html
netways-customwebpart_
templates/career/form_apply_j
ob.html
Line 282 282
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/form_apply_job.html
Method window.handleFormSubmit = async function (e, isDraft = false) {
....
282. const uniqueName = `Attach_${user.Id}_${Math.floor(Math.random() *
100000)}.${ext}`;
Use of Insufficiently Random Values\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=219
Status New
Detection Date 9/8/2026 9:02:14 AM
Method cvInput.addEventListener at line 866 of netways-customwebpart_
templates/career/JobApply.js uses a weak method random to produce random values.
These values might be used as personal identifiers, session tokens or cryptographic input;
however, due to their insufficient randomness, an attacker may be able to derive their value.
Source Destination
File netways-customwebpart_
templates/career/JobApply.js
netways-customwebpart_
templates/career/JobApply.js
Line 866 866
Object random random
PAGE 135 OF 201
Code Snippet
File Name netways-custom-webpart_templates/career/JobApply.js
Method cvInput.addEventListener('change', async function () {
....
866. const newName =
`${sanitizeFilePart(user.Title)}_${user.Id}_CV_${Math.floor(Math.random(
) * 1000)}.${file.name.split('.').pop()}`;
Use of Insufficiently Random Values\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=220
Status New
Detection Date 9/8/2026 9:02:14 AM
Method function at line 305 of netways-custom-webpart_templates/career/JobApply.js uses a
weak method random to produce random values. These values might be used as personal
identifiers, session tokens or cryptographic input; however, due to their insufficient
randomness, an attacker may be able to derive their value.
Source Destination
File netways-customwebpart_
templates/career/JobApply.js
netways-customwebpart_
templates/career/JobApply.js
Line 305 305
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/JobApply.js
Method window.handleFormSubmit = async function (e, isDraft = false) {
....
305. const uniqueName = `Attach_${user.Id}_${Math.floor(Math.random() *
100000)}.${ext}`;
Use of Insufficiently Random Values\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=221
Status New
Detection Date 9/8/2026 9:02:14 AM
Method cvInput.addEventListener at line 866 of netways-customwebpart_
templates/career/jobdetails/ar/customjs.js uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File netways-custom- netways-customPAGE
136 OF 201
webpart_templates/career/jobdetails/ar/
customjs.js
webpart_templates/career/jobdetails/ar/
customjs.js
Line 866 866
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method cvInput.addEventListener('change', async function () {
....
866. const newName =
`${sanitizeFilePart(user.Title)}_${user.Id}_CV_${Math.floor(Math.random(
) * 1000)}.${file.name.split('.').pop()}`;
Use of Insufficiently Random Values\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=222
Status New
Detection Date 9/8/2026 9:02:14 AM
Method function at line 305 of netways-customwebpart_
templates/career/jobdetails/ar/customjs.js uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
Line 305 305
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method window.handleFormSubmit = async function (e, isDraft = false) {
....
305. const uniqueName = `Attach_${user.Id}_${Math.floor(Math.random() *
100000)}.${ext}`;
Use of Insufficiently Random Values\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=223
Status New
Detection Date 9/8/2026 9:02:14 AM
PAGE 137 OF 201
Method cvInput.addEventListener at line 908 of netways-customwebpart_
templates/career/jobdetails/en/customjs.js uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
Line 908 908
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method cvInput.addEventListener('change', async function () {
....
908. const newName =
`${sanitizeFilePart(user.Title)}_${user.Id}_CV_${Math.floor(Math.random(
) * 1000)}.${file.name.split('.').pop()}`;
Use of Insufficiently Random Values\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=224
Status New
Detection Date 9/8/2026 9:02:14 AM
Method function at line 315 of netways-customwebpart_
templates/career/jobdetails/en/customjs.js uses a weak method random to produce
random values. These values might be used as personal identifiers, session tokens or
cryptographic input; however, due to their insufficient randomness, an attacker may be able to
derive their value.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
Line 315 315
Object random random
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method window.handleFormSubmit = async function (e, isDraft = false) {
....
315. const uniqueName = `Attach_${user.Id}_${Math.floor(Math.random() *
100000)}.${ext}`;
PAGE 138 OF 201
Use of Insufficiently Random Values\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=225
Status New
Detection Date 9/8/2026 9:02:14 AM
Method processBase64ImagesInHtml at line 248 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/Base64ImageProcessor.ts uses a weak
method random to produce random values. These values might be used as personal identifiers,
session tokens or cryptographic input; however, due to their insufficient randomness, an
attacker may be able to derive their value.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/Base64ImageProcessor.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/Base64ImageProcessor.ts
Line 248 248
Object random random
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/Base64ImageProcessor.ts
Method public async processBase64ImagesInHtml(
....
248. const randomStr = Math.random().toString(36).substring(2, 10);
Use of Insufficiently Random Values\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=226
Status New
Detection Date 9/8/2026 9:02:14 AM
Method generateActionId at line 65 of DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/HistoryTrackingService.ts uses a weak
method random to produce random values. These values might be used as personal identifiers,
session tokens or cryptographic input; however, due to their insufficient randomness, an
attacker may be able to derive their value.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/HistoryTrackingService.ts
DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCru
d/components/HistoryTrackingService.ts
Line 65 65
Object random random
Code Snippet
PAGE 139 OF 201
File Name DAHC New Design/DAHCDynamicCRUD/
src/webparts/dynamicCrud/components/HistoryTrackingService.ts
Method private generateActionId(): string {
....
65. const rand = Math.random().toString(36).slice(2, 10);
Use of Insufficiently Random Values\Path 13:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=227
Status New
Detection Date 9/8/2026 9:02:14 AM
Method React.useMemo at line 88 of DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/components/EvaluationScoreForm.tsx
uses a weak method random to produce random values. These values might be used as
personal identifiers, session tokens or cryptographic input; however, due to their insufficient
randomness, an attacker may be able to derive their value.
Source Destination
File DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/components/EvaluationS
coreForm.tsx
DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evalu
ationScoreForm/components/EvaluationS
coreForm.tsx
Line 88 88
Object random random
Code Snippet
File Name DAHC New Design/DAHCEvaluationScoreForm/
src/webparts/evaluationScoreForm/components/Evaluation
ScoreForm.tsx
Method const styleTagId = React.useMemo(() =>
`evalScoreFormCustomCss_${Math.random().toString(36).slice(2)}`, []);
....
88. const styleTagId = React.useMemo(() =>
`evalScoreFormCustomCss_${Math.random().toString(36).slice(2)}`, []);
Use of Insufficiently Random Values\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=228
Status New
Detection Date 9/8/2026 9:02:14 AM
Method {userItems.map at line 382 of DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/components/MyRewards.tsx uses a weak method random
to produce random values. These values might be used as personal identifiers, session tokens
or cryptographic input; however, due to their insufficient randomness, an attacker may be able
to derive their value.
PAGE 140 OF 201
Source Destination
File DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/co
mponents/MyRewards.tsx
DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/co
mponents/MyRewards.tsx
Line 382 382
Object random random
Code Snippet
File Name DAHC New Design/DAHCMyRewards/
src/webparts/myRewards/components/MyRewards.tsx
Method {userItems.map((it: any) => {
....
382. <tr key={it.Id || it.id || Math.random()} className="rw-row">
Use of Insufficiently Random Values\Path 15:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=229
Status New
Detection Date 9/8/2026 9:02:14 AM
Method = at line 610 of DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx uses a weak method random to produce random values. These
values might be used as personal identifiers, session tokens or cryptographic input; however,
due to their insufficient randomness, an attacker may be able to derive their value.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 610 610
Object random random
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method const makeFallbackKey = (it: any): string => {
....
610. return [created, user, status].filter(Boolean).join('|') ||
String(it?.Id || Math.random());
Secret Leak in Logs
Query Path:
PAGE 141 OF 201
JavaScript\Cx\JavaScript Low Visibility\Secret Leak in Logs Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V08 Data Protection
OWASP Top 10 2021: A1-Broken Access Control
SANS top 25: SANS top 25
OWASP Top 10 API 2023: API8-Security Misconfiguration
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A09-Security Logging and Alerting Failures
Description
Secret Leak in Logs\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=190
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getGRPProfile at line 172 of DAHC New
Design/MyInformation/src/webparts/myInformation/components/MyInformation.tsx leaks the
secret log to the log.
Source Destination
File DAHC New
Design/MyInformation/src/webparts/myI
nformation/components/MyInformation.t
sx
DAHC New
Design/MyInformation/src/webparts/myI
nformation/components/MyInformation.t
sx
Line 172 172
Object token log
Code Snippet
File Name DAHC New
Design/MyInformation/src/webparts/myInformation/components/MyInformation.t
sx
Method private async getGRPProfile(token: string): Promise<void> {
....
172. console.log('Auth Token [MI] ,', token)
Secret Leak in Logs\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=191
Status New
Detection Date 9/8/2026 9:02:09 AM
Method handleSubmit at line 367 of DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx leaks the secret log to
the log.
PAGE 142 OF 201
Source Destination
File DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
DAHC New Design/dahccontactus/
src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 369 367
Object token log
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method private async handleSubmit(
....
369. tokenPreview: token ? `${token.substring(0, 20)}...` : "empty",
....
367. console.log("reCAPTCHA debug 2:", {
Secret Leak in Logs\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=192
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getCurrentUserEmployeeNumber at line 256 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret error to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 256
Object token error
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
....
256. console.error('[getCurrentUserEmployeeNumber] Failed to fetch GRP
profile, status:', res.status);
Secret Leak in Logs\Path 4:
PAGE 143 OF 201
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=193
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getApiData at line 331 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret warn to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 331
Object token warn
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
....
326. Authorization: token,
....
331. console.warn('[getApiData] API returned status:', res.status, 'for
URL:', url);
Secret Leak in Logs\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=194
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getCurrentUserEmployeeNumber at line 261 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 261
Object token log
Code Snippet
PAGE 144 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
....
261. console.log('[getCurrentUserEmployeeNumber] API Response:', data);
Secret Leak in Logs\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=195
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getApiData at line 351 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret warn to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 351
Object token warn
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
....
326. Authorization: token,
....
351. console.warn('[getApiData] Unexpected response format:',
responseData);
Secret Leak in Logs\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=196
Status New
Detection Date 9/8/2026 9:02:09 AM
PAGE 145 OF 201
Method getCurrentUserEmployeeNumber at line 267 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 267
Object token log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
....
267. console.log('[getCurrentUserEmployeeNumber] Found employee
number:', employeeNumber);
Secret Leak in Logs\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=197
Status New
Detection Date 9/8/2026 9:02:09 AM
Method fetchTotalCounts at line 371 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 326 371
Object token log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getApiData(url: string, token: string): Promise<{ items:
unknown[]; totalCount: number }> {
PAGE 146 OF 201
....
326. Authorization: token,
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async fetchTotalCounts(token: string): Promise<void> {
....
371. console.log('[fetchTotalCounts] birthday totalCount:',
bdResult.totalCount, '| anniversary totalCount:', anResult.totalCount);
Secret Leak in Logs\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=198
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getUserId at line 365 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx leaks the secret log
to the log.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 346 365
Object token log
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
....
346. Authorization: `${token}`,
....
365. console.log("✅ User ID >>>>", userId);
Secret Leak in Logs\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=199
Status New
Detection Date 9/8/2026 9:02:09 AM
PAGE 147 OF 201
Method componentDidMount at line 765 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 765
Object token log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method public async componentDidMount(): Promise<void> {
....
765. console.log('[componentDidMount] empNum:', this._currentEmpNum, '|
settings rows:', this._settingsMap.size);
Secret Leak in Logs\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=200
Status New
Detection Date 9/8/2026 9:02:09 AM
Method ensureUserSettingsRecord at line 286 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 286
Object token log
PAGE 148 OF 201
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber:
string, userEmail: string): Promise<void> {
....
286. console.log(`[ensureUserSettingsRecord] Checking for existing
settings for EmployeeNumber: ${employeeNumber}`);
Secret Leak in Logs\Path 12:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=201
Status New
Detection Date 9/8/2026 9:02:09 AM
Method ensureUserSettingsRecord at line 294 of DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCelebration.tsx
leaks the secret log to the log.
Source Destination
File DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTea
mCelebration/components/DahcTeamCel
ebration.tsx
Line 250 294
Object token log
Code Snippet
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async getCurrentUserEmployeeNumber(token: string): Promise<string |
undefined> {
....
250. Authorization: token,
PAGE 149 OF 201
File Name DAHC New Design/DAHCTeamCelebration/
src/webparts/dahcTeamCelebration/components/DahcTeamCele
bration.tsx
Method private async ensureUserSettingsRecord(targetSP: SPFI, employeeNumber:
string, userEmail: string): Promise<void> {
....
294. console.log(`[ensureUserSettingsRecord] No record found. Creating
new default record for: ${employeeNumber} (${userEmail})`);
Secret Leak in Logs\Path 13:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=202
Status New
Detection Date 9/8/2026 9:02:09 AM
Method findLatestEmployeeImageUrl at line 341 of DAHC New
Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx leaks the secret error to
the log.
Source Destination
File DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
Line 159 341
Object token error
Code Snippet
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async fetchNewJoiners(token: string): Promise<void> {
....
159. Authorization: token,
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async findLatestEmployeeImageUrl(employeeNumber: string):
Promise<string> {
....
341. console.error(`[findLatestEmployeeImageUrl] Failed to resolve
image for employee ${trimmedEmployeeNumber}:`, error);
Secret Leak in Logs\Path 14:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
PAGE 150 OF 201
projectid=606&pathid=203
Status New
Detection Date 9/8/2026 9:02:09 AM
Method findLatestEmployeeImageUrl at line 341 of DAHC New
Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx leaks the secret error to
the log.
Source Destination
File DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
Line 226 341
Object token error
Code Snippet
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async fetchNewJoinersPage(token: string, page: number, pageSize:
number): Promise<{ items: INewJoinerAPIItem[]; totalCount: number }> {
....
226. Authorization: token,
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async findLatestEmployeeImageUrl(employeeNumber: string):
Promise<string> {
....
341. console.error(`[findLatestEmployeeImageUrl] Failed to resolve
image for employee ${trimmedEmployeeNumber}:`, error);
Unsafe Use Of Target blank
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Unsafe Use Of Target blank Version:6
Categories
FISMA 2014: System And Information Integrity
NIST SP 800-53: SI-10 Information Input Validation (P1)
ASA Premium: ASA Premium
ASD STIG 6.1: APSC-DV-003215 - CAT III The application development team must follow a set
of coding standards.
OWASP Top 10 2025: A06-Insecure Design
Description
Unsafe Use Of Target blank\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=204
Status New
Detection Date 9/8/2026 9:02:13 AM
PAGE 151 OF 201
Using win at line 290 of
Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/services/FooterMenu
Service.ts, without correctly setting the "rel" attribute, or disassociating the new window from
its parent, is an unsafe way of opening a new window.
Source Destination
File Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
es/FooterMenuService.ts
Extensions/ExtensionCustomizer/src/ext
ensions/extensionCustomizerDahc/servic
es/FooterMenuService.ts
Line 290 290
Object win win
Code Snippet
File Name Extensions/ExtensionCustomizer/src/extensions/extensionCustomizerDahc/servic
es/FooterMenuService.ts
Method document.addEventListener('click', (e) => {
....
290. const win = window.open(href, '_blank', 'noopener,noreferrer');
Unsafe Use Of Target blank\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=205
Status New
Detection Date 9/8/2026 9:02:13 AM
Using win at line 302 of
Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/FooterMenuService.ts,
without correctly setting the "rel" attribute, or disassociating the new window from its parent, is
an unsafe way of opening a new window.
Source Destination
File Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/FooterM
enuService.ts
Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/FooterM
enuService.ts
Line 302 302
Object win win
Code Snippet
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/FooterM
enuService.ts
Method document.addEventListener('click', (e) => {
....
302. const win = window.open(href, '_blank', 'noopener,noreferrer');
Unsafe Use Of Target blank\Path 3:
Severity Low
PAGE 152 OF 201
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=206
Status New
Detection Date 9/8/2026 9:02:13 AM
Using target at line 212 of DHComponents/
dhUpcomingLeave/components/DhUpcomingLeave.tsx, without correctly setting
the "rel" attribute, or disassociating the new window from its parent, is an unsafe way of
opening a new window.
Source Destination
File DHComponents/
dhUpcomingLeave/compon
ents/DhUpcomingLeave.tsx
DHComponents/
dhUpcomingLeave/compon
ents/DhUpcomingLeave.tsx
Line 212 212
Object target target
Code Snippet
File Name DH-Components/dhUpcomingLeave/components/DhUpcomingLeave.tsx
Method const DhUpcomingLeave: React.FC<IDhUpcomingLeaveProps> = (props) => {
....
212. <a className={styles.applyBtn} href={props.applyUrl}
target="_blank">
Unsafe Use Of Target blank\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=207
Status New
Detection Date 9/8/2026 9:02:13 AM
Using target at line 835 of DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/components/MyTasksWithAgenda.tsx,
without correctly setting the "rel" attribute, or disassociating the new window from its parent, is
an unsafe way of opening a new window.
Source Destination
File DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/components/MyTasksWit
hAgenda.tsx
DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/components/MyTasksWit
hAgenda.tsx
Line 835 835
Object target target
Code Snippet
File Name DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/components/MyTasksWit
hAgenda.tsx
Method {agendaItems.map((item) => {
PAGE 153 OF 201
....
835. <a href={item.link !== "" ? item.link : item.webLink}
key={item.id} target='_blank' className="agenda-item text-decorationnone">
Unsafe Use Of Target blank\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=208
Status New
Detection Date 9/8/2026 9:02:13 AM
Using target at line 708 of DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/components/MyTasksWithAgenda.tsx,
without correctly setting the "rel" attribute, or disassociating the new window from its parent, is
an unsafe way of opening a new window.
Source Destination
File DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/components/MyTasksWit
hAgenda.tsx
DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTa
sksWithAgenda/components/MyTasksWit
hAgenda.tsx
Line 708 708
Object target target
Code Snippet
File Name DAHC New Design/DAHCMyTasksWithAgenda/
src/webparts/myTasksWithAgenda/components/MyTasksWit
hAgenda.tsx
Method {filteredTasks.map((task) => {
....
708. <a href={task.link} target='_blank' key={task.id} className="taskrow
d-flex text-decoration-none justify-content-between">
Unsafe Use Of Target blank\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=209
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="{{url}}" target="_blank" class="case-attachment-download" title="Download"
download> at line 76 of DAHC New Design/DAHC-DynamicCRUD/case-details-maintemplate.
html, without correctly setting the "rel" attribute, or disassociating the new window
from its parent, is an unsafe way of opening a new window.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
case-details-main-
DAHC New Design/DAHCDynamicCRUD/
case-details-mainPAGE
154 OF 201
template.html template.html
Line 76 76
Object <a href="{{url}}" target="_blank"
class="case-attachment-download"
title="Download" download>
<a href="{{url}}" target="_blank"
class="case-attachment-download"
title="Download" download>
Code Snippet
File Name DAHC New Design/DAHC-DynamicCRUD/case-details-main-template.html
Method <a href="{{url}}" target="_blank" class="case-attachment-download"
title="Download" download>
....
76. <a href="{{url}}" target="_blank" class="case-attachment-download"
title="Download" download>
Unsafe Use Of Target blank\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=210
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="${downloadUrl}" target="_blank" class="history-document-download"
title="Download ${escapedName}" download="${escapedName}" aria-label="Download
${escapedName}"> at line 379 of DAHC New Design/DAHCDynamicCRUD/
CaseAndJobs_LOGS_COMPLETE_SCRIPT.js, without correctly setting the "rel"
attribute, or disassociating the new window from its parent, is an unsafe way of opening a new
window.
Source Destination
File DAHC New Design/DAHCDynamicCRUD/
CaseAndJobs_LOGS_COM
PLETE_SCRIPT.js
DAHC New Design/DAHCDynamicCRUD/
CaseAndJobs_LOGS_COM
PLETE_SCRIPT.js
Line 379 379
Object <a href="${downloadUrl}"
target="_blank" class="historydocument-
download" title="Download
${escapedName}"
download="${escapedName}" arialabel="
Download ${escapedName}">
<a href="${downloadUrl}"
target="_blank" class="historydocument-
download" title="Download
${escapedName}"
download="${escapedName}" arialabel="
Download ${escapedName}">
Code Snippet
File Name DAHC New Design/DAHCDynamicCRUD/
CaseAndJobs_LOGS_COMPLETE_SCRIPT.js
Method <a href="${downloadUrl}" target="_blank" class="history-document-download"
title="Download ${escapedName}" download="${escapedName}" arialabel="
Download ${escapedName}">
PAGE 155 OF 201
....
379. <a href="${downloadUrl}" target="_blank" class="history-documentdownload"
title="Download ${escapedName}" download="${escapedName}"
aria-label="Download ${escapedName}">
Unsafe Use Of Target blank\Path 8:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=211
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="{{LocationURL}}" target="_blank" class="location-link"> at line 41 of
netways-custom-webpart_templates/GenericItemDetailsWP/UpcomingEvents-Details-AR.html,
without correctly setting the "rel" attribute, or disassociating the new window from its parent, is
an unsafe way of opening a new window.
Source Destination
File netways-customwebpart_
templates/GenericItemDetailsW
P/UpcomingEvents-Details-AR.html
netways-customwebpart_
templates/GenericItemDetailsW
P/UpcomingEvents-Details-AR.html
Line 41 41
Object <a href="{{LocationURL}}"
target="_blank" class="location-link">
<a href="{{LocationURL}}"
target="_blank" class="location-link">
Code Snippet
File Name netways-custom-webpart_templates/GenericItemDetailsWP/UpcomingEvents-
Details-AR.html
Method <a href="{{LocationURL}}" target="_blank" class="location-link"> على عرض
الخريطة /<a>
....
41. <a href="{{LocationURL}}" target="_blank" class="location-link"> عرض
الخريطة على /<a>
Unsafe Use Of Target blank\Path 9:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=212
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="{{LocationURL}}" target="_blank" class="location-link"> at line 41 of
netways-custom-webpart_templates/GenericItemDetailsWP/UpcomingEvents-Details-EN.html,
without correctly setting the "rel" attribute, or disassociating the new window from its parent, is
an unsafe way of opening a new window.
Source Destination
File netways-customwebpart_
templates/GenericItemDetailsW
netways-customwebpart_
templates/GenericItemDetailsW
PAGE 156 OF 201
P/UpcomingEvents-Details-EN.html P/UpcomingEvents-Details-EN.html
Line 41 41
Object <a href="{{LocationURL}}"
target="_blank" class="location-link">
<a href="{{LocationURL}}"
target="_blank" class="location-link">
Code Snippet
File Name netways-custom-webpart_templates/GenericItemDetailsWP/UpcomingEvents-
Details-EN.html
Method <a href="{{LocationURL}}" target="_blank" class="location-link">View on
Map</a>
....
41. <a href="{{LocationURL}}" target="_blank" class="locationlink">
View on Map</a>
Unsafe Use Of Target blank\Path 10:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=213
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="{{Document_Link}}" class="policy-link" target="_blank"> at line 5 of
netways-custom-webpart_templates/Template-Workspace Page
WebParts/PoliciesAndGuidance/policies-item-template-AR.html, without correctly setting the
"rel" attribute, or disassociating the new window from its parent, is an unsafe way of opening a
new window.
Source Destination
File netways-customwebpart_
templates/Template-Workspace
Page
WebParts/PoliciesAndGuidance/policiesitem-
template-AR.html
netways-customwebpart_
templates/Template-Workspace
Page
WebParts/PoliciesAndGuidance/policiesitem-
template-AR.html
Line 5 5
Object <a href="{{Document_Link}}"
class="policy-link" target="_blank">
<a href="{{Document_Link}}"
class="policy-link" target="_blank">
Code Snippet
File Name netways-custom-webpart_templates/Template-Workspace Page
WebParts/PoliciesAndGuidance/policies-item-template-AR.html
Method <a href="{{Document_Link}}" class="policy-link" target="_blank">
....
5. <a href="{{Document_Link}}" class="policy-link" target="_blank">
Unsafe Use Of Target blank\Path 11:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
PAGE 157 OF 201
projectid=606&pathid=214
Status New
Detection Date 9/8/2026 9:02:13 AM
Using <a href="{{Document_Link}}" class="policy-link" target="_blank"> at line 5 of
netways-custom-webpart_templates/Template-Workspace Page
WebParts/PoliciesAndGuidance/policies-item-template-EN.html, without correctly setting the
"rel" attribute, or disassociating the new window from its parent, is an unsafe way of opening a
new window.
Source Destination
File netways-customwebpart_
templates/Template-Workspace
Page
WebParts/PoliciesAndGuidance/policiesitem-
template-EN.html
netways-customwebpart_
templates/Template-Workspace
Page
WebParts/PoliciesAndGuidance/policiesitem-
template-EN.html
Line 5 5
Object <a href="{{Document_Link}}"
class="policy-link" target="_blank">
<a href="{{Document_Link}}"
class="policy-link" target="_blank">
Code Snippet
File Name netways-custom-webpart_templates/Template-Workspace Page
WebParts/PoliciesAndGuidance/policies-item-template-EN.html
Method <a href="{{Document_Link}}" class="policy-link" target="_blank">
....
5. <a href="{{Document_Link}}" class="policy-link" target="_blank">
Privacy Violation in Error Messages
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Privacy Violation in Error Messages Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V08 Data Protection
OWASP Top 10 2021: A1-Broken Access Control
SANS top 25: SANS top 25
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A10-Mishandling of Exceptional Conditions
Description
Privacy Violation in Error Messages\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=142
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getToken at line 141 of DAHC New
Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx includes PII in Error in
the error message. This may result in a Privacy Violation.
PAGE 158 OF 201
Source Destination
File DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
DAHC New
Design/NewJoiner/src/webparts/newJoin
er/components/NewJoiner.tsx
Line 127 141
Object client_secret Error
Code Snippet
File Name DAHC New Design/NewJoiner/src/webparts/newJoiner/components/NewJoiner.tsx
Method private async getToken(): Promise<string> {
....
127. body.append('client_secret', this.client_secret);
....
141. throw new Error(errTxt);
Privacy Violation in Error Messages\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=143
Status New
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 567 of netways-custom-webpart_templates/career/JobApply.js includes
PII in Error in the error message. This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/JobApply.js
netways-customwebpart_
templates/career/JobApply.js
Line 596 567
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/JobApply.js
Method async function getPageWebSiteUserIdByEmail(email) {
....
596. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/JobApply.js
Method async function spJson(url, options) {
....
567. if (!res.ok) throw new Error(res.status);
Privacy Violation in Error Messages\Path 3:
Severity Low
PAGE 159 OF 201
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=144
Status New
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 567 of netways-custom-webpart_templates/career/JobApply.js includes
PII in Error in the error message. This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/JobApply.js
netways-customwebpart_
templates/career/JobApply.js
Line 671 567
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/JobApply.js
Method async function getEmployeeIdByEmail(email) {
....
671. const safeEmail = escapeODataString(String(email || "").trim());
File Name netways-custom-webpart_templates/career/JobApply.js
Method async function spJson(url, options) {
....
567. if (!res.ok) throw new Error(res.status);
Privacy Violation in Error Messages\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=145
Status New
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 567 of netways-customwebpart_
templates/career/jobdetails/ar/customjs.js includes PII in Error in the error message.
This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
Line 596 567
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method async function getPageWebSiteUserIdByEmail(email) {
PAGE 160 OF 201
....
596. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method async function spJson(url, options) {
....
567. if (!res.ok) throw new Error(res.status);
Privacy Violation in Error Messages\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=146
Status New
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 567 of netways-customwebpart_
templates/career/jobdetails/ar/customjs.js includes PII in Error in the error message.
This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
netways-customwebpart_
templates/career/jobdetails/ar/
customjs.js
Line 671 567
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method async function getEmployeeIdByEmail(email) {
....
671. const safeEmail = escapeODataString(String(email || "").trim());
File Name netways-custom-webpart_templates/career/jobdetails/ar/customjs.js
Method async function spJson(url, options) {
....
567. if (!res.ok) throw new Error(res.status);
Privacy Violation in Error Messages\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=147
Status New
PAGE 161 OF 201
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 609 of netways-customwebpart_
templates/career/jobdetails/en/customjs.js includes PII in Error in the error message.
This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
Line 638 609
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method async function getPageWebSiteUserIdByEmail(email) {
....
638. const safeEmail = escapeODataString(String(email || '').trim());
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method async function spJson(url, options) {
....
609. if (!res.ok) throw new Error(res.status);
Privacy Violation in Error Messages\Path 7:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=148
Status New
Detection Date 9/8/2026 9:02:02 AM
Method spJson at line 609 of netways-customwebpart_
templates/career/jobdetails/en/customjs.js includes PII in Error in the error message.
This may result in a Privacy Violation.
Source Destination
File netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
netways-customwebpart_
templates/career/jobdetails/en/
customjs.js
Line 713 609
Object email Error
Code Snippet
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method async function getEmployeeIdByEmail(email) {
PAGE 162 OF 201
....
713. const safeEmail = escapeODataString(String(email || "").trim());
File Name netways-custom-webpart_templates/career/jobdetails/en/customjs.js
Method async function spJson(url, options) {
....
609. if (!res.ok) throw new Error(res.status);
Secret Leak in URL
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Secret Leak in URL Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V08 Data Protection
OWASP Top 10 2021: A1-Broken Access Control
SANS top 25: SANS top 25
OWASP Top 10 API 2023: API8-Security Misconfiguration
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A06-Insecure Design
Description
Secret Leak in URL\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=184
Status New
Detection Date 9/8/2026 9:02:09 AM
Method fetchWeather at line 142 of
Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/PrayerTimesService.ts
interacts with the secret in BinaryExpr through a URL. This may result in a secret leak.
Source Destination
File Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/PrayerTi
mesService.ts
Extensions/HeaderFooter/src/extensions/
headerFooterExtension/services/PrayerTi
mesService.ts
Line 142 142
Object API_KEY BinaryExpr
Code Snippet
File Name Extensions/HeaderFooter/src/extensions/headerFooterExtension/services/PrayerT
imesService.ts
Method public async fetchWeather(): Promise<IWeatherData | null> {
PAGE 163 OF 201
....
142.
`https://api.weatherapi.com/v1/forecast.json?key=${API_KEY}&q=Dubai&days
=1&aqi=no`,
Secret Leak in URL\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=185
Status New
Detection Date 9/8/2026 9:02:09 AM
Method resolvePeriodDays at line 4297 of DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx interacts with the secret in url through a URL. This may result in
a secret leak.
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 4295 4297
Object key url
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private async resolvePeriodDays(): Promise<number> {
....
4295. const url = `${englishUrl}/_api/web/lists/getByTitle('Site
Settings')/items?$select=Value&$filter=Key eq '${key}'`;
....
4297. const res = await fetch(url, { headers: { Accept:
"application/json;odata=nometadata" }, credentials: "include" });
Secret Leak in URL\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=186
Status New
Detection Date 9/8/2026 9:02:09 AM
Method resolveViewAllUrl at line 4326 of DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/components/D
ahcNetwaysDynamicListing.tsx interacts with the secret in url through a URL. This may result in
a secret leak.
PAGE 164 OF 201
Source Destination
File DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
DAHC New
Design/DAHCNetwaysDynamicListing/src
/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.
tsx
Line 4324 4326
Object key url
Code Snippet
File Name DAHC New
Design/DAHCNetwaysDynamicListing/src/webparts/dahcNetwaysDynamicListing/c
omponents/DahcNetwaysDynamicListing.tsx
Method private async resolveViewAllUrl(): Promise<string | undefined> {
....
4324. const url = `${englishUrl}/_api/web/lists/getByTitle('Site
Settings')/items?$select=Value&$filter=Key eq '${key}'`;
....
4326. const res = await fetch(url, { headers: { Accept:
"application/json;odata=nometadata" }, credentials: "include" });
Secret Leak in URL\Path 4:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=187
Status New
Detection Date 9/8/2026 9:02:09 AM
Method fetchSiteSettingsValue at line 43 of netways-customwebpart_
templates/home_webparts/quote-sitesettings-script.js interacts with the secret in url
through a URL. This may result in a secret leak.
Source Destination
File netways-customwebpart_
templates/home_webparts/quot
e-sitesettings-script.js
netways-customwebpart_
templates/home_webparts/quot
e-sitesettings-script.js
Line 41 43
Object key url
Code Snippet
File Name netways-custom-webpart_templates/home_webparts/quote-sitesettings-script.js
Method async function fetchSiteSettingsValue(key) {
....
41. const url = englishUrl + "/_api/web/lists/getByTitle('Site
Settings')/items?$select=Value&$filter=Key eq '" +
encodeURIComponent(key) + "'";
....
43. const response = await fetch(url, {
PAGE 165 OF 201
Secret Leak in URL\Path 5:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=188
Status New
Detection Date 9/8/2026 9:02:09 AM
Method fetchSiteSettingsValue at line 107 of Assets/JS/quoteCarouselWithTitles.js interacts with
the secret in apiUrl through a URL. This may result in a secret leak.
Source Destination
File Assets/JS/quoteCarouselWithTitles.js Assets/JS/quoteCarouselWithTitles.js
Line 105 107
Object key apiUrl
Code Snippet
File Name Assets/JS/quoteCarouselWithTitles.js
Method async function fetchSiteSettingsValue(key) {
....
105. var apiUrl = englishUrl + "/_api/web/lists/getByTitle('Site
Settings')/items?$select=Value&$filter=Key eq '" +
encodeURIComponent(key) + "'";
....
107. var response = await fetch(apiUrl, {
Secret Leak in URL\Path 6:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=189
Status New
Detection Date 9/8/2026 9:02:09 AM
Method getUserCourses at line 390 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx interacts with the
secret in apiUrl through a URL. This may result in a secret leak.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 346 390
Object token apiUrl
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
PAGE 166 OF 201
....
346. Authorization: `${token}`,
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserCourses(token: string, id: number) {
....
390. const res = await fetch(`${apiUrl}`, {
Privacy Violation in URL
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Privacy Violation in URL Version:1
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Security Functions
OWASP ASVS: V08 Data Protection
OWASP Top 10 2021: A1-Broken Access Control
SANS top 25: SANS top 25
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
OWASP Top 10 2025: A06-Insecure Design
Description
Privacy Violation in URL\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=180
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getUserId at line 344 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx interacts with PII in
BinaryExpr through a URL. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 344 344
Object email BinaryExpr
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
PAGE 167 OF 201
....
344. const res = await
fetch(`${this.state.baseUrl}/api/v1/fuselms/users?email=${email}`, {
Privacy Violation in URL\Path 2:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=181
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getUserCourses at line 390 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx interacts with PII in
apiUrl through a URL. This may result in a Privacy Violation.
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 344 390
Object email apiUrl
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
....
344. const res = await
fetch(`${this.state.baseUrl}/api/v1/fuselms/users?email=${email}`, {
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserCourses(token: string, id: number) {
....
390. const res = await fetch(`${apiUrl}`, {
Privacy Violation in URL\Path 3:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=182
Status New
Detection Date 9/8/2026 9:02:02 AM
Method getUserCourses at line 390 of DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx interacts with PII in
apiUrl through a URL. This may result in a Privacy Violation.
PAGE 168 OF 201
Source Destination
File DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses
/components/DahcMyCourses.tsx
Line 346 390
Object Authorization apiUrl
Code Snippet
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserId(token: string, email: string): Promise<number | null> {
....
346. Authorization: `${token}`,
File Name DAHC New Design/DAHCMyCourses/
src/webparts/dahcMyCourses/components/DahcMyCourses.tsx
Method private async getUserCourses(token: string, id: number) {
....
390. const res = await fetch(`${apiUrl}`, {
Client Dangerous File Inclusion
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Client Dangerous File Inclusion Version:9
Categories
PCI DSS v3.2.1: PCI DSS (3.2.1) - 6.5.1 - Injection flaws - particularly SQL injection
NIST SP 800-53: SC-18 Mobile Code (P2)
OWASP Top 10 2017: A1-Injection
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A8-Software and Data Integrity Failures
SANS top 25: SANS top 25
ASA Premium: ASA Premium
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-003300 - CAT II The designer must ensure uncategorized or emerging
mobile code is not used in applications.
OWASP Top 10 2025: A08-Software or Data Integrity Failures
Description
Client Dangerous File Inclusion\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=26
Status New
Detection Date 9/8/2026 9:01:56 AM
PAGE 169 OF 201
The application loads an external library or source code file using
"https://cdn.quilljs.com/1.3.6/quill.min.js", at line 8 of netways-customwebpart_
templates/annoucementSystem.html. An attacker might be able to exploit this and
cause the application to load arbitrary code.
Note that the client application retrieves the external JavaScript library from a remote 3rd party
server. It might be possible to exploit this trust model and cause the user's browser to load and
execute arbitrary code.
Source Destination
File netways-customwebpart_
templates/annoucementSystem
.html
netways-customwebpart_
templates/annoucementSystem
.html
Line 8 8
Object "https://cdn.quilljs.com/1.3.6/quill.min.j
s"
"https://cdn.quilljs.com/1.3.6/quill.min.j
s"
Code Snippet
File Name netways-custom-webpart_templates/annoucementSystem.html
Method <script src="https://cdn.quilljs.com/1.3.6/quill.min.js"></script>
....
8. <script src="https://cdn.quilljs.com/1.3.6/quill.min.js"></script>
Client Use Of Iframe Without Sandbox
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Client Use Of Iframe Without Sandbox Version:4
Categories
NIST SP 800-53: SC-18 Mobile Code (P2)
OWASP Top 10 2017: A6-Security Misconfiguration
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A8-Software and Data Integrity Failures
SANS top 25: SANS top 25
ASA Premium: ASA Premium
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002530 - CAT II The application must validate all input.
OWASP Top 10 2025: A08-Software or Data Integrity Failures
Description
Client Use Of Iframe Without Sandbox\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=141
Status New
Detection Date 9/8/2026 9:01:59 AM
The application employs an HTML iframe at whose contents are not properly sandboxed
Source Destination
File DAHC New Design/dahc- DAHC New Design/dahcPAGE
170 OF 201
contactus/src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
contactus/src/webparts/dahcContactus/c
omponents/DahcContactus.tsx
Line 877 877
Object "iframe" "iframe"
Code Snippet
File Name DAHC New Design/dahccontactus/
src/webparts/dahcContactus/components/DahcContactus.tsx
Method public render(): React.ReactElement<IDahcContactusProps> {
....
877. <iframe
Potential Clickjacking on Legacy Browsers
Query Path:
JavaScript\Cx\JavaScript Low Visibility\Potential Clickjacking on Legacy Browsers Version:2
Categories
CWE top 25: CWE top 25
MOIS(KISA) Secure Coding 2021: MOIS(KISA) Verification and representation of input data
OWASP ASVS: V05 Validation, Sanitization and Encoding
OWASP Top 10 2021: A8-Software and Data Integrity Failures
SANS top 25: SANS top 25
PCI DSS v4.0: PCI DSS (4.0) - 6.2.4 Vulnerabilities in software development
ASD STIG 6.1: APSC-DV-002330 - CAT II The application must protect the confidentiality and
integrity of stored information when required by DoD policy or the information owner.
OWASP Top 10 2025: A05-Injection
Description
Potential Clickjacking on Legacy Browsers\Path 1:
Severity Low
Result State To Verify
Online Results https://sast.dubaihealth.ae/CxWebClient/ViewerMain.aspx?scanid=1001601&
projectid=606&pathid=183
Status New
Detection Date 9/8/2026 9:02:05 AM
The application does not protect the web page Assets/new_footer.html from clickjacking attacks
in legacy browsers, by using framebusting scripts.
Source Destination
File Assets/new_footer.html Assets/new_footer.html
Line 1 1
Object < <
Code Snippet
File Name Assets/new_footer.html
Method <footer class="footer">
PAGE 171 OF 201
....
1. <footer class="footer">
Client DOM XSS from AJAX
Risk
What might happen
A successful XSS exploit would allow an attacker to rewrite web pages and insert malicious scripts which
would alter the intended output. This could include HTML fragments, CSS styling rules, arbitrary
JavaScript, or references to third party code. An attacker could use this to steal users' passwords, collect
personal data such as credit card details, provide false information, or run malware. From the victim’s
point of view, this is performed by the genuine website, and the victim would blame the site for incurred
damage.
When a DOM XSS occurs, it is the client-side code itself that manipulates the local web-page's DOM - and
introduces malicious content provided by a remote server via AJAX.
Cause
How does it happen
The application creates web pages that include untrusted data, whether from user input, the application’s
database, or from other external sources. The untrusted data is embedded directly in the page's HTML,
causing the browser to display it as part of the web page. If the input includes HTML fragments or
JavaScript, these are displayed too, and the user cannot tell that this is not the intended page. The
vulnerability is the result of directly embedding arbitrary data without first encoding it in a format that
would prevent the browser from treating it like HTML or code instead of plain text.
This arbitrary data, provided by a server response to an AJAX request, is likely unsanitized for
metacharacters that result in DOM XSS - sanitization involves malforming data (e.g. HTML encoding, URL
encoding) which depends on the consuming technology, and therefore not the providing server's
responsibility. If an attacker is able to modify the data on the server, that is later used by the client
without any sanitization, then tainted data will be inserted into HTML resulting in a DOM XSS.
General Recommendations
How to avoid it
 Fully encode all dynamic data, regardless of source, before embedding it in output.
 Encoding should be context-sensitive. For example:
o HTML encoding for HTML content
o HTML Attribute encoding for data output to attribute values
o JavaScript encoding for server-generated JavaScript
 It is recommended to use the platform-provided encoding functionality, or known security libraries
for encoding output.
 Implement a Content Security Policy (CSP) with explicit whitelists for the application's resources
only.
 As an extra layer of protection, validate all untrusted data, regardless of source (note this is not a
replacement for encoding). Validation should be based on a whitelist: accept only data fitting a
specified structure, rather than reject bad patterns. Check for:
o Data type
o Size
o Range
o Format
o Expected values
 In the Content-Type HTTP response header, explicitly define character encoding (charset) for the
entire page.
 Set the HTTPOnly flag on the session cookie for "Defense in Depth", to prevent any successful XSS
exploits from stealing the cookie.
PAGE 172 OF 201
Source Code Examples
JavaScript
Writing XHR Response as HTML
function writeAjaxRes(url){
const xhr = new XMLHttpRequest();
xhr.open('GET', url);
xhr.responseType = 'json';
xhr.onload = () => {
if (xhr.status === 200) {
const res = xhr.response;
document.getElementById("response-div").innerHTML = res;
}
};
xhr.send();
}
Writing the XHR Response as Text Instead of HTML
function writeAjaxRes(url){
const xhr = new XMLHttpRequest();
xhr.open('GET', url);
xhr.responseType = 'json';
xhr.onload = () => {
if (xhr.status === 200) {
const res = xhr.response;
document.getElementById("response-div").innerText = res;
}
};
xhr.send();
}
PAGE 173 OF 201
Client DOM XSS
Risk
What might happen
A successful XSS exploit would allow an attacker to rewrite web pages and insert malicious scripts which
would alter the intended output. This could include HTML fragments, CSS styling rules, arbitrary
JavaScript, or references to third party code. An attacker could use this to steal users' passwords, collect
personal data such as credit card details, provide false information, or run malware. From the victim’s
point of view, this is performed by the genuine website, and the victim would blame the site for incurred
damage.
An additional risk with DOM XSS is that, unlike reflected or stored XSS, tainted values do not have to go
through the server. Since the server is not involved in sanitization of these inputs, server-side validation
is not likely to not be aware XSS attacks have been occurring, and any server-side security solutions,
such as a WAF, are likely to be ineffective in DOM XSS mitigation.
Cause
How does it happen
The application creates web pages that include untrusted data, whether from user input, the application’s
database, or from other external sources. The untrusted data is embedded directly in the page's HTML,
causing the browser to display it as part of the web page. If the input includes HTML fragments or
JavaScript, these are displayed too, and the user cannot tell that this is not the intended page. The
vulnerability is the result of directly embedding arbitrary data without first encoding it in a format that
would prevent the browser from treating it like HTML or code instead of plain text.
When a DOM XSS occurs, it is the client-side code itself that manipulates the local web-page's DOM, and
introduces malicious content.
General Recommendations
How to avoid it
 Fully encode all dynamic data, regardless of source, before embedding it in output.
 Encoding should be context-sensitive. For example:
o HTML encoding for HTML content
o HTML Attribute encoding for data output to attribute values
o JavaScript encoding for server-generated JavaScript
 It is recommended to use the platform-provided encoding functionality, or known security libraries
for encoding output.
 Implement a Content Security Policy (CSP) with explicit whitelists for the application's resources
only.
 As an extra layer of protection, validate all untrusted data, regardless of source (note this is not a
replacement for encoding). Validation should be based on a whitelist: accept only data fitting a
specified structure, rather than reject bad patterns. Check for:
o Data type
o Size
o Range
o Format
o Expected values
 In the Content-Type HTTP response header, explicitly define character encoding (charset) for the
entire page.
 Set the HTTPOnly flag on the session cookie for "Defense in Depth", to prevent any successful XSS
exploits from stealing the cookie.
Source Code Examples
JavaScript
PAGE 174 OF 201
DOM XSS in img Attribute
var url = new URL(window.location.href);
var imgsrc = url.searchParams.get("imageLocation");
document.write('<img id="myImage" src=' + imgsrc +' ></img>'); // The payload
"imageLocation=1 onerror=alert(1)" will result in an alert prompt, demonstrating XSS
Use Javascript to Construct DOM Elements, Rather Than Manually Concatenating Values
var url = new URL(window.location.href);
var imgsrc = url.searchParams.get("imageLocation");
var myImg = document.createElement("IMG");
myImg.src = imgsrc;
someDiv.append(myImg);
DOM XSS When Using "eval()" to Parse JSON in Javascript
var url = new URL(window.location.href);
var val = url.searchParams.get("val");
var json = `[{"val": "${val}"}]`;
var obj = eval(json); // The payload json=","a":alert(1),"b":" will result in an alert
prompt, demonstrating XSS
Replacing "eval()" with "JSON.parse()" to Avoid XSS
var url = new URL(window.location.href);
var val = url.searchParams.get("val");
var json = `[{"val": "${val}"}]`;
var obj = JSON.parse(json); // JSON.parse() does not eval JS code
DOM XSS in iFrame "src" Attribute
var url = new URL(window.location.href);
var iframeLocation = url.searchParams.get("iframeLocation");
document.getElementById("myFrame").src = iframeLocation; // The payload
"iframeLocation=javascript:alert(1)" will result in an alert prompt, demonstrating XSS. This
is also vulnerable to open redirection.
Prepending iFrame "src" Attribute to Prevent Malicious URI Schemes
var url = new URL(window.location.href);
var iframeLocation = url.searchParams.get("iframeLocation");
document.getElementById("myFrame").src = "/example/"+iframeLocation; // Prepending
iframeLocation prevents changing the URI scheme to "javascript:", mitigating XSS
PAGE 175 OF 201
Client DOM Open Redirect
Risk
What might happen
An attacker could use social engineering to get a victim to click a link to the application, so that the user
will be immediately redirected to another site of the attacker's choice. An attacker can then craft a
destination website to fool the victim; for example - they may craft a phishing website with an identical
looking UI as the previous website's login page, and with a similar looking URL, convincing the user to
submit their access credentials in the attacker's website. Another example would be a phishing website
with an identical UI as that of a popular payment service, convincing the user to submit their payment
information.
Cause
How does it happen
The application redirects the user’s browser to a URL provided by a tainted input, without first ensuring
that URL leads to a trusted destination, and without warning users that they are being redirected outside
of the current site. An attacker could use social engineering to get a victim to click a link to the
application with a parameter defining another site to which the application will redirect the user’s
browser. Since the user may not be aware of the redirection, they may be under the misconception that
the website they are currently browsing can be trusted.
General Recommendations
How to avoid it
1. Ideally, do not allow arbitrary URLs for redirection. Instead, create a mapping from user-provided
parameter values to legitimate URLs.
2. If it is necessary to allow arbitrary URLs:
o For URLs inside the application site, first filter and encode the user-provided parameter,
and then either:
 Create a white-list of allowed URLs inside the application
 Use variables as a relative URL as an absolute one, by prefixing it with the
application site domain - this will ensure all redirection will occur inside the domain
o For URLs outside the application (if necessary), either:
 White-list redirection to allowed external domains by first filtering URLs with trusted
prefixes. Prefixes must be tested up to the third slash [/] -
scheme://my.trusted.domain.com/, to prevent evasion. For example, if the third
slash [/] is not validated and scheme://my.trusted.domain.com is trusted, the URL
scheme://my.trusted.domain.com.evildomain.com would be valid under this filter,
but the domain actually being browsed is evildomain.com, not domain.com.
 For fully dynamic open redirection, use an intermediate disclaimer page to provide
users with a clear warning that they are leaving the site.
Source Code Examples
JavaScript
Open Redirection in JavaScript Relies on User Input to Determine Destination
var location_href = window.location.href;
var url = new URL(location_href);
var loc = url.searchParams.get("location"); // If the URL contains the parameter
"location=https://www.example.com", the page will redirect to that domain
window.location = loc;
PAGE 176 OF 201
Convert Relative Location to Absolute Location Under Trusted Domain
var location_href = window.location.href;
var url = new URL(location_href);
var loc = url.searchParams.get("location");
window.location = "https://www.example.com/" + loc; // Assume example.com is a trusted domain
Whitelist Trusted Domains - Bad Whitelist
var location_href = window.location.href;
var url = new URL(location_href);
var loc = url.searchParams.get("location");
if (loc.startsWith("https://trusted1.example.com") ||
loc.startsWith("https://trusted2.example.com")) {
window.location = loc; /* If an attacker creates a malicious website, such as by
purchasing the domain evil.com and creating
the subdomain
https://trusted1.example.com.evil.com, they will be able to bypass this whitelist */
}
Whitelist Trusted Domains
var location_href = window.location.href;
var url = new URL(location_href);
var loc = url.searchParams.get("location");
if (loc.startsWith("https://trusted1.example.com/") ||
loc.startsWith("https://trusted2.example.com/")) {
window.location = loc; // Assume trusted1.example.com and trusted2.example.com are
trusted domains; top level domain cannot be manipulate to bypass this check
}
PAGE 177 OF 201
Missing HSTS Header
Risk
What might happen
Failure to set an HSTS header and provide it with a reasonable "max-age" value of at least one year may
leave users vulnerable to Man-in-the-Middle attacks.
Cause
How does it happen
Many users browse to websites by simply typing the domain name into the address bar, without the
protocol prefix. The browser will automatically assume that the user's intended protocol is HTTP, instead
of the encrypted HTTPS protocol.
When this initial request is made, an attacker can perform a Man-in-the-Middle attack and manipulate it
to redirect users to a malicious web-site of the attacker's choosing. To protect the user from such an
occurence, the HTTP Strict Transport Security (HSTS) header instructs the user's browser to disallow use
of an unsecure HTTP connection to the the domain associated with the HSTS header.
Once a browser that supports the HSTS feature has visited a web-site and the header was set, it will no
longer allow communicating with the domain over an HTTP connection.
Once an HSTS header was issued for a specific website, the browser is also instructed to prevent users
from manually overriding and accepting an untrusted SSL certificate for as long as the "max-age" value
still applies. The recommended "max-age" value is for at least one year in seconds, or 31536000.
General Recommendations
How to avoid it
 Before setting the HSTS header - consider the implications it may have:
o Forcing HTTPS will prevent any future use of HTTP, which could hinder some testing
o Disabling HSTS is not trivial, as once it is disabled on the site, it must also be disabled on
the browser
 Set the HSTS header either explicitly within application code, or using web-server configurations.
 Ensure the "max-age" value for HSTS headers is set to 31536000 to ensure HSTS is strictly
enforced for at least one year.
 Include the "includeSubDomains" to maximize HSTS coverage, and ensure HSTS is enforced on all
sub-domains under the current domain
o Note that this may prevent secure browser access to any sub-domains that utilize HTTP;
however, use of HTTP is very severe and highly discouraged, even for websites that do not
contain any sensitive information, as their contents can still be tampered via Man-in-the-
Middle attacks to phish users under the HTTP domain.
 Once HSTS has been enforced, submit the web-application's address to an HSTS preload list - this
will ensure that, even if a client is accessing the web-application for the first time (implying HSTS
has not yet been set by the web-application), a browser that respects the HSTS preload list would
still treat the web-application as if it had already issued an HSTS header. Note that this requires
the server to have a trusted SSL certificate, and issue an HSTS header with a maxAge of 1 year
(31536000)
 Note that this query is designed to return one result per application. This means that if more than
one vulnerable response without an HSTS header is identified, only the first identified instance of
this issue will be highlighted as a result. If a misconfigured instance of HSTS is identified (has a
short lifespan, or is missing the "includeSubDomains" flag), that result will be flagged. Since HSTS
is required to be enforced across the entire application to be considered a secure deployment of
HSTS functionality, fixing this issue only where the query highlights this result is likely to produce
subsequent results in other sections of the application; therefore, when adding this header via
code, ensure it is uniformly deployed across the entire application. If this header is added via
configuration, ensure that this configuration applies to the entire application.
 Note that misconfigured HSTS headers that do not contain the recommended max-age value of at
least one year or the "includeSubDomains" flag will still return a result for a missing HSTS header.
PAGE 178 OF 201
Source Code Examples
JavaScript
Using Helmet with Express
var express = require('express')
var helmet = require('helmet') // Helmet includes HSTS, defined to one year and with
"includeSubDomains", as a built-in header
var app = express()
app.use(helmet())
Using Explicit HSTS Package - Built into Helmet, So Either 'HSTS' or 'Helmet' Can Be Used
var hsts = require('hsts')
app.use(hsts({
maxAge: 31536000,
includeSubDomains: true // Also enabled by default
}))
Explicitly Setting HSTS Header in Code
res.setHeader("Strict-Transport-Security", "max-age=31536000; includeSubDomains");
PAGE 179 OF 201
Unchecked Input For Loop Condition
Risk
What might happen
An attacker could input a very high value, keeping application logic busy on very long loops and
potentially causing a denial of service (DoS).
Cause
How does it happen
The application performs some repetitive task in a loop, and defines the number of times to perform the
loop according to user input. A very high value could cause the application to get stuck in the loop and to
be unable to continue to other operations.
General Recommendations
How to avoid it
 Ideally, don’t base a loop on user-provided data.
 If it is necessary to have dynamic values in iterations - any user input must first be validated, and
its range should be limited.
Source Code Examples
JavaScript
Using User Input To Control A Loop
app.get('/shuffle', async (req, res) => {
let cycles = req.query.cycles;
while (cycles > 0) {
deck.shuffle();
cycles--;
}
res.send(deck.cards)
});
Validating User Input Before Using It To Control A Loop
app.get('/shuffle', async (req, res) => {
let cycles = req.query.cycles;
if (cycles > maxCycles) cycles = maxCycles;
while (cycles > 0) {
deck.shuffle();
cycles--;
}
res.send(deck.cards)
});
PAGE 180 OF 201
Client Dangerous File Inclusion
Risk
What might happen
If an attacker can select the name of the library, or the location of the code file that is loaded by the
application, they would be able to cause the application to execute arbitrary code. This effectively allows
the attacker to control the code run by the application.
This could enable a remote attacker to modify the pages displayed by the user's browser, execute
arbitrary code in the context of the web application, and even manipulate or leak any requests sent to
the webserver.
Cause
How does it happen
The application uses untrusted data to specify the library or code file, without proper sanitization. This
causes the application to load any arbitrary code, as specified. The loaded code will then be executed.
While the URL for the remote code file is defined at development time, it is possible for an untrusted 3rd
party hosting the remote code to replace the intended code file with arbitrary JavaScript. Likewise, it is
possible the remote server is exploited, and even without their knowledge an attacker might replace their
code files.
General Recommendations
How to avoid it
 Do not dynamically load code libraries, especially not based on user input.
 If it is necessary to use untrusted data to select the library to be loaded, verify the selected library
name matches a predefined set of whitelisted library names. Alternatively, use the value as an
identifier to select from the whitelisted libraries.
 Validate any untrusted data used to load or process libraries or code files by performing an
integrity check on the requested resource.
 Specifically, avoid referencing remote third-party scripts in the client application, except for wellknown
infrastructure libraries, such as jQuery and Angular.
Source Code Examples
JavaScript
Client Remote Script Tag
<html>
<script src="http://remote.thirdparty.com/coolwhiz_functions.js" />
<body>
<script language="JavaScript">
doCoolScript(document.cookie);
</script>
</body>
</html>
Client Dynamic Script Tag With Integrity Check
var url = new URL(window.location.href);
script = document.createElement('script');
script.type = 'text/javascript';
PAGE 181 OF 201
script.src = url.searchParams.get("script");
script.integrity = 'sha256-xNzN2a4ltkB44Mc/Jz3pT4iU1cmeR0FkXs4pru/JxaQ=';
document.getElementsByTagName('head')[0].appendChild(script);
PAGE 182 OF 201
Client JQuery Deprecated Symbols
Risk
What might happen
Referencing deprecated modules can cause an application to be exposed to known vulnerabilities, that
have been publicly reported and already fixed. A common attack technique is to scan applications for
these known vulnerabilities, and then exploit the application through these deprecated versions.
However, even if deprecated code is used in a way that is completely secure, its very use and inclusion in
the code base would encourage developers to re-use the deprecated element in the future, potentially
leaving the application vulnerable to attack, which is why deprecated code should be eliminated from the
code-base as a matter of practice.
Note that the actual risk involved depends on the specifics of any known vulnerabilities in older versions.
Use of a deprecated API on client code may leave users vulnerable to browser-based attacks; this is
exacerbated by the fact client-side code is available to any attacker with client access, who may be able
to trivially detect use of this deprecated API.
Cause
How does it happen
The application references code elements that have been declared as deprecated. This could include
classes, functions, methods, properties, modules, or obsolete library versions that are either out of date
by version, or have been entirely deprecated. It is likely that the code that references the obsolete
element was developed before it was declared as obsolete, and in the meantime the referenced code was
updated.
General Recommendations
How to avoid it
 Always prefer to use the most updated versions of libraries, packages, and other dependancies.
 Do not use or reference any class, method, function, property, or other element that has been
declared deprecated.
Source Code Examples
JavaScript
jQuery - Using the Deprecated $.parseJSON
$.parseJSON(json); // Legacy method for support of older browsers; tends to throw unexpected
exceptions with certain control characters
Using a Native Call instead of Deprecated jQuery Calls
JSON.parse(json); // Native call to replace $.parseJSON(json)
PAGE 183 OF 201
Client Potential DOM Open Redirect
Risk
What might happen
An attacker could use social engineering to get a victim to click a link to the application, so that the user
will be immediately redirected to another site of the attacker's choice. An attacker can then craft a
destination website to fool the victim; for example - they may craft a phishing website with an identical
looking UI as the previous website's login page, and with a similar looking URL, convincing the user to
submit their access credentials in the attacker's website. Another example would be a phishing website
with an identical UI as that of a popular payment service, convincing the user to submit their payment
information.
Cause
How does it happen
The application redirects the user’s browser to a URL provided by a tainted input, without first ensuring
that URL leads to a trusted destination, and without warning users that they are being redirected outside
of the current site. An attacker could use social engineering to get a victim to click a link to the
application with a parameter defining another site to which the application will redirect the user’s
browser. Since the user may not be aware of the redirection, they may be under the misconception that
the website they are currently browsing can be trusted.
General Recommendations
How to avoid it
1. Ideally, do not allow arbitrary URLs for redirection. Instead, create a mapping from user-provided
parameter values to legitimate URLs.
2. If it is necessary to allow arbitrary URLs:
o For URLs inside the application site, first filter and encode the user-provided parameter,
and then either:
 Create a white-list of allowed URLs inside the application
 Use variables as a relative URL as an absolute one, by prefixing it with the
application site domain - this will ensure all redirection will occur inside the domain
o For URLs outside the application (if necessary), either:
 White-list redirection to allowed external domains by first filtering URLs with trusted
prefixes. Prefixes must be tested up to the third slash [/] -
scheme://my.trusted.domain.com/, to prevent evasion. For example, if the third
slash [/] is not validated and scheme://my.trusted.domain.com is trusted, the URL
scheme://my.trusted.domain.com.evildomain.com would be valid under this filter,
but the domain actually being browsed is evildomain.com, not domain.com.
 For fully dynamic open redirection, use an intermediate disclaimer page to provide
users with a clear warning that they are leaving the site.
Source Code Examples
PAGE 184 OF 201
Client Use Of Iframe Without Sandbox
Risk
What might happen
Embedding an iframe whose contents are from a remote source without proper sandboxing may allow the
iframe's contents to run malicious scripts resulting in Cross-Site Scripting (XSS), redirecting the
embedding page to a malicious website and more.
Cause
How does it happen
Embedding an iframe from an untrusted and remote source is often a liability, making the embedding
page's security hinge on an external, potentially untrustworthy resource. This is particularly prevalent
when iframes are used to display advertisements from a third-party provider. If that resource becomes
compromised to serve malicious content, this may adversely affect the security of the embedding page
along with it; to that end - a iframe sandboxing feature was defined to revoke and restrict many of the
iframe's capabilities to limit the risk of having external embedded content.
Note that simply adding the sandbox attribute to an iframe element will enable the sandbox; however, it
is possible to add flags that bypass the sandbox's defenses (such as allow-scripts). These flags can be
abused to the point where an iframe sandbox with specific configurations is less secure than an iframe
without a sandbox at all (such as with the allow-same-origin directive).
General Recommendations
How to avoid it
 Review the need to include remote content in the web-page; remove such functionality where
possible to decrease attack surface
 Where iframes are used to display remote content - always sandbox them to their required
functionality only
 Avoid allowing scripts from remote untrusted websites
Source Code Examples
JavaScript
HTML iframe Without a Sandbox
<iframe src="https://untrusted.example.com/content.html"></iframe>
HTML sandboxed iframe
<iframe src="https://untrusted.example.com/content.html" sandbox ></iframe>
PAGE 185 OF 201
Privacy Violation in Error Messages
Risk
What might happen
PII (Personal Identifiable Information) is a loosely defined set of data that can potentially be used to
directly identify an individual (e.g. a passport number, e-mail address, phone number) or indirectly via a
narrow proximity of an individual (e.g. date of birth, gender and city of residence). The broader definition
of PII also includes health-related information, protected legal records and more. Exposure of this
information can cause great harm to individuals, as it can be used to perform identity theft and
impersonation, as well as extortion and personal harm. PII is enforced in various ways and has no single
global standard, but protection of PII is strictly enforced by regulations such as GDPR, CCPA, The U.S.
Privacy Act and more. PII data must be protected in transit, exposed as little as possible, and rarely
shared with any external entity, except for its intended owner.
Cause
How does it happen
The application includes the PII data in an error message that is not properly handled. Unhandled error
messages are often written to logs, exposed in outputs such as terminals which are observed by
management software (hypervisors, dockers), and reflected to users in error messages.
General Recommendations
How to avoid it
1. Encrypt PII in transit and at rest
2. Avoid exposing PII when it's not intended, e.g., in logs, URLs, or error messages
3. Demonstrate only partial data in an unauthenticated context, e.g., mask the data and show only
several initial and trailing characters
4. Refrain from sending PII to remote servers without justified business requirements and applying
proper encryption
5. Refrain from writing PII to the body of errors
Source Code Examples
JavaScript
Throwing an Exception with Sensitive PII in Message
app.post('profile/ssn/update', (req, res) => {
const { ssn } = req.body;
const user = getCurrentUser(req);
if (validateSSN(ssn)) {
throw new Error(`${user.id} - Invalid SSN or SSN already in use - ${ssn}`);
// Handle error
}
// Continue
}
Throwing an Exception without Any Sensitive PII in the Error Message
app.post('profile/ssn/update', (req, res) => {
const { ssn } = req.body;
const user = getCurrentUser(req);
PAGE 186 OF 201
if (validateSSN(ssn)) {
throw new Error(`${user.id} - Invalid SSN or SSN already in use.`);
// Handle error
}
// Continue
}
PAGE 187 OF 201
Privacy Violation in Logs
Risk
What might happen
PII (Personal Identifiable Information) is a loosely defined set of data that can potentially be used to
directly identify an individual (e.g. a passport number, e-mail address, phone number) or indirectly via a
narrow proximity of an individual (e.g. date of birth, gender and city of residence). The broader definition
of PII also includes health-related information, protected legal records and more. Exposure of this
information can cause great harm to individuals, as it can be used to perform identity theft and
impersonation, as well as extortion and personal harm. PII is enforced in various ways and has no single
global standard, but protection of PII is strictly enforced by regulations such as GDPR, CCPA, The U.S.
Privacy Act and more. PII data must be protected in transit, exposed as little as possible, and rarely
shared with any external entity, except for its intended owner.
Cause
How does it happen
The application writes the PII into a log file in unaltered form. In the case the logs are not encrypted,
periodically purged, and access to them is not appropriately restricted, then PII will be exposed in these
logs.
General Recommendations
How to avoid it
1. Encrypt PII in transit and at rest
2. Avoid exposing PII when it's not intended, e.g., in logs, URLs, or error messages
3. Demonstrate only partial data in an unauthenticated context, e.g., mask the data and show only
several initial and trailing characters
4. Refrain from sending PII to remote servers without justified business requirements and applying
proper encryption
5. Avoid logging sensitive data of any sort - if required, consider masking the data such that it is not
usable, but can help in understanding errors
Source Code Examples
JavaScript
Logging Sensitive PII
app.post('profile/ssn/update', (req, res) => {
const { ssn } = req.body;
const user = getCurrentUser(req);
if (validateSSN(ssn)) {
logger.warn(`${user.id} used invalid SSN or SSN already in use: ${ssn}`);
// Handle rejection
}
// Continue
}
Logging without Sensitive PII
app.post('profile/ssn/update', (req, res) => {
const { ssn } = req.body;
PAGE 188 OF 201
const user = getCurrentUser(req);
if (validateSSN(ssn)) {
logger.warn(`${user.id} used invalid SSN or SSN already in use`);
// Handle rejection
}
// Continue
}
PAGE 189 OF 201
Privacy Violation in URL
Risk
What might happen
PII (Personal Identifiable Information) is a loosely defined set of data that can potentially be used to
directly identify an individual (e.g. a passport number, e-mail address, phone number) or indirectly via a
narrow proximity of an individual (e.g. date of birth, gender and city of residence). The broader definition
of PII also includes health-related information, protected legal records and more. Exposure of this
information can cause great harm to individuals, as it can be used to perform identity theft and
impersonation, as well as extortion and personal harm. PII is enforced in various ways and has no single
global standard, but protection of PII is strictly enforced by regulations such as GDPR, CCPA, The U.S.
Privacy Act and more. PII data must be protected in transit, exposed as little as possible, and rarely
shared with any external entity, except for its intended owner.
Cause
How does it happen
The application interacts with PII through URLs. PII transferred in URLs is more likely to be cached by
browsers, server access logs and intermediaries such as proxies or Web Application Firewalls (WAF),
where this data would remain exposed to anyone with access.
General Recommendations
How to avoid it
1. Encrypt PII in transit and at rest
2. Avoid exposing PII when it's not intended, e.g., in logs, URLs, or error messages
3. Demonstrate only partial data in an unauthenticated context, e.g., mask the data and show only
several initial and trailing characters
4. Refrain from sending PII to remote servers without justified business requirements and applying
proper encryption
5. When transmitting sensitive information over HTTPS, transfer them using the request's body or
headers, as those elements of an HTTP request are not intended to be cached by various
intermediaries.
Source Code Examples
JavaScript
Sending Sensitive PII in a URL
function getUserInfo(user) {
const first_name = user.first_name;
const last_name = user.last_name;
const ssn = user.ssn;
const url = API_HOST +
`/api/get_info?fname=${first_name}&last_name=${last_name}&ssn=${ssn}`;
fetch(url).then(
// Handle response
);
}
Sending Sensitive Information in POST Body
PAGE 190 OF 201
function getUserInfo(user) {
const data = JSON.stringify({
first_name: user.first_name,
last_name: user.last_name,
ssn: user.ssn
});
const options = {
hostname: API_HOST,
path: '/api/get_info',
method: 'POST'
};
const req = https.request(options, (response) => {
// handlers for response
});
req.write(data);
req.end();
}
PAGE 191 OF 201
Potential Clickjacking on Legacy Browsers
Risk
What might happen
Clickjacking attacks allow an attacker to "hijack" a user's mouse clicks on a webpage, by invisibly framing
the application, and superimposing it in front of a bogus site. When the user is convinced to click on the
bogus website, e.g. on a link or a button, the user's mouse is actually clicking on the target webpage,
despite being invisible.
This could allow the attacker to craft an overlay that, when clicked, would lead the user to perform
undesirable actions in the vulnerable application, e.g. enabling the user's webcam, deleting all the
user's records, changing the user's settings, or causing clickfraud.
Cause
How does it happen
The root cause of vulnerability to a clickjacking attack, is that the application's web pages can be loaded
into a frame of another website. The application does not implement a proper frame-busting script, that
would prevent the page from being loaded into another frame. Note that there are many types of
simplistic redirection scripts that still leave the application vulnerable to clickjacking techniques, and
should not be used.
When dealing with modern browsers, applications mitigate this vulnerability by issuing appropriate
Content-Security-Policy or X-Frame-Options headers to indicate to the browser to disallow framing.
However, many legacy browsers do not support this feature, and require a more manual approach by
implementing a mitigation in Javascript. To ensure legacy support, a framebusting script is required.
General Recommendations
How to avoid it
Generic Guidance:
 Define and implement a a Content Security Policy (CSP) on the server side, including a frameancestors
directive. Enforce the CSP on all relevant webpages.
 If certain webpages are required to be loaded into a frame, define a specific, whitelisted target
URL.
 Alternatively, return a "X-Frame-Options" header on all HTTP responses. If it is necessary to allow
a particular webpage to be loaded into a frame, define a specific, whitelisted target URL.
 For legacy support, implement framebusting code using Javascript and CSS to ensure that, if a
page is framed, it is never displayed, and attempt to navigate into the frame to prevent attack.
Even if navigation fails, the page is not displayed and is therefore not interactive, mitigating
potential clickjacking attacks.
Specific Recommendations:
 Implement a proper framebuster script on the client, that is not vulnerable to frame-busterbusting
attacks.
o Code should first disable the UI, such that even if frame-busting is successfully evaded, the
UI cannot be clicked. This can be done by setting the CSS value of the "display" attribute
to "none" on either the "body" or "html" tags. This is done because, if a frame attempts to
redirect and become the parent, the malicious parent can still prevent redirection via
various techniques.
o Code should then determine whether no framing occurs by comparing self === top; if the
result is true, can the UI be enabled. If it is false, attempt to navigate away from the
framing page by setting the top.location attribute to self.location.
Source Code Examples
JavaScript
Clickjackable Webpage
PAGE 192 OF 201
<html>
<body>
<button onclick="clicked();">
Click here if you love ducks
</button>
</body>
</html>
Bustable Framebuster
<html>
<head>
<script>
if ( window.self.location != window.top.location ) {
window.top.location = window.self.location;
}
</script>
</head>
<body>
<button onclick="clicked();">
Click here if you love ducks
</button>
</body>
</html>
Proper Framebusterbusterbusting
<html>
<head>
<style> html {display : none; } </style>
<script>
if ( self === top ) {
document.documentElement.style.display = 'block';
}
else {
top.location = self.location;
}
</script>
</head>
<body>
<button onclick="clicked();">
Click here if you love ducks
</button>
</body>
</html>
PAGE 193 OF 201
Secret Leak in URL
Risk
What might happen
Secrets are a variety of values that may provide access to data or functionality, and should be protected
at all times when used. Secrets come in many forms - passwords, API keys, encryption keys, session
tokens and more. Exposing a secret to anyone would allow them dangerous access to any and all
resources these secrets protect. An attacker may obtain a leaked secret, which provides them with
access to accounts, services, or confidential data.
Cause
How does it happen
The application interacts with secrets through URLs. Secrets transferred in URLs are more likely to be
cached by browsers, server access logs and intermediaries such as proxies or Web Application Firewalls
(WAF), where they would remain exposed to anyone with access.
General Recommendations
How to avoid it
1. Encrypt secrets in transit and at rest
2. Use dedicated secret storage software or hardware
3. Refrain from exposing secrets anywhere without justified business requirements
4. When transmitting secrets over HTTPS, transfer them using the request's body or headers, as
those elements of an HTTP request are not intended to be cached by various mechanisms and
intermediaries.
Source Code Examples
JavaScript
Authenticate to Another Server with Credentials in URL
function authenticateToServer(username, password) {
const url = SERVER_HOSTNAME + `/authenticate?username=${username}&password=${password}`;
fetch(url).then(
// Handle response
);
}
Authenticate to Another Server with a POST Request
function validatePAN(username, password) {
const data = querystring.stringify({
username : username,
password : password
});
const options = {
hostname: SERVER_HOSTNAME,
path: '/authenticate',
method: 'POST',
// .. //
};
const req = https.request(options, (response) => {
PAGE 194 OF 201
// Handle response
});
req.write(data);
req.end();
}
PAGE 195 OF 201
Secret Leak in Logs
Risk
What might happen
Secrets are a variety of values that may provide access to data or functionality, and should be protected
at all times when used. Secrets come in many forms - passwords, API keys, encryption keys, session
tokens and more. Exposing a secret to anyone would allow them dangerous access to any and all
resources these secrets protect. An attacker may obtain a leaked secret, which provides them with
access to accounts, services, or confidential data.
Cause
How does it happen
The application writes the secret into a log file in clear text. In the case the logs are not encrypted,
periodically purged, and access to them is not appropriately restricted, this secret may be exposed.
General Recommendations
How to avoid it
1. Encrypt secrets in transit and at rest
2. Use dedicated secret storage software or hardware
3. Refrain from exposing secrets anywhere without justified business requirements
4. Avoid logging sensitive data of any sort - if required, consider masking the data such that it is not
usable, but can help in understanding errors
Source Code Examples
JavaScript
Writing Passwords to Log
app.post('profile/password/update', (req, res) => {
const { password } = req.body;
const user = getCurrentUser(req);
if (validatePasswordHistory(user, password) {
logger.warn(`${user.name} attempted to reuse old password ${password}`);
// Handle rejection
}
// Continue
}
Logging Password Error without Logging The Password
app.post('profile/password/update', (req, res) => {
const { password } = req.body;
const user = getCurrentUser(req);
if (validatePasswordHistory(user, password) {
logger.warn(`${user.name} attempted to reuse old password!`);
// Handle rejection
}
// Continue
}
PAGE 196 OF 201
PAGE 197 OF 201
Unsafe Use Of Target blank
Risk
What might happen
An unsuspecting user might click a vulnerable legitimate-looking link, prepared by an attacker, that leads
to a malicious page. The new page that opens can redirect the original page to another malicious page
and abuse the trust of the user to create a very convincing phishing attack.
Cause
How does it happen
When opening a new page using an HTML element with the "target" attribute (with any value), or with
window.open() within JavaScript, the new page has some access to the original page through the
window.opener object. This may allow redirection to a malicious phishing page.
General Recommendations
How to avoid it
For HTML:
 Do not set the "target" attribute (with any value) for links created by users unless required.
 If required, when using the "target" attribute, also set the "rel" attribute as “noopener noreferrer”:
o “noopener” for Chrome and Opera
o “noreferrer” for Firefox and old browsers
o No similar solution for Safari
For JavaScript:
 When invoking an untrusted new window using "var newWindow = window.open()", set
"newWindow.opener=null" before setting "newWindow.location" to a potentially untrusted site,
such that when the new site is open in the new window, it has no access to its original "opener"
attribute
Source Code Examples
JavaScript
Unsafe Use of Window.Open()
function newWindowOpener(untrustedURL) {
var newWindow=window.open();
newWindow.location=untrustedURL;
}
Safe Use of Window.Open()
function newWindowOpenerSafe(untrustedURL) {
var newWindow=window.open();
newWindow.opener=null;
newWindow.location=untrustedURL;
}
PAGE 198 OF 201
Use of Insufficiently Random Values
Risk
What might happen
Random values are often used as a mechanism to prevent malicious users from knowing or predicting a
given value, such as a password, encryption key, or session identifier. Depending on what this random
value is used for, an attacker would be able to predict the next numbers generated, or previously
generated values, based on sources often used to derive certain randomness; however, while they may
seem random, large statistical samples would demonstrate that they are insufficiently random, producing
a much smaller space of possible "random" values than a truly random sample would. This could enable
an attacker to derive or guess this value, and thus hijack another user's session, impersonate another
user, or crack an encryption key (depending on what the pseudo-random value was used for).
Cause
How does it happen
The application uses a weak method of generating pseudo-random values, such that other numbers could
be determined from a relatively small sample size. Since the pseudo-random number generator used is
designed for statistically uniform distribution of values, it is approximately deterministic. Thus, after
collecting a few generated values, it would be possible for an attacker to calculate past or future values.
Specifically, if this pseudo-random value is used in any security context, such as one-time passwords,
keys, secret identifiers or salts - an attacker would likely be able to predict the next value generated and
steal it, or guess a previously generated value and spoof its original intent.
General Recommendations
How to avoid it
 Always use a cryptographically secure pseudo-random number generator, instead of basic random
methods, particularly when dealing with a security context
 Use the cryptorandom generator that is built-in to your language or platform, and ensure it is
securely seeded. Do not seed the generator with a weak, non-random seed. (In most cases, the
default is securely random).
 Ensure you use a long enough random value, thus making brute-force attacks unfeasible.
Source Code Examples
JavaScript
Use of Math.Random() to Obtain Value Between Min and Max
Math.floor(Math.Random() * MAX_RANGE - MIN_RANGE + 1)) + MIN_RANGE;
Use of crypto.randomBytes()
const crypto = require('crypto');
crypto.randomBytes(256, (err, buf) => {
if (err) throw err;
// Use random bytes
});
PAGE 199 OF 201
PAGE 200 OF 201
React Deprecated
Risk
What might happen
Referencing deprecated modules can cause an application to be exposed to known vulnerabilities, that
have been publicly reported and already fixed. A common attack technique is to scan applications for
these known vulnerabilities, and then exploit the application through these deprecated versions.
However, even if deprecated code is used in a way that is completely secure, its very use and inclusion in
the code base would encourage developers to re-use the deprecated element in the future, potentially
leaving the application vulnerable to attack, which is why deprecated code should be eliminated from the
code-base as a matter of practice.
Note that the actual risk involved depends on the specifics of any known vulnerabilities in older versions.
Use of a deprecated API on client code may leave users vulnerable to browser-based attacks; this is
exacerbated by the fact client-side code is available to any attacker with client access, who may be able
to trivially detect use of this deprecated API.
Cause
How does it happen
The application references code elements that have been declared as deprecated. This could include
classes, functions, methods, properties, modules, or obsolete library versions that are either out of date
by version, or have been entirely deprecated. It is likely that the code that references the obsolete
element was developed before it was declared as obsolete, and in the meantime the referenced code was
updated.
General Recommendations
How to avoid it
 Always prefer to use the most updated versions of libraries, packages, and other dependancies.
 Do not use or reference any class, method, function, property, or other element that has been
declared deprecated.
Source Code Examples
JavaScript
ReactJS - Using a Deprecated Method to Interact with DOM
// Using findDOMNode to access a component is highly discouraged, because it breaks React
component abstraction by treating it like a normal Javascript DOM object; this may result in
unexpected or dangerous behavior
ReactDOM.findDOMNode(component);
PAGE 201 OF 201
Scanned Languages
Language Hash Number Change Date
JavaScript 5920256227382477 8/13/2026
VbScript 1177508680479543 8/13/2026
Common 0380925953847398 8/13/2026