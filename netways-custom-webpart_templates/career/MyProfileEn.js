(function () {
    try {
        window.__jobDash = window.__jobDash || {};
        window.__jobDash.loadedAt = new Date().toISOString();
        window.__jobDash.location = String(window.location && window.location.href ? window.location.href : "");
    } catch (e) {
        console.error(e);
    }

    console.log("Employee card customScript loaded", (window.__jobDash && window.__jobDash.loadedAt) ? window.__jobDash.loadedAt : "");

    const MAX_MB = 5;

    const LIST_NAME = "Employee Details";
    const LOOKUP_INTERNAL_NAME = "Resume";



    const { origin, pathname } = window.location;

    // Extract "/sites/Dev-DubaiHealth" or "/sites/UAT-DubaiHealth"
    const siteMatch = pathname.match(/^\/sites\/[^/]+/i);
    if (!siteMatch) {
        throw new Error("Cannot determine SharePoint site path");
    }

    const SITE_BASE = origin + siteMatch[0];
    const SITE_BASE_REL = siteMatch[0]; // for server-relative URLs

    const ASSETS_BASE = SITE_BASE_REL + "/Assets/DubaiHealth";

    // Keep English as-is (same as your current logic)
    const BASE_URL = SITE_BASE + "/English/admin/ManageCareer";
    const JOB_DETAILS_BASE_URL = SITE_BASE + "/English/Career";
    const LIB_SERVER_RELATIVE_URL = SITE_BASE_REL + "/English/admin/ManageCareer/MyResume";

    function sanitizeFilePart(s) {
        return String(s || "")
            .replace(/[~"#%&*:<>?\/\\{|}]+/g, " ")
            .replace(/\s+/g, " ")
            .trim()
            .replace(/\s/g, "_");
    }

    function toAbsoluteUrl(serverRelativeUrl) {
        const origin = window.location.origin;
        const rel = String(serverRelativeUrl || '').trim();
        if (!rel) return '';
        if (/^https?:\/\//i.test(rel)) return rel;
        return origin.replace(/\/$/, '') + (rel.startsWith('/') ? rel : '/' + rel);
    }

    function toDownloadUrl(serverRelativeUrl) {
        const absolute = toAbsoluteUrl(serverRelativeUrl);
        if (!absolute) return '';
        return absolute + (absolute.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
    }

    let allJobs = [];
    let savedInterested = [];
    let savedVacancyIds = [];
    let vacanciesStatusInternalName = "Status";
    let vacanciesTitleInternalName = "Title";
    let vacanciesTitleIsLookup = false;
    let vacanciesClosingDateInternalName = "";
    let loggedVacancyFvtKeys = false;
    let defaultStatusBoxHtml = "";
    initDashboard();

    function jobDetailsHref(jobId) {
        const id = String(jobId || "").trim();
        return JOB_DETAILS_BASE_URL + "/SitePages/JobDetails.aspx?JobID=" + encodeURIComponent(id);
    }

    async function initDashboard() {
        try {
            const status = document.getElementById('status-job-section');
            defaultStatusBoxHtml = status ? (status.innerHTML || "") : "";
        } catch (e) {
            console.error(e);
        }

        try {
            autoFillEmployeeDetails();
        } catch (e) {
            console.error(e);
        }

        document.querySelectorAll('.nav-toggle').forEach(header => {
            header.addEventListener('click', function () {
                const group = this.parentElement;
                const willOpen = !group.classList.contains('open');
                group.classList.toggle('open');

                try {
                    const nav = this.closest('.side-nav.my-prof-details');
                    if (nav) {
                        if (willOpen) {
                            nav.classList.add('jobs-open');
                            const savedItem = nav.querySelector(".nav-item[data-target='job-section'][data-filter='Saved']");
                            if (savedItem) savedItem.click();
                        } else {
                            nav.classList.remove('jobs-open');
                            const profileItem = nav.querySelector(".nav-item[data-target='profile-section']");
                            if (profileItem) profileItem.click();
                        }
                    }
                } catch (e) {
                    console.error(e);
                }
            });
        });

        const navItems = document.querySelectorAll('.my-prof-details .nav-item');

        navItems.forEach(item => {
            item.addEventListener('click', async function () {

                // ACTIVE CLASS FIX
                navItems.forEach(i => i.classList.remove('active'));
                this.classList.add('active');

                const targetId = this.getAttribute('data-target');

                document.querySelectorAll('.content-pane').forEach(p =>
                    p.classList.remove('active')
                );

                document.getElementById(targetId).classList.add('active');

                try {
                    if (targetId !== 'job-section') {
                        document.querySelectorAll('.my-prof-details .nav-group.open').forEach(g => g.classList.remove('open'));
                        const nav = document.querySelector('.side-nav.my-prof-details');
                        if (nav) nav.classList.remove('jobs-open');
                    } else {
                        const myJobsGroup = this.closest('.nav-group');
                        if (myJobsGroup && !myJobsGroup.classList.contains('open')) {
                            myJobsGroup.classList.add('open');
                        }
                        const nav = document.querySelector('.side-nav.my-prof-details');
                        if (nav) nav.classList.add('jobs-open');
                    }
                } catch (e) {
                    console.error(e);
                }

                if (targetId === 'job-section') {

                    const filter = this.getAttribute('data-filter');
                    const status = document.getElementById('status-job-section');
                    status.style.display = 'block';

                    if (filter === 'Applied') {
                        status.innerHTML = `<div class="d-flex flex-column">

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">1</span>
<div class="status-label mx-3">Recieved</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The application has been submitted but has not yet been reviewed.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">2</span>
<div class="status-label mx-3">Under Process with HR</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The application is currently under process with HR.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">3</span>
<div class="status-label mx-3">Under Evaluation</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The application is currently being reviewed by Evaluator.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">4</span>
<div class="status-label mx-3">Shortlisted for Interview</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The applicant progressed to the interview stage.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">5</span>
<div class="status-label mx-3">Selected</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The applicant successfully passed the interview stage.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">6</span>
<div class="status-label mx-3">Approved</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The applicant accepted the offer for the new role.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">7</span>
<div class="status-label mx-3">Declined</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The applicant declined the offer.</span>
</div>

<div class="status-job d-flex justify-content-between align-items-center">
<div class="d-flex ga-4">
<span class="statuscount">8</span>
<div class="status-label mx-3">Try Again</div>
</div>
 <img src="${ASSETS_BASE}/images/information.png" class="img-info">
<span class="info">The applicant was not considered for this role but is encouraged to apply for other opportunities.</span>
</div>

</div>`;
                    } else {
                        status.innerHTML = defaultStatusBoxHtml;
                    }

                    document.getElementById('job-title-display').innerText = `${filter} Jobs`;

                    await loadJobs(filter);

                } else {
                    const status = document.getElementById('status-job-section');
                    if (status) status.style.display = 'none';
                }

            });
        });
    }
    let __popupOriginalParent = null;
    let __popupOriginalNextSibling = null;
    window.showSuccessDialog = function (title, message, isArabic) {
        const popup = document.getElementById("Popup-job-apply");
        if (!popup) return;
        const hasTitle = String(title || "").trim() !== "";
        const hasMessage = message !== null && message !== undefined && String(message || "").trim() !== "";
        if (!hasTitle && !hasMessage) {
            popup.style.display = "none";
            return;
        }

        if (!__popupOriginalParent) {
            __popupOriginalParent = popup.parentNode;
            __popupOriginalNextSibling = popup.nextSibling;
        }

        if (popup.parentNode !== document.body) {
            document.body.appendChild(popup);
        }

        if (!popup.__myProfileCloseButtonsBound) {
            popup.querySelectorAll(".btn-close, .btn-done").forEach(function (button) {
                button.addEventListener("click", function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                    window.closeSuccessDialog && window.closeSuccessDialog();
                });
            });
            popup.__myProfileCloseButtonsBound = true;
        }

        const titleEl = popup.querySelector("#dialogTitle");
        const msgEl = popup.querySelector("#dialogMessage");

        if (titleEl) titleEl.textContent = String(title || '').trim() || (isArabic ? 'تم' : 'Done');
        if (msgEl) {
            msgEl.textContent = String(message || '').trim();
            msgEl.style.whiteSpace = "pre-line";
        }

        popup.style.display = "flex";
        popup.style.position = "fixed";
        popup.style.inset = "0";
        popup.style.background = "rgba(0, 0, 0, 0.4)";
        popup.style.zIndex = "10000";
        popup.style.justifyContent = "center";
        popup.style.alignItems = "center";

        const inner = popup.querySelector('.popup-scroll-inner');
        if (inner) {
            inner.style.position = 'relative';
            inner.style.top = 'auto';
            inner.style.left = 'auto';
            inner.style.transform = 'none';
        }
    };

    window.closeSuccessDialog = function () {
        const popup = document.getElementById("Popup-job-apply");
        if (!popup) return;
        popup.style.display = "none";

        try {
            if (__popupOriginalParent) {
                if (__popupOriginalNextSibling) {
                    __popupOriginalParent.insertBefore(popup, __popupOriginalNextSibling);
                } else {
                    __popupOriginalParent.appendChild(popup);
                }
            }
        } catch (e) { }
    };

    if (!window.__myProfilePopupCloseBound) {
        document.addEventListener("click", function (e) {
            const eventTarget = e.target && e.target.nodeType === 1
                ? e.target
                : (e.target && e.target.parentElement ? e.target.parentElement : null);
            const target = eventTarget && eventTarget.closest
                ? eventTarget.closest("#Popup-job-apply .btn-close, #Popup-job-apply .btn-done")
                : null;
            if (!target) return;

            e.preventDefault();
            e.stopPropagation();
            window.closeSuccessDialog && window.closeSuccessDialog();
        }, true);
        window.__myProfilePopupCloseBound = true;
    }

    async function autoFillEmployeeDetails() {
        try {
            const user = await getCurrentUser();
            const userName = user.Title || "";
            const userEmail = user.Email || user.email || "";
            const userId = user.UserId.NameId != null ? String(user.UserId.NameId) : "";

            let attempts = 0;
            const interval = setInterval(() => {
                const nameEl = document.getElementById('empName');
                const emailEl = document.getElementById('empEmail');
                const idEl = document.getElementById('empId');
                const photoEl = document.getElementById('empPhoto');

                if (nameEl && emailEl && idEl && photoEl) {
                    nameEl.textContent = userName;
                    emailEl.textContent = userEmail;
                    idEl.textContent = userId;

                    if (userEmail) {
                        const photoUrl = window.location.origin.replace(/\/$/, "") +
                            "/_layouts/15/userphoto.aspx?size=L&accountname=" + encodeURIComponent(userEmail);

                        // Show loader, hide placeholder
                        const loader = document.getElementById('empPhotoLoader');
                        const placeholder = document.getElementById('empPhotoPlaceholder');
                        if (loader) loader.style.display = 'flex';
                        if (placeholder) placeholder.style.display = 'none';
                        photoEl.style.display = 'none';

                        photoEl.onload = function () {
                            photoEl.style.display = 'block';
                            if (loader) loader.style.display = 'none';
                            if (placeholder) placeholder.style.display = 'none';
                        };

                        photoEl.onerror = function () {
                            photoEl.style.display = 'none';
                            if (loader) loader.style.display = 'none';
                            if (placeholder) placeholder.style.display = 'flex';
                        };

                        photoEl.src = photoUrl;
                    } else {
                        // No email, show placeholder
                        const loader = document.getElementById('empPhotoLoader');
                        const placeholder = document.getElementById('empPhotoPlaceholder');
                        if (loader) loader.style.display = 'none';
                        if (placeholder) placeholder.style.display = 'flex';
                        photoEl.style.display = 'none';
                    }

                    clearInterval(interval);
                }

                attempts++;
                if (attempts > 10) {
                    clearInterval(interval);
                }
            }, 500);

            // Upsert Employee Details list record with current user info on page load
            if (userId) {
                try {
                    const digest = await spDigest();
                    const safeId = userId.replace(/'/g, "''");
                    const existing = await spJson(
                        webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
                        "?$select=Id&$filter=EmployeeID eq '" + safeId + "'&$top=1",
                        { method: "GET" }
                    );
                    const itemData = {
                        Title: userName,
                        EmployeeName: userName,
                        EmployeeID: userId,
                        Email: userEmail
                    };
                    if (existing && existing.value && existing.value.length > 0) {
                        const itemId = existing.value[0].Id;
                        await spJson(
                            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" + itemId + ")",
                            {
                                method: "POST",
                                headers: {
                                    "Content-Type": "application/json;odata=nometadata",
                                    "X-RequestDigest": digest,
                                    "X-HTTP-Method": "MERGE",
                                    "IF-MATCH": "*"
                                },
                                body: JSON.stringify(itemData)
                            }
                        );
                    } else {
                        await spJson(
                            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items",
                            {
                                method: "POST",
                                headers: {
                                    "Content-Type": "application/json;odata=nometadata",
                                    "X-RequestDigest": digest
                                },
                                body: JSON.stringify(itemData)
                            }
                        );
                    }
                } catch (e) {
                    console.error('[EmployeeDetails] upsert failed', e);
                }
            }
        } catch (e) {
            console.error(e);
        }
    }

    let currentLoadRequestId = 0;

    async function loadJobs(filterType) {
        const requestId = ++currentLoadRequestId;
        const container = document.getElementById('jobListContainer');
        container.innerHTML = "<p>Loading jobs...</p>";

        try {
            console.log("[Jobs] loadJobs", { filterType, requestId, cached: allJobs.length });
            const user = await getCurrentUser();
            if (filterType === "Saved") {

                if (requestId !== currentLoadRequestId) return;

                const employeeIdText = String(user && user.UserId.NameId != null ? user.UserId.NameId : "");

                const interestedRes = await spJson(
                    webUrl() +
                    "/_api/web/lists/getbytitle('Interested Jobs')/items" +
                    "?$select=Id,JobID,EmployeeID" +
                    "&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'",
                    { method: "GET" }
                );
                if (requestId !== currentLoadRequestId) return;

                savedInterested = interestedRes.value || [];
                savedVacancyIds = Array.from(new Set(savedInterested.map(x => String(x.JobID || "").trim()).filter(Boolean)));

                try {
                    window.__jobDash = window.__jobDash || {};
                    window.__jobDash.savedInterested = savedInterested;
                    window.__jobDash.savedVacancyIds = savedVacancyIds;
                } catch (e) {
                    console.error(e);
                }

                await ensureVacanciesForVacancyIds(savedVacancyIds);
                if (requestId !== currentLoadRequestId) return;

                renderFilteredJobs(filterType);
                return;
            }

            if (allJobs.length === 0) {
                if (requestId !== currentLoadRequestId) return;
                const employeeIdText = String(user && user.UserId.NameId != null ? user.UserId.NameId : "");


                const res = await fetch(
                    `${BASE_URL}/_api/web/lists/getbytitle('Employee Job')/items` +
                    `?$select=Id,Title,Status,AppliedDate,IsFavorite,Modified,JobID/Id,JobID/Title,JobIDId` +
                    `&$expand=JobID` +
                    "&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'",
                    {
                        headers: { "Accept": "application/json;odata=nometadata" }
                    }
                );
                const data = await res.json();
                if (requestId !== currentLoadRequestId) return;

                allJobs = data.value || [];
                console.log("[Jobs] fetched Employee Job", { count: allJobs.length });
            }

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.allJobs = allJobs;
                window.__jobDash.jobIdsRaw = allJobs.map(j => j.JobID);
                window.__jobDash.jobIDs = allJobs.map(j => {
                    const fromId = (typeof j.JobIDId === "number" || typeof j.JobIDId === "string") ? j.JobIDId : null;
                    const fromObj = j.JobID && (typeof j.JobID.Id === "number" || typeof j.JobID.Id === "string") ? j.JobID.Id : null;
                    const vId = fromId != null ? fromId : fromObj;
                    return vId != null ? String(vId).trim() : "";
                }).filter(Boolean);
            } catch (e) {
                console.error(e);
            }

            await ensureVacanciesForJobs(allJobs);
            if (requestId !== currentLoadRequestId) return;

            renderFilteredJobs(filterType);
        } catch (e) {
            if (requestId !== currentLoadRequestId) return;
            console.error("[Jobs] loadJobs error", e);
            container.innerHTML = "Error loading jobs.";
        }
    }

    let vacanciesByJobId = {};

    function getFieldText(v) {
        if (v == null) return "";
        if (typeof v === "string" || typeof v === "number") return String(v);
        if (Array.isArray(v)) return v.map(getFieldText).filter(Boolean).join(", ");
        if (v && typeof v === "object" && Array.isArray(v.results)) return v.results.map(getFieldText).filter(Boolean).join(", ");
        return String(v);
    }

    function getVacancyStatusText(v) {
        if (!v) return "";

        // Check if the job is deactivated
        if (v.IsActive === false || v.IsActive === "false" || v.IsActive === 0) {
            return "Deactivated";
        }

        const direct =
            getFieldText(v[vacanciesStatusInternalName]) ||
            getFieldText(v.Status);

        if (direct) return direct;

        const fvt = v.FieldValuesAsText;
        if (fvt && typeof fvt === "object") {
            const byKnown =
                getFieldText(fvt[vacanciesStatusInternalName]) ||
                getFieldText(fvt.Status);

            if (byKnown) return byKnown;

            const key = Object.keys(fvt).find(k => k && String(k).toLowerCase().includes("status") && getFieldText(fvt[k]));
            if (key) return getFieldText(fvt[key]);
        }

        if (!loggedVacancyFvtKeys && v && v.FieldValuesAsText) {
            loggedVacancyFvtKeys = true;
            try {
                console.log("[Vacancies] FieldValuesAsText keys", Object.keys(v.FieldValuesAsText));
                console.log("[Vacancies] FieldValuesAsText sample", v.FieldValuesAsText);
            } catch (e) {
                console.error(e);
            }
        }

        return "";
    }

    async function ensureVacancyFieldValuesAsText(v) {
        try {
            if (!v || !v.Id) return;
            if (v.FieldValuesAsText && typeof v.FieldValuesAsText === "object") return;

            const fvt = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/items(" + v.Id + ")/FieldValuesAsText",
                { method: "GET" }
            );

            if (fvt && typeof fvt === "object") v.FieldValuesAsText = fvt;

            if (!loggedVacancyFvtKeys && v && v.FieldValuesAsText) {
                loggedVacancyFvtKeys = true;
                try {
                    console.log("[Vacancies] FieldValuesAsText keys", Object.keys(v.FieldValuesAsText));
                    console.log("[Vacancies] FieldValuesAsText sample", v.FieldValuesAsText);
                } catch (e) {
                    console.error(e);
                }
            }
        } catch (e) {
            console.error(e);
        }
    }

    async function ensureVacanciesStatusInternalName() {
        if (vacanciesStatusInternalName && vacanciesStatusInternalName !== "Status") return vacanciesStatusInternalName;

        try {
            const fields = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName",
                { method: "GET" }
            );

            const match = (fields.value || []).find(f => String(f.Title || "").toLowerCase().indexOf("status") !== -1);
            if (match && match.InternalName) vacanciesStatusInternalName = match.InternalName;
        } catch (e) {
            console.error(e);
        }

        return vacanciesStatusInternalName;
    }

    async function ensureVacanciesTitleInternalName() {
        if (vacanciesTitleInternalName && vacanciesTitleInternalName !== "Title") return vacanciesTitleInternalName;

        try {
            const fields = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName",
                { method: "GET" }
            );

            const preferredTitles = [
                "jobid: title",
                "job id: title",
                "jobid title",
                "job id title"
            ];

            const lower = (fields.value || []).map(f => ({
                Title: f.Title,
                InternalName: f.InternalName,
                t: String(f.Title || "").toLowerCase().trim()
            }));

            let match = lower.find(f => preferredTitles.includes(f.t));

            if (!match) {
                match = lower.find(f => f.t.includes("job") && f.t.includes("title") && f.InternalName);
            }

            if (match && match.InternalName) vacanciesTitleInternalName = match.InternalName;

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.vacanciesTitleInternalName = vacanciesTitleInternalName;
            } catch (e) {
                console.error(e);
            }
        } catch (e) {
            console.error(e);
        }

        return vacanciesTitleInternalName;
    }

    async function ensureVacanciesClosingDateInternalName() {
        if (vacanciesClosingDateInternalName) return vacanciesClosingDateInternalName;

        try {
            const fields = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/fields?$select=Title,InternalName,TypeAsString",
                { method: "GET" }
            );

            const candidates = (fields.value || [])
                .map(f => ({
                    Title: f.Title,
                    InternalName: f.InternalName,
                    TypeAsString: f.TypeAsString,
                    t: String(f.Title || "").toLowerCase().trim()
                }))
                .filter(f => String(f.TypeAsString || "").toLowerCase().indexOf("datetime") !== -1);

            const match = candidates.find(f => f.t.includes("closing")) ||
                candidates.find(f => f.t.includes("close") && f.t.includes("date")) ||
                candidates.find(f => f.t.includes("end") && f.t.includes("date"));

            vacanciesClosingDateInternalName = match && match.InternalName ? match.InternalName : "";

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.vacanciesClosingDateInternalName = vacanciesClosingDateInternalName;
            } catch (e) {
                console.error(e);
            }
        } catch (e) {
            console.error(e);
        }

        return vacanciesClosingDateInternalName;
    }

    async function getVacanciesFieldType(internalName) {
        try {
            const f = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/fields/getbyinternalnameortitle('" +
                encodeURIComponent(internalName) +
                "')?$select=InternalName,TypeAsString",
                { method: "GET" }
            );
            return f && f.TypeAsString ? String(f.TypeAsString) : "";
        } catch (e) {
            console.error(e);
            return "";
        }
    }

    async function debugVacanciesSample() {
        try {
            const sample = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/items" +
                "?$select=Id,Title&$top=5",
                { method: "GET" }
            );

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.vacanciesSample = sample;
            } catch (e) {
                console.error(e);
            }

            console.log("[Vacancies] sample (top 5)", sample);
        } catch (e) {
            console.error("[Vacancies] sample fetch error", e);
            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.vacanciesSampleError = String(e && e.message ? e.message : e);
            } catch (err) {
                console.error(err);
            }
        }
    }

    async function ensureVacanciesForJobs(jobs) {
        const vacancyIds = Array.from(
            new Set(
                (jobs || [])
                    .map(j => {
                        const fromId = (typeof j.JobIDId === "number" || typeof j.JobIDId === "string") ? j.JobIDId : null;
                        const fromObj = j.JobID && (typeof j.JobID.Id === "number" || typeof j.JobID.Id === "string") ? j.JobID.Id : null;
                        const vId = fromId != null ? fromId : fromObj;
                        return vId != null ? String(vId).trim() : "";
                    })
                    .filter(x => /^\d+$/.test(x))
            )
        );

        await ensureVacanciesForVacancyIds(vacancyIds);
    }

    async function ensureVacanciesForVacancyIds(vacancyIds) {
        const ids = (vacancyIds || []).map(x => String(x).trim()).filter(Boolean).filter(x => /^\d+$/.test(x));

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacancyIds = ids;
        } catch (e) {
            console.error(e);
        }

        const missing = ids.filter(id => !vacanciesByJobId[id]);
        if (!missing.length) return;

        const statusInternal = await ensureVacanciesStatusInternalName();
        const titleInternal = await ensureVacanciesTitleInternalName();
        const closingInternal = await ensureVacanciesClosingDateInternalName();

        const titleType = await getVacanciesFieldType(titleInternal);
        const titleIsLookup =
            String(titleType).toLowerCase().indexOf("lookup") !== -1 ||
            (!titleType && String(titleInternal).toLowerCase() === "jobtitle");
        vacanciesTitleIsLookup = titleIsLookup;

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesTitleType = titleType;
            window.__jobDash.vacanciesTitleIsLookup = titleIsLookup;
        } catch (e) {
            console.error(e);
        }

        try {
            window.__jobDash = window.__jobDash || {};
            window.__jobDash.vacanciesStatusInternalName = statusInternal;
            window.__jobDash.vacanciesTitleInternalName = titleInternal;
            window.__jobDash.vacanciesClosingDateInternalName = closingInternal;
        } catch (e) {
            console.error(e);
        }

        const parts = missing.map(id => "Id eq " + Number(id));
        const filter = parts.join(' or ');

        try {
            console.log("[Vacancies] fetching", { missing: missing.length, statusInternal });

            const selectParts = ["Id", statusInternal, "IsActive"];
            const expandParts = [];

            if (closingInternal) {
                selectParts.push(closingInternal);
            }

            if (vacanciesTitleIsLookup) {
                selectParts.push(titleInternal + "/Id");
                selectParts.push(titleInternal + "/Title");
                expandParts.push(titleInternal);
            } else {
                selectParts.push(titleInternal);
            }

            const res = await spJson(
                webUrl() +
                "/_api/web/lists/getbytitle('Vacancies')/items" +
                "?$select=" + selectParts.join(",") +
                (expandParts.length ? "&$expand=" + expandParts.join(",") : "") +
                (filter ? "&$filter=" + encodeURIComponent(filter) : ""),
                { method: 'GET' }
            );

            console.log("[Vacancies] fetched", (res.value || []).length);

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.lastVacanciesResponse = res;
            } catch (e) {
                console.error(e);
            }

            if (!res.value || !res.value.length) {
                await debugVacanciesSample();
            }

            for (const v of (res.value || [])) {
                const id = String(v.Id || '').trim();
                if (!id) continue;

                if (!getVacancyStatusText(v)) {
                    await ensureVacancyFieldValuesAsText(v);
                }

                vacanciesByJobId[id] = v;
            }

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.vacanciesByJobId = vacanciesByJobId;
                const firstKey = Object.keys(vacanciesByJobId || {})[0];
                window.__jobDash.sampleVacancy = firstKey ? vacanciesByJobId[firstKey] : null;
            } catch (e) {
                console.error(e);
            }
        } catch (e) {
            console.error("[Vacancies] ensureVacanciesForJobs error", e);

            try {
                window.__jobDash = window.__jobDash || {};
                window.__jobDash.lastVacanciesError = String(e && e.message ? e.message : e);
            } catch (err) {
                console.error(err);
            }
        }
    }

    function fmtDate(d) {
        try {
            const dt = d instanceof Date ? d : new Date(d);
            if (isNaN(dt.getTime())) return "";
            return new Intl.DateTimeFormat('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).format(dt);
        } catch {
            return "";
        }
    }

    function fmtSharePointDateOnly(d) {
        try {
            const raw = String(d || '').trim();
            if (!raw) return "";

            const dt = d instanceof Date ? d : new Date(raw);
            if (isNaN(dt.getTime())) return "";

            return new Intl.DateTimeFormat('en-GB', {
                day: '2-digit',
                month: 'short',
                year: 'numeric',
                timeZone: 'Asia/Dubai'
            }).format(dt);
        } catch {
            return "";
        }
    }

    function getStatusClass(statusText) {
        const status = String(statusText || "").toLowerCase().trim();
        if (status.includes("closed") || status.includes("close")) return "status-closed";
        if (status.includes("opened") || status.includes("open")) return "status-opened";
        if (status.includes("canceled") || status.includes("cancel")) return "status-canceled";
        if (status.includes("deactivated") || status.includes("deactivate")) return "status-deactivated";
        return "status-opened";
    }

    async function renderFilteredJobs(filter) {
        var currentUserDetails = await getCurrentUser();
        const container = document.getElementById('jobListContainer');

        if (filter === "Saved") {
            const ids = savedVacancyIds || [];
            if (!ids.length) {
                container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
                return;
            }

            container.innerHTML = "";

            ids.forEach(vacancyId => {
                const v = vacanciesByJobId[String(vacancyId || "").trim()] || {};

                const rawTitleVal = v[vacanciesTitleInternalName];
                const displayTitle = (
                    vacanciesTitleIsLookup
                        ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                        : (rawTitleVal != null ? String(rawTitleVal) : "")
                ) || v.Title || 'Untitled Job';

                const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
                const closingDate = fmtSharePointDateOnly(closingVal);
                const vStatus = getVacancyStatusText(v);

                const interested = (savedInterested || []).find(x => String(x.JobID || "").trim() === String(vacancyId || "").trim());
                const interestedId = interested ? interested.Id : "";

                const statusClass = getStatusClass(vStatus);
                const jobDetailsUrl = jobDetailsHref(String(vacancyId || '').trim());
                container.innerHTML += `
      <div class="employee-card mb-3 job-card" style="cursor:pointer;"
           data-id="${interestedId}"
           data-interestedid="${interestedId}"
           data-jobid="${String(vacancyId || '').trim()}">

        <div class="employee-content" style="margin-top:0;">
          <div class="job-row">
            <div class="job-left">
              <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
              <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
                <div class="job-main">
                  <div class="job-title">${displayTitle}</div>
                  <div class="job-sub">Closing Date: ${closingDate}</div>
                </div>
              </a>
            </div>

            <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
              <div class="job-right">
                <div class="status-pill ${statusClass}">${vStatus}</div>
                <div class="job-chevron">›</div>
              </div>
            </a>
          </div>
        </div>
      </div>
    `;
            });

            container.innerHTML += `
    <div style="margin-top:20px; text-align:right;">
      <button id="bulkActionBtn"
              class="cv-save"
              data-action="Delete"
              data-filter="${filter}">
        Delete
      </button>
    </div>
  `;
            return;
        }

        if (filter === "In Progress") {
            const draftJobs = (allJobs || []).filter(j => String(j.Status || "").trim() === "Draft");
            if (!draftJobs.length) {
                container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
                return;
            }

            container.innerHTML = "";

            draftJobs.forEach(job => {
                const vacancyId = (
                    (typeof job.JobIDId === "number" || typeof job.JobIDId === "string") ? String(job.JobIDId).trim() :
                        (job.JobID && (typeof job.JobID.Id === "number" || typeof job.JobID.Id === "string")) ? String(job.JobID.Id).trim() :
                            ""
                );

                const v = vacancyId ? (vacanciesByJobId[vacancyId] || {}) : {};

                const rawTitleVal = v[vacanciesTitleInternalName];
                const displayTitle = (
                    vacanciesTitleIsLookup
                        ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                        : (rawTitleVal != null ? String(rawTitleVal) : "")
                ) || v.Title || job.Title || 'Untitled Job';

                const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
                const closingDate = fmtSharePointDateOnly(closingVal);
                const vStatus = getVacancyStatusText(v);

                const statusClass = getStatusClass(vStatus);
                const jobDetailsUrl = jobDetailsHref(vacancyId);
                container.innerHTML += `
      <div class="employee-card mb-3 job-card" style="cursor:pointer;"
           data-id="${job.Id}"
           data-jobid="${vacancyId}">

        <div class="employee-content" style="margin-top:0;">
          <div class="job-row">
            <div class="job-left">
              <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
              <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
                <div class="job-main">
                  <div class="job-title">${displayTitle}</div>
                  <div class="job-sub">Closing Date: ${closingDate}</div>
                </div>
              </a>
            </div>

            <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
              <div class="job-right">
                <div class="status-pill ${statusClass}">${vStatus}</div>
                <div class="job-chevron">›</div>
              </div>
            </a>
          </div>
        </div>
      </div>
    `;
            });

            container.innerHTML += `
    <div style="margin-top:20px; text-align:right;">
      <button id="bulkActionBtn"
              class="cv-save"
              data-action="Delete"
              data-filter="${filter}">
        Delete
      </button>
    </div>
  `;
            return;
        }

        const filtered = allJobs.filter(job => {
            if (filter === 'Saved') return job.Status === "Draft";
            if (filter === 'Applied') return String(job.Status || "").trim() !== "Draft";
            if (filter === 'In Progress') return false;
            return false;
        });

        if (!filtered.length) {
            container.innerHTML = `<p class="no-jobs">No ${filter} jobs found.</p>`;
            return;
        }

        container.innerHTML = "";



        filtered.forEach(job => {

            const vacancyId = (
                (typeof job.JobIDId === "number" || typeof job.JobIDId === "string") ? String(job.JobIDId).trim() :
                    (job.JobID && (typeof job.JobID.Id === "number" || typeof job.JobID.Id === "string")) ? String(job.JobID.Id).trim() :
                        ""
            );

            const v = vacancyId ? (vacanciesByJobId[vacancyId] || {}) : {};
            const rawTitleVal = v[vacanciesTitleInternalName];
            const displayTitle = (
                vacanciesTitleIsLookup
                    ? ((rawTitleVal && (rawTitleVal.Title || rawTitleVal.title)) ? (rawTitleVal.Title || rawTitleVal.title) : "")
                    : (rawTitleVal != null ? String(rawTitleVal) : "")
            ) || v.Title || job.Title || 'Untitled Job';
            const closingVal = vacanciesClosingDateInternalName ? v[vacanciesClosingDateInternalName] : "";
            const closingDate = fmtSharePointDateOnly(closingVal);
            const vStatus = (filter === "Applied") ? String(job.Status || "") : getVacancyStatusText(v);
            const appliedDate = (filter === "Applied") ? fmtDate(job.AppliedDate) : "";

            const statusClass = getStatusClass(vStatus);
            const jobDetailsUrl = jobDetailsHref(vacancyId);
            container.innerHTML += `
      <div class="employee-card mb-3 job-card" style="cursor:pointer;"
           data-id="${job.Id}"
           data-jobid="${vacancyId}">

        <div class="employee-content" style="margin-top:0;">
          <div class="job-row">
            <div class="job-left">
              <input type="checkbox" class="job-checkbox" onclick="event.stopPropagation();">
              <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
                <div class="job-main">
                  <div class="job-title">${displayTitle}</div>
                  <div class="job-sub">Closing Date: ${closingDate}</div>
                </div>
              </a>
            </div>

            <a class="job-link" href="${jobDetailsUrl}" style="text-decoration:none;color:inherit;display:block;">
              <div class="job-right">
                <div class="applied-jobs-status">
                <div class="status-pill ${statusClass}">${vStatus}</div>
                 ${appliedDate ? `<div class="job-sub" style="font-size:10px;color:#6b7280;">Applied: ${appliedDate}</div></div>` : ''}
                <div class="job-chevron">›</div>
              </div>
            </a>
          </div>
        </div>
      </div>
    `;
        });

        const actionText = filter === "Applied" ? "Withdraw" : "Delete";

        container.innerHTML += `
    <div style="margin-top:20px; text-align:right;">
      <button id="bulkActionBtn"
              class="cv-save"
              data-action="${actionText}"
              data-filter="${filter}">
        ${actionText}
      </button>
    </div>
  `;
    }

    function webUrl() {
        if (typeof BASE_URL !== "undefined" && BASE_URL) return BASE_URL;
        var ctx = window._spPageContextInfo;
        return (ctx && ctx.webAbsoluteUrl) ? ctx.webAbsoluteUrl : "";
    }

    // async function getJson(url) {
    //     const res = await fetch(url, {
    //         headers: { Accept: "application/json;odata=nometadata" },
    //         credentials: "same-origin"
    //     });
    //     const text = await res.text();
    //     if (!res.ok) throw new Error("HTTP " + res.status + " for " + url + " :: " + text);
    //     return text ? JSON.parse(text) : {};
    // }

    async function spJson(url, options) {
        const res = await fetch(url, {
            credentials: "same-origin",
            ...options,
            headers: {
                Accept: "application/json;odata=nometadata",
                ...(options && options.headers ? options.headers : {})
            }
        });
        const text = await res.text();
        if (!res.ok) throw new Error(res.status + " :: " + text);
        return text ? JSON.parse(text) : {};
    }

    async function spDigest() {
        const data = await spJson(webUrl() + "/_api/contextinfo", {
            method: "POST",
            headers: { "Content-Type": "application/json;odata=nometadata" }
        });
        return data.FormDigestValue;
    }

    async function getCurrentUser() {
        return await spJson(webUrl() + "/_api/web/currentuser", { method: "GET" });
    }

    document.addEventListener("click", async function (e) {

        if (e.target.id === "bulkActionBtn") {

            const btn = e.target;
            const filter = btn.dataset.filter;

            const selected = document.querySelectorAll(".job-checkbox:checked");

            if (!selected.length) {
                showSuccessDialog("Warning", "Select at least one item.", false);
                return;
            }

            btn.disabled = true;

            try {

                const digest = await spDigest();

                for (let cb of selected) {

                    const card = cb.closest(".job-card");
                    const itemId = card.dataset.id;

                    if (filter === "Saved") {
                        const interestedId = card.dataset.interestedid || itemId;
                        if (interestedId) {
                            try {
                                const delInterested = await fetch(
                                    webUrl() +
                                    "/_api/web/lists/getbytitle('Interested Jobs')/items(" + interestedId + ")",
                                    {
                                        method: "POST",
                                        credentials: "same-origin",
                                        headers: {
                                            "X-RequestDigest": digest,
                                            "IF-MATCH": "*",
                                            "X-HTTP-Method": "DELETE"
                                        }
                                    }
                                );
                                if (!delInterested.ok && delInterested.status !== 404) {
                                    const t = await delInterested.text();
                                    throw new Error(delInterested.status + " :: " + t);
                                }
                            } catch (err) {
                                console.error(err);
                            }
                        }

                        savedInterested = (savedInterested || []).filter(x => String(x.Id) !== String(interestedId));
                        savedVacancyIds = Array.from(new Set((savedInterested || []).map(x => String(x.JobID || "").trim()).filter(Boolean)));
                        continue;
                    }

                    try {
                        const delRes = await fetch(
                            webUrl() +
                            "/_api/web/lists/getbytitle('Employee Job')/items(" + itemId + ")",
                            {
                                method: "POST",
                                credentials: "same-origin",
                                headers: {
                                    "X-RequestDigest": digest,
                                    "IF-MATCH": "*",
                                    "X-HTTP-Method": "DELETE"
                                }
                            }
                        );
                        if (!delRes.ok && delRes.status !== 404) {
                            const t = await delRes.text();
                            throw new Error(delRes.status + " :: " + t);
                        }
                    } catch (err) {
                        console.error(err);
                    }

                    allJobs = allJobs.filter(j => String(j.Id) !== String(itemId));
                }

                showSuccessDialog(
                    "Done",
                    filter === "Applied"
                        ? "Selected applications withdrawn."
                        : "Selected jobs deleted.",
                    false
                );

                renderFilteredJobs(filter);

            } catch (err) {
                console.error(err);
                showSuccessDialog("Error", "Error occurred during action.", false);
            }

            btn.disabled = false;
        }
    });

    async function getListEntityType(listTitle) {
        const info = await spJson(
            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')?$select=ListItemEntityTypeFullName",
            { method: "GET" }
        );
        return info.ListItemEntityTypeFullName;
    }

    function setStatus(msg, type) {
        const el = document.getElementById("cvStatus");
        const spinner = document.getElementById("cvStatusSpinner");
        const icon = document.getElementById("cvStatusIcon");
        const text = document.getElementById("cvStatusText");

        if (!el) return;

        el.classList.remove("loading", "success", "error");

        if (!msg || type === null) {
            el.style.display = "none";
            if (text) text.textContent = "";
            if (spinner) spinner.style.display = "none";
            if (icon) icon.textContent = "";
            return;
        }

        el.style.display = "flex";
        if (text) text.textContent = msg;

        if (type === "loading") {
            el.classList.add("loading");
            if (spinner) spinner.style.display = "inline-block";
            if (icon) icon.textContent = "";
            return;
        }

        if (type === "success") {
            el.classList.add("success");
            if (spinner) spinner.style.display = "none";
            if (icon) icon.textContent = "✓";
            return;
        }

        if (type === "error") {
            el.classList.add("error");
            if (spinner) spinner.style.display = "none";
            if (icon) icon.textContent = "×";
            return;
        }

        if (spinner) spinner.style.display = "none";
        if (icon) icon.textContent = "";
    }

    function setDisabledSave(disabled) {
        const btn = document.getElementById("cvSaveBtn");
        if (!btn) return;

        btn.disabled = !!disabled;
        btn.classList.toggle("is-disabled", !!disabled);
        btn.classList.toggle("is-enabled", !disabled);
    }

    function formatFileSize(bytes) {
        if (bytes == null || isNaN(bytes)) return "";
        const kb = 1024;
        const mb = kb * 1024;
        if (bytes >= mb) return (bytes / mb).toFixed(1) + " MB";
        if (bytes >= kb) return (bytes / kb).toFixed(1) + " KB";
        return bytes + " bytes";
    }

    async function showCurrent(serverRelativeUrl, fileName, fileSize) {
        console.log("Showing current file:", { serverRelativeUrl, fileName, fileSize });
        const wrap = document.getElementById("cvCurrentWrap");
        const link = document.getElementById("cvCurrentLink");
        if (!wrap || !link) return;
        const name = wrap.querySelector('.cv-filename');
        const size = wrap.querySelector('.cv-filesize');
        if (!name || !size) return;

        // Apply requested styling to the selected/current name container if present
        // (selector exists in template as #cvSelectedName)
        const selectedName = document.getElementById('cvSelectedName');
        if (selectedName) {
            // selectedName.style.textDecoration = 'line-through';
            selectedName.style.fontSize = '14px';
            selectedName.style.fontWeight = '500';
            selectedName.style.color = '#0f3c64';
            selectedName.style.overflow = 'hidden';
            selectedName.style.textOverflow = 'ellipsis';
            selectedName.style.whiteSpace = 'nowrap';
            selectedName.style.maxWidth = 'max-content';
        }


        const downloadUrl = toDownloadUrl(serverRelativeUrl);
        link.href = downloadUrl || '#';
        link.target = '_blank';
        link.rel = 'noopener';
        if (fileName) {
            link.setAttribute('download', String(fileName));
        } else {
            link.removeAttribute('download');
        }
        name.textContent = fileName || "";
        size.textContent = fileSize ? formatFileSize(fileSize) : "";
        wrap.style.display = "block";
        wrap.style.opacity = "1";
        name.style.textDecoration = "";
        const clearBtn = document.getElementById("cvCurrentClearBtn");
        if (clearBtn) clearBtn.disabled = false;
    }

    function hideCurrent() {
        console.log("Hiding current file");
        const wrap = document.getElementById("cvCurrentWrap");
        const link = document.getElementById("cvCurrentLink");
        if (wrap) wrap.style.display = "none";
        if (link) {
            link.href = '#';
            link.removeAttribute('download');
        }
        if (wrap) {
            const name = wrap.querySelector('.cv-filename');
            const size = wrap.querySelector('.cv-filesize');
            if (name) name.textContent = "";
            if (size) size.textContent = "";
        }
    }

    async function getLibraryRootFolderServerRelativeUrl() {
        return LIB_SERVER_RELATIVE_URL;
    }

    async function getOrCreateEmployeeDetailsItemId(userId, digest, userName, userEmail) {
        const userIdText = String(userId);
        const displayName = userName || "";
        const email = userEmail || "";

        // Find by EmployeeID text field
        const items = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
            "?$select=Id,EmployeeID" +
            "&$filter=EmployeeID eq '" + userIdText.replace(/'/g, "''") + "'" +
            "&$top=1",
            { method: "GET" }
        );

        const existing = items && items.value && items.value[0] ? items.value[0] : null;
        if (existing) {
            // Update user fields on the existing record to keep them in sync
            await spJson(
                webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" + existing.Id + ")",
                {
                    method: "POST",
                    headers: {
                        "Content-Type": "application/json;odata=nometadata",
                        "X-RequestDigest": digest,
                        "X-HTTP-Method": "MERGE",
                        "IF-MATCH": "*"
                    },
                    body: JSON.stringify({
                        Title: displayName,
                        EmployeeName: displayName,
                        Email: email
                    })
                }
            );
            return existing.Id;
        }

        // Create if not found with all user fields
        const entityType = await getListEntityType(LIST_NAME);

        const created = await spJson(
            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items",
            {
                method: "POST",
                headers: {
                    "Content-Type": "application/json;odata=nometadata",
                    "X-RequestDigest": digest
                },
                body: JSON.stringify({
                    Title: displayName,
                    EmployeeName: displayName,
                    EmployeeID: userIdText,
                    Email: email
                })
            }
        );

        return created.Id;
    }

    async function getFieldInfo(listTitle, fieldTitleOrInternalName) {
        // Try by internal name first
        try {
            const f = await spJson(
                webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')/fields/getbyinternalnameortitle('" +
                encodeURIComponent(fieldTitleOrInternalName) +
                "')?$select=Title,InternalName,TypeAsString,AllowMultipleValues",
                { method: "GET" }
            );
            return f;
        } catch {
            // fallback: search by Title
        }

        const fields = await spJson(
            webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')/fields?$select=Title,InternalName,TypeAsString,AllowMultipleValues",
            { method: "GET" }
        );

        const match = (fields.value || []).find(x => String(x.Title).toLowerCase() === String(fieldTitleOrInternalName).toLowerCase());
        if (!match) throw new Error("Field not found: " + fieldTitleOrInternalName);
        return match;
    }


    async function updateResumeLookup(employeeItemId, libraryItemId, digest) {
        // Detect field config (internal name + single/multi lookup)
        const field = await getFieldInfo(LIST_NAME, LOOKUP_INTERNAL_NAME);

        if (String(field.TypeAsString).toLowerCase().indexOf("lookup") === -1) {
            throw new Error(`Field '${field.Title}' is not a Lookup field (TypeAsString=${field.TypeAsString}).`);
        }

        const internal = field.InternalName; // this is the TRUE internal name
        const updateFieldName = internal + "Id";

        const body = {};
        if (field.AllowMultipleValues) {
            body[updateFieldName] = { results: libraryItemId ? [Number(libraryItemId)] : [] };
        } else {
            body[updateFieldName] = libraryItemId ? Number(libraryItemId) : null;
        }

        const url =
            webUrl() +
            "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" +
            employeeItemId +
            ")";

        const res = await fetch(url, {
            method: "POST",
            credentials: "same-origin",
            headers: {
                Accept: "application/json;odata=nometadata",
                "Content-Type": "application/json;odata=nometadata",
                "X-RequestDigest": digest,
                "IF-MATCH": "*",
                "X-HTTP-Method": "MERGE"
            },
            body: JSON.stringify(body)
        });

        if (!res.ok) {
            const text = await res.text();
            throw new Error(res.status + " :: " + text);
        }

        // Verify (read back)
        const verify = await spJson(
            webUrl() +
            "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items(" +
            employeeItemId +
            ")?$select=Id," + encodeURIComponent(internal) + "/Id&$expand=" + encodeURIComponent(internal),
            { method: "GET" }
        );

        console.log("[CV] Resume lookup updated", {
            employeeItemId,
            libraryItemId,
            fieldInternalName: internal,
            allowMultiple: field.AllowMultipleValues,
            verify
        });
    }

    async function uploadOverwrite(file, folderServerRelUrl, fileName, digest) {
        const url =
            webUrl() +
            "/_api/web/GetFolderByServerRelativeUrl('" +
            encodeURIComponent(folderServerRelUrl).replace(/%2F/g, "/") +
            "')/Files/add(url='" +
            encodeURIComponent(fileName).replace(/'/g, "''") +
            "',overwrite=true)";

        const res = await fetch(url, {
            method: "POST",
            credentials: "same-origin",
            headers: {
                Accept: "application/json;odata=nometadata",
                "X-RequestDigest": digest
            },
            body: file
        });

        const text = await res.text();
        if (!res.ok) throw new Error(res.status + " :: " + text);
        return text ? JSON.parse(text) : {};
    }

    async function getFileInfoByUrl(serverRelUrl) {
        return await spJson(
            webUrl() +
            "/_api/web/GetFileByServerRelativeUrl('" +
            encodeURIComponent(serverRelUrl).replace(/%2F/g, "/") +
            "')?$select=ServerRelativeUrl,Name,Length,TimeLastModified,ListItemAllFields/Id&$expand=ListItemAllFields",
            { method: "GET" }
        );
    }

    async function loadCurrentForUser(user) {
        try {
            const employeeIdText = String(user.UserId.NameId || "");
            const detailsUrl =
                webUrl() +
                "/_api/web/lists/getbytitle('" + encodeURIComponent(LIST_NAME) + "')/items" +
                "?$top=1&$filter=EmployeeID eq '" + employeeIdText.replace(/'/g, "''") + "'" +
                "&$select=ResumeId";

            const detailsRes = await spJson(detailsUrl);
            let foundFile = null;
            if (detailsRes.value && detailsRes.value.length > 0 && detailsRes.value[0].ResumeId) {
                const resumeId = detailsRes.value[0].ResumeId;
                try {
                    const fileInfo = await spJson(
                        webUrl() +
                        "/_api/web/lists/getbytitle('My Resume')/items(" + resumeId + ")/File?$select=ServerRelativeUrl,Name,Length,TimeLastModified"
                    );
                    if (fileInfo && fileInfo.ServerRelativeUrl) {
                        foundFile = {
                            info: fileInfo,
                            fileName: fileInfo.Name || "",
                            time: fileInfo.TimeLastModified ? new Date(fileInfo.TimeLastModified).getTime() : 0
                        };
                    }
                } catch (innerErr) {
                    console.warn("Failed to load resume via Employee Details ResumeId:", innerErr);
                }
            }
            else {
                try {
                    foundFile = await resolveInitialResumeId(user);
                    //console.log('Resolved initial resume ID:', foundFile);
                } catch (innerErr) {
                    console.warn("Failed to resolve initial resume ID:", innerErr);
                }
            }

            //console.log("Found file:", foundFile);

            // const folderUrl = await getLibraryRootFolderServerRelativeUrl();
            // const safeName = sanitizeFilePart(user.Title || "User");
            // const baseFileName = safeName + "_" + user.UserId.NameId;

            // // Try different file naming patterns in order of preference
            // const extensions = ['.pdf', '.docx', '.doc'];
            // const candidateNames = extensions.flatMap(ext => [baseFileName + "_cv" + ext, baseFileName + ext]);

            // for (const fileName of candidateNames) {
            //     try {
            //         const serverRel = folderUrl.replace(/\/$/, "") + "/" + fileName;
            //         const info = await getFileInfoByUrl(serverRel);
            //         if (info && info.ServerRelativeUrl) {
            //             const fileTime = info.TimeLastModified ? new Date(info.TimeLastModified).getTime() : 0;
            //             if (!foundFile || fileTime > (foundFile.time || 0)) {
            //                 foundFile = { info, fileName, time: fileTime };
            //             }
            //         }
            //     } catch (e) {
            //         // Continue to next file name
            //     }
            // }


            if (foundFile) {
                //console.log("Found file to show 2");
                //console.log("Showing file:", foundFile.info?.ServerRelativeUrl || foundFile.ServerRelativeUrl, foundFile.info?.Name || foundFile.Name || foundFile.fileName, foundFile.info?.Length || foundFile.Length);
                await showCurrent(foundFile.info?.ServerRelativeUrl || foundFile.ServerRelativeUrl, foundFile.info?.Name || foundFile.Name || foundFile.fileName, foundFile.info?.Length || foundFile.Length);
            } else {
                //console.log("No file found for user for hiding");
                hideCurrent();
            }
        } catch (e) {
            // If not found, hide current
            hideCurrent();
        }
    }

    async function resolveInitialResumeId(user) {
        // const safeEmail = escapeODataString(user.Email);
        // const detailsUrl = webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$top=1&$orderby=Id desc&$filter=Email eq '${safeEmail}'&$select=Id,ResumeId`;
        // const detailsRes = await spJson(detailsUrl);

        // if (!detailsRes.value || detailsRes.value.length === 0) {
        //     throw new Error("No Resume record found.");
        // }

        // let resumeId = detailsRes.value[0].ResumeId;
        // if (resumeId) return resumeId;

        // Fallback: query the folder directly. This avoids relying on list title or Author/Editor metadata.
        const folderUrl = webUrl() + `/_api/web/GetFolderByServerRelativeUrl('${LIB_SERVER_RELATIVE_URL}')/Files?$top=10&$orderby=TimeLastModified desc&$select=Name,ServerRelativeUrl,ListItemAllFields/Id,Length,TimeLastModified&$expand=ListItemAllFields`;
        const folderRes = await spJson(folderUrl);
        if (folderRes && Array.isArray(folderRes.value) && folderRes.value.length > 0) {
            const files = folderRes.value;
            const uid = String(user.UserId.NameId);
            const uidMatches = files.filter(f => f && f.Name && String(f.Name).indexOf(uid) > -1);
            //console.log('UID Matches:', uidMatches);
            const nonManualForUser = uidMatches.find(f => f && f.Name && !isGeneratedManualCvName(f.Name, uid));
            //console.log('Non-manual for user:', nonManualForUser);
            const anyNonManual = files.find(f => f && f.Name && isGeneratedManualCvName(f.Name, uid));
            //console.log('Any non-manual:', anyNonManual);
            //|| files[0]
            const match = nonManualForUser || uidMatches[0] || anyNonManual;
            //console.log('Match:', match);
            if (match)
                return match;
            // const id = match && match.ListItemAllFields && match.ListItemAllFields.Id;
            // if (id) return id;
        }
        else {
            //throw new Error("Initial CV not found.");
            return null;

        }

    }


    function isGeneratedManualCvName(fileName, userId) {
        const name = String(fileName || '');
        const uid = String(userId || '').trim();
        if (!name || !uid) return false;
        // Matches the names we generate for manual upload:
        //  - ${sanitizeFilePart(user.Title)}_${user.UserId.NameId}_CV_###.ext
        //  - ${user.UserId.NameId}_CV_${Date.now()}.ext
        const re = new RegExp(`(^|_)${uid}_CV_`, 'i');
        return re.test(name);
    }

    async function init() {
        let tries = 0;
        while (tries < 60 && !document.getElementById("cvSaveBtn")) {
            await new Promise(r => setTimeout(r, 200));
            tries++;
        }

        const input = document.getElementById("cvFileInput");
        const saveBtn = document.getElementById("cvSaveBtn");
        const cvStatus = document.getElementById("cvStatus");
        const jobFileUploadContainer = document.querySelector('.job-file-upload');

        // 1. Move cvStatus out of .cv-actions — insert it after the .cv-actions container
        if (cvStatus && saveBtn && saveBtn.parentNode) {
            const cvActions = saveBtn.closest('.cv-actions') || saveBtn.parentNode;
            if (cvActions && cvActions.parentNode) {
                cvActions.parentNode.insertBefore(cvStatus, cvActions.nextSibling);
            } else {
                saveBtn.parentNode.appendChild(cvStatus);
            }
        }

        // 2. Warning container before upload area
        let cvWarning = document.getElementById("cvStatusWarning");
        if (!cvWarning) {
            cvWarning = document.createElement("div");
            cvWarning.id = "cvStatusWarning";
        }
        if (cvWarning && jobFileUploadContainer && jobFileUploadContainer.parentNode) {
            jobFileUploadContainer.parentNode.insertBefore(cvWarning, jobFileUploadContainer);
        }

        const selectedWrap = document.getElementById("cvSelectedWrap");
        const selectedNameEl = document.getElementById("cvSelectedName");
        const selectedSizeEl = document.getElementById("cvSelectedSize");
        const selectedLink = document.getElementById("cvSelectedLink");
        const selectedClearBtn = document.getElementById("cvSelectedClearBtn");
        const currentClearBtn = document.getElementById("cvCurrentClearBtn");
        if (!saveBtn) return;
        if (!input) {
            setDisabledSave(true);
            return;
        }

        let selectedFile = null;
        let selectedFileUrl = null;
        let currentCvHiddenPermanently = false;
        let isSaving = false;

        function setUploadZoneDisabled(disabled) {
            const label = document.querySelector('#job-file-upload-cv .job-file-upload');
            if (label) {
                label.style.pointerEvents = disabled ? 'none' : '';
                label.style.opacity = disabled ? '0.5' : '';
                label.style.cursor = disabled ? 'not-allowed' : '';
            }
            if (input) input.disabled = !!disabled;
        }

        function isAllowedResumeFile(file) {
            if (!file) return false;
            const name = String(file.name || "").toLowerCase();
            const type = String(file.type || "").toLowerCase();
            return (
                name.endsWith(".pdf") ||
                name.endsWith(".doc") ||
                name.endsWith(".docx") ||
                type === "application/pdf" ||
                type === "application/msword" ||
                type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            );
        }

        function rejectInvalidResumeFile(fileOrName) {
            selectedFile = null;
            cleanupSelectedUrl();
            try {
                input.value = "";
            } catch (e) {
                // ignore
            }

            const fileName = typeof fileOrName === 'string' ? fileOrName : (fileOrName && fileOrName.name ? fileOrName.name : "file");

            showSelected(null);
            const container = document.getElementById('cvStatusWarning');
            if (container) {
                container.style.display = 'block';
                container.innerHTML = `
<div class="dynamic-crud-file-errors" style="margin-bottom: 8px; padding: 8px 12px; background: rgb(255, 243, 205); border: 1px solid rgb(255, 234, 167); border-radius: 6px;">
  <div style="color: rgb(133, 100, 4); font-size: 12px; margin-bottom: 2px;">⚠ "${fileName}": file type not allowed</div>
</div>`;
            }
            setDisabledSave(true);
        }

        function clearCvWarning() {
            const container = document.getElementById('cvStatusWarning');
            if (!container) return;
            container.innerHTML = '';
            container.style.display = 'none';
        }

        function showCvWarning(message) {
            const container = document.getElementById('cvStatusWarning');
            if (!container) return;
            container.style.display = 'block';
            container.innerHTML = `
<div class="dynamic-crud-file-errors" style="margin-bottom: 8px; padding: 8px 12px; background: rgb(255, 243, 205); border: 1px solid rgb(255, 234, 167); border-radius: 6px;">
  <div style="color: rgb(133, 100, 4); font-size: 12px; margin-bottom: 2px;">⚠ ${message}</div>
</div>`;
        }

        function rejectTooLargeResumeFile(file) {
            selectedFile = null;
            cleanupSelectedUrl();
            try {
                input.value = "";
            } catch (e) {
                // ignore
            }

            const fileName = file && file.name ? file.name : 'file';
            showSelected(null);
            showCvWarning(`"${fileName}" is too large. Maximum allowed size is ${MAX_MB} MB.`);
            setDisabledSave(true);
        }

        function cleanupSelectedUrl() {
            if (selectedFileUrl) {
                URL.revokeObjectURL(selectedFileUrl);
                selectedFileUrl = null;
            }
        }

        function showSelected(file) {
            if (!selectedWrap || !selectedNameEl || !selectedSizeEl || !selectedLink) return;
            const cvCurrentWrapEl = document.getElementById("cvCurrentWrap");

            if (file) {
                selectedNameEl.textContent = file.name || "";
                selectedSizeEl.textContent = formatFileSize(file.size);
                cleanupSelectedUrl();
                selectedFileUrl = URL.createObjectURL(file);
                selectedLink.href = selectedFileUrl;
                selectedLink.setAttribute('download', file.name || 'resume.pdf');
                selectedLink.target = '_blank';
                selectedLink.rel = 'noopener';
                selectedWrap.style.display = 'flex';
                selectedWrap.style.opacity = '1';
                selectedNameEl.style.textDecoration = 'none';
                selectedNameEl.style.color = '';
                selectedNameEl.style.fontWeight = '';
                if (selectedClearBtn) selectedClearBtn.removeAttribute('disabled');
                if (cvCurrentWrapEl) cvCurrentWrapEl.style.opacity = '0.5';
                setDisabledSave(false);
            } else {
                selectedNameEl.style.textDecoration = 'line-through';
                selectedNameEl.style.color = '#0f3c64';
                selectedNameEl.style.fontWeight = '500';
                selectedNameEl.style.fontSize = '14px';
                selectedLink.removeAttribute('download');
                selectedWrap.style.display = 'flex';
                selectedWrap.style.opacity = '0.5';
                if (selectedClearBtn) selectedClearBtn.setAttribute('disabled', 'disabled');
                if (cvCurrentWrapEl && !currentCvHiddenPermanently) {
                    const nameEl = cvCurrentWrapEl.querySelector('.cv-filename');
                    if (nameEl && nameEl.textContent) {
                        cvCurrentWrapEl.style.opacity = '1';
                        nameEl.style.textDecoration = '';
                    }
                }
                setDisabledSave(true);
            }
        }

        function clearSelected() {
            if (selectedNameEl) {
                selectedNameEl.style.textDecoration = "line-through";
                selectedNameEl.style.color = "#0f3c64";
                selectedNameEl.style.fontSize = "14px";
                selectedNameEl.style.fontWeight = "500";
            }
            if (selectedWrap) {
                selectedWrap.style.opacity = "0.5";
            }
            if (selectedLink) {
                selectedLink.removeAttribute('download');
            }
            selectedFile = null;
            cleanupSelectedUrl();
            try {
                input.value = "";
            } catch (e) {
                // ignore
            }
            setDisabledSave(true);
            const currentWrapEl = document.getElementById("cvCurrentWrap");
            if (currentWrapEl && !currentCvHiddenPermanently) {
                const nameEl = currentWrapEl.querySelector('.cv-filename');
                if (nameEl && nameEl.textContent) {
                    currentWrapEl.style.opacity = '1';
                    nameEl.style.textDecoration = '';
                }
            }
            setStatus("", null);
        }


        try {
            const dropZone = document.querySelector('#job-file-upload-cv .job-file-upload') || document.getElementById('job-file-upload-cv');

            document.addEventListener('dragover', function (e) {
                e.preventDefault();
            });

            document.addEventListener('drop', function (e) {
                e.preventDefault();
            });

            if (dropZone) {
                dropZone.addEventListener('dragover', function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                });

                dropZone.addEventListener('drop', function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                    clearCvWarning();

                    const files = e.dataTransfer && e.dataTransfer.files;
                    if (files && files.length) {
                        if (!isAllowedResumeFile(files[0])) {
                            rejectInvalidResumeFile(files[0]);
                            return;
                        }
                        const maxBytes = MAX_MB * 1024 * 1024;
                        if (files[0].size > maxBytes) {
                            rejectTooLargeResumeFile(files[0]);
                            return;
                        }
                        selectedFile = files[0];
                        showSelected(selectedFile);
                        setStatus('', null);
                    }
                });
            }

            input.addEventListener('change', function () {
                clearCvWarning();

                const f = input.files && input.files[0];
                if (f && !isAllowedResumeFile(f)) {
                    rejectInvalidResumeFile(f);
                    return;
                }
                const maxBytes = MAX_MB * 1024 * 1024;
                if (f && f.size > maxBytes) {
                    rejectTooLargeResumeFile(f);
                    return;
                }
                selectedFile = f || null;
                showSelected(selectedFile);
            });

            if (selectedClearBtn) {
                selectedClearBtn.addEventListener('click', function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                    clearCvWarning();
                    clearSelected();
                });
            }

            if (currentClearBtn) {
                currentClearBtn.addEventListener('click', function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                    clearCvWarning();
                    currentCvHiddenPermanently = true;
                    const currentWrap = document.getElementById("cvCurrentWrap");
                    if (currentWrap) {
                        currentWrap.style.display = 'block';
                        currentWrap.style.opacity = '0.5';
                        const nameEl = currentWrap.querySelector('.cv-filename');
                        if (nameEl) nameEl.style.textDecoration = 'line-through';
                    }
                    currentClearBtn.disabled = true;
                    setDisabledSave(false);
                    setStatus("", null);
                });
            }
        } catch (e) {
            console.error(e);
        }

        setDisabledSave(true);
        setStatus("Loading current CV...", "loading");
        const user = await getCurrentUser();
        await loadCurrentForUser(user);
        setStatus("", null);

        saveBtn.addEventListener("click", async function () {
            if (isSaving) {
                return;
            }

            try {
                isSaving = true;

                const file = selectedFile || (input.files && input.files[0]);
                if (!file && !currentCvHiddenPermanently) {
                    showSuccessDialog("Error", "Please choose a PDF first.", false);
                    return;
                }

                const isValidDocument =
                    ((file.type && (file.type.toLowerCase() === "application/pdf" || file.type.toLowerCase() === "application/msword" || file.type.toLowerCase() === "application/vnd.openxmlformats-officedocument.wordprocessingml.document")) ||
                        (file.name && (file.name.toLowerCase().endsWith(".pdf") || file.name.toLowerCase().endsWith(".doc") || file.name.toLowerCase().endsWith(".docx"))));

                if (!isValidDocument) {
                    rejectInvalidResumeFile(file);
                    return;
                }

                const maxBytes = MAX_MB * 1024 * 1024;
                if (file.size > maxBytes) {
                    rejectTooLargeResumeFile(file);
                    return;
                }

                setDisabledSave(true);
                setUploadZoneDisabled(true);
                setStatus("Saving...", "loading");

                const digest = await spDigest();
                const me = await getCurrentUser();

                const safeName = sanitizeFilePart(me.Title || "User");
                const requestedExt = file ? String(file.name || "").split('.').pop().toLowerCase() : "pdf";
                const ext = ['pdf', 'doc', 'docx'].includes(requestedExt) ? requestedExt : 'pdf';
                const fileName = safeName + "_" + me.UserId.NameId + "_cv." + ext;

                let serverRel = "";
                let libraryItemId = null;

                if (file) {
                    window.__myProfileLastUploadedCv = {
                        fileName: fileName,
                        serverRel: ""
                    };

                    const folderUrl = await getLibraryRootFolderServerRelativeUrl();
                    const uploaded = await uploadOverwrite(file, folderUrl, fileName, digest);

                    libraryItemId = uploaded && uploaded.ListItemAllFields && uploaded.ListItemAllFields.Id;
                    serverRel = uploaded && uploaded.ServerRelativeUrl;

                    // update last uploaded tracking with server relative url (used for immediate UI refresh)
                    try {
                        if (window.__myProfileLastUploadedCv) {
                            window.__myProfileLastUploadedCv.serverRel = serverRel || "";
                        }
                    } catch (e) { }

                    if (!libraryItemId || !serverRel) {
                        const info = await getFileInfoByUrl(folderUrl.replace(/\/$/, "") + "/" + fileName);
                        libraryItemId = info.ListItemAllFields.Id;
                        serverRel = info.ServerRelativeUrl;
                    }
                }

                const employeeItemId = await getOrCreateEmployeeDetailsItemId(me.UserId.NameId, digest, me.Title, me.Email);
                await updateResumeLookup(employeeItemId, libraryItemId, digest);

                currentCvHiddenPermanently = false;
                // Show the newly uploaded file as the current CV
                // uploadOverwrite returns ServerRelativeUrl but not file size, so size may stay blank.
                if (file && serverRel && fileName) {
                    showCurrent(serverRel, fileName, file.size);
                    // also expose latest uploaded CV file name for the disabled state UI
                    try {
                        if (window.__myProfileLastUploadedCv) {
                            window.__myProfileLastUploadedCv.fileName = fileName;
                            window.__myProfileLastUploadedCv.serverRel = serverRel;
                        }
                    } catch (e) { }
                } else {
                    hideCurrent();
                    currentCvHiddenPermanently = false;
                    await loadCurrentForUser(me);
                }
                setStatus("", null);
                showSuccessDialog("Done", "Saved successfully.", false);


                // Reset form after successful save
                selectedFile = null;
                cleanupSelectedUrl();
                try { input.value = ""; } catch (e) { }
                if (selectedWrap) selectedWrap.style.display = 'none';
                if (selectedClearBtn) selectedClearBtn.removeAttribute('disabled');
            } catch (err) {
                console.error(err);
                setStatus("", null);
                showSuccessDialog("Error", "Save failed. Please try again.", false);
            } finally {
                isSaving = false;
                setUploadZoneDisabled(false);
                setDisabledSave(true);
            }


        });

    }

    init().catch(function (e) {


        console.error(e);
        showSuccessDialog("Error", "Init failed: " + (e && e.message ? e.message : e), false);
    });
})();