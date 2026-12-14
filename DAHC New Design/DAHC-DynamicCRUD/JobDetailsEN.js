(function () {
    try {
        window.__jobRuntimeSource = {
            source: 'JobDetails-PropertyPaneConfig.md',
            loadedAt: new Date().toISOString(),
            href: String(window.location && window.location.href ? window.location.href : '')
        };
    } catch (e) { }

    // === CONFIG ===
    const PAGE_WEB_SERVER_RELATIVE_URL = (() => {
        try {
            const ctx = window._spPageContextInfo;
            if (ctx && ctx.webServerRelativeUrl) return String(ctx.webServerRelativeUrl).replace(/\/$/, "");
        } catch (e) { }
        const path = String(window.location && window.location.pathname ? window.location.pathname : "");
        return path.split('/SitePages/')[0].replace(/\/$/, "");
    })();
    const WEB_SERVER_RELATIVE_URL = (() => {
        const pageWeb = String(PAGE_WEB_SERVER_RELATIVE_URL || '').replace(/\/$/, '');
        if (!pageWeb) return '';
        if (/\/English\/admin\/ManageCareer$/i.test(pageWeb)) return pageWeb;
        const envMatch = pageWeb.match(/^(\/sites\/[^\/]+)\/(English|Arabic)(?:\/.*)?$/i);
        if (envMatch && envMatch[1]) {
            return envMatch[1] + '/English/admin/ManageCareer';
        }
        return pageWeb;
    })();
    const TARGET_WEB_URL = (() => {
        const origin = String(window.location && window.location.origin ? window.location.origin : "").replace(/\/$/, "");
        return (origin + WEB_SERVER_RELATIVE_URL).replace(/\/$/, "");
    })();
    const OTHER_ATTACH_LIB_URL = WEB_SERVER_RELATIVE_URL + "/JobsOtherAttachments";
    const OTHER_ATTACH_LIST_TITLE = "JobsOtherAttachments";
    const LIST_NAME = "Employee Details";
    const LOOKUP_INTERNAL_NAME = "Resume";
    const LIB_SERVER_RELATIVE_URL = WEB_SERVER_RELATIVE_URL + "/MyResume";
    const MAX_MB = 5;
    const JOB_LIST_NAME = 'Employee Job';

    window.__jobDraftResumeId = window.__jobDraftResumeId || null;
    window.__jobDraftAdditionalIds = window.__jobDraftAdditionalIds || [];
    // Accumulated File objects for additional attachments (survives multiple picks)
    if (!Array.isArray(window.__jobAdditionalFiles)) window.__jobAdditionalFiles = [];
    // null = state unknown, true/false = known liked state (survives DynamicCRUD re-renders)
    if (window.__jobLikedState === undefined) window.__jobLikedState = null;
    // Detect IsArabic from Vacancies list or URL
    if (window.__jobIsArabic === undefined) window.__jobIsArabic = null;
    // === HELPERS ===
    function webUrl() { return TARGET_WEB_URL; }

    function toAbsoluteUrl(serverRelativeUrl) {
        const origin = window.location.origin;
        const rel = String(serverRelativeUrl || '').trim();
        if (!rel) return '';
        if (/^https?:\/\//i.test(rel)) return rel;
        return origin.replace(/\/$/, "") + (rel.startsWith('/') ? rel : '/' + rel);
    }

    function escapeODataString(value) {
        return String(value || '').replace(/'/g, "''");
    }

    function parseTruthyFlag(value) {
        if (typeof value === 'boolean') return value;
        if (typeof value === 'number') return value === 1;
        const s = String(value == null ? '' : value).trim().toLowerCase();
        if (!s) return false;
        return s === '1' || s === 'true' || s === 'yes' || s === 'y' || s === 'on';
    }

    function getIsArabic() {
        // 1. Try to get from cached value
        if (window.__jobIsArabic !== null && window.__jobIsArabic !== undefined) {
            return window.__jobIsArabic;
        }

        // 2. Check for data attribute in header (set from template token {{Vacancy:IsArabic}})
        try {
            const headerEl = document.getElementById('job-details-header-root');
            if (headerEl) {
                const isArabicAttr = String(headerEl.getAttribute('data-is-arabic') || '').trim();
                //console.log('[JobDetails] Header data-is-arabic attribute:', isArabicAttr); -->
                const parsedHeaderFlag = parseTruthyFlag(isArabicAttr);
                if (parsedHeaderFlag) {
                    window.__jobIsArabic = true;
                    //console.log('[JobDetails] IsArabic set to true from header attribute'); -->
                    return true;
                }
                if (String(isArabicAttr).trim().toLowerCase() === '0' || String(isArabicAttr).trim().toLowerCase() === 'false' || String(isArabicAttr).trim().toLowerCase() === 'off' || String(isArabicAttr).trim().toLowerCase() === 'no') {
                    window.__jobIsArabic = false;
                    // console.log('[JobDetails] IsArabic set to false from header attribute'); -->
                    return false;
                }
            }
        } catch (e) {
            console.warn('[JobDetails] Error reading header attribute:', e);
        }

        // 3. Try to get from window globals set by DynamicCRUD
        try {
            if (window.__jobCurrentItem && Object.prototype.hasOwnProperty.call(window.__jobCurrentItem, 'IsArabic')) {
                window.__jobIsArabic = parseTruthyFlag(window.__jobCurrentItem.IsArabic);
                // console.log('[JobDetails] IsArabic set from window.__jobCurrentItem:', window.__jobIsArabic);
                return window.__jobIsArabic;
            }
        } catch (e) { }

        // 4. Fallback to URL check
        const hrefLower = String(window.location && window.location.href ? window.location.href : '').toLowerCase();
        const isUrlArabic = hrefLower.indexOf('/ar/') > -1 || hrefLower.indexOf('/arabic/') > -1;
        window.__jobIsArabic = isUrlArabic;
        // console.log('[JobDetails] IsArabic set from URL check:', isUrlArabic);
        return isUrlArabic;
    }

    async function waitForElement(selector, maxMs = 6000, stepMs = 250) {
        const start = Date.now();
        while ((Date.now() - start) < maxMs) {
            const el = document.querySelector(selector);
            if (el) return el;
            await new Promise(r => setTimeout(r, stepMs));
        }
        return null;
    }

    let __jobOtherAttachmentsFieldInfo = null;
    async function getOtherAttachmentsFieldInfo() {
        if (__jobOtherAttachmentsFieldInfo) return __jobOtherAttachmentsFieldInfo;
        const candidates = ['OtherAttachments', 'OtherAttachmentsId'];

        for (const name of candidates) {
            try {
                const url = webUrl() + `/_api/web/lists/getbytitle('${JOB_LIST_NAME}')/fields/getbyinternalnameortitle('${name}')?$select=AllowMultipleValues,InternalName,TypeAsString,Title`;
                const f = await spJson(url, { method: 'GET' });
                if (f && f.InternalName) {
                    const internal = String(f.InternalName);
                    const baseInternal = internal.endsWith('Id') ? internal.slice(0, -2) : internal;
                    __jobOtherAttachmentsFieldInfo = {
                        baseInternalName: baseInternal,
                        valueProp: baseInternal + 'Id',
                        allowMulti: !!f.AllowMultipleValues
                    };
                    return __jobOtherAttachmentsFieldInfo;
                }
            } catch (e) {
                // ignore
            }
        }
        __jobOtherAttachmentsFieldInfo = {
            baseInternalName: 'OtherAttachments',
            valueProp: 'OtherAttachmentsId',
            allowMulti: null
        };
        return __jobOtherAttachmentsFieldInfo;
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

    window.handleFormSubmit = async function (e, isDraft = false) {
        e.preventDefault();

        const isArabic = getIsArabic();
        let submitSucceeded = false;

        // 1. Identify buttons and store original states
        const submitBtn = document.querySelector('.job-btn-submit');
        const draftBtn = document.querySelector('.job-btn-draft');
        const activeBtn = isDraft ? draftBtn : submitBtn;
        const originalContent = activeBtn.innerHTML;

        // Disable immediately on first click to prevent double-submission
        submitBtn.disabled = true;
        draftBtn.disabled = true;
        activeBtn.innerHTML = `
        <span class="spinner-border spinner-border-sm" role="status" aria-hidden="true"></span> 
        ${isDraft ? 'Saving...' : 'Submitting...'}
    `;

        const urlParams = new URLSearchParams(window.location.search);
        const jobId = urlParams.get('JobId') || urlParams.get('JobID') || urlParams.get('jobId') || "0";
        // console.log('[JobDetails] Form submit - JobId from URL:', jobId);

        const empName = document.querySelector('input[name="EmployeeName-readonly"]').value;
        const empEmail = document.querySelector('input[name="Email-readonly"]').value;

        if (!jobId || jobId === "0") {
            submitBtn.disabled = false; draftBtn.disabled = false; activeBtn.innerHTML = originalContent;
            window.showSuccessDialog("Warning", "Job ID is missing from URL. Cannot submit application.", isArabic);
            // console.error('[JobDetails] No valid JobId found in URL parameters');
            return;
        }

        try {
            const user = await getCurrentUser();
            const empID = String(user && user.UserId && user.UserId.NameId != null ? user.UserId.NameId : '').trim();
            if (!empName || !empID) {
                submitBtn.disabled = false; draftBtn.disabled = false; activeBtn.innerHTML = originalContent;
                window.showSuccessDialog("Warning", "Employee details are missing.", isArabic);
                return;
            }
            const digest = await getRequestDigest();

            const checkbox = document.getElementById('template');
            const fileInput = document.querySelector('#job-file-upload-cv input[type="file"]');
            if (!isDraft) {
                const hasManualCv = !!(fileInput && fileInput.files && fileInput.files[0]);
                const hasSavedDraftCv = (window.__jobDraftResumeRemoved !== true) && !!window.__jobDraftResumeId;
                if (!checkbox.checked && !hasManualCv && !hasSavedDraftCv) {
                    window.showSuccessDialog("Warning", "Please upload your CV or select 'Use Initial Uploaded CV?' before submitting.", isArabic);
                    return;
                }
                if (checkbox.checked) {
                    let hasInitialCv = false;
                    try {
                        await resolveInitialResumeId(user);
                        hasInitialCv = true;
                    } catch (e) {
                        hasInitialCv = false;
                    }

                    if (!hasInitialCv) {
                        window.showSuccessDialog("Warning", "Please upload your CV or select 'Use Initial Uploaded CV?' before submitting.", isArabic);
                        return;
                    }
                }
            }

            // --- 1. CHECK FOR EXISTING ITEMS ---
            let detailsItemId = null;
            let jobItemId = null;
            let existingJob = null;

            const otherFieldInfo = await getOtherAttachmentsFieldInfo();

            try {
                const safeEmpID = String(empID).replace(/'/g, "''");
                const detailsRes = await spJson(webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$filter=EmployeeID eq '${safeEmpID}'&$select=Id`);
                const identityPayload = { Title: empName, EmployeeName: empName, EmployeeID: String(empID), Email: empEmail };
                if (detailsRes.value && detailsRes.value.length > 0) {
                    detailsItemId = detailsRes.value[0].Id;
                    // Keep identity fields in sync
                    await spJson(webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items(${detailsItemId})`, {
                        method: "POST",
                        headers: {
                            "Content-Type": "application/json;odata=nometadata",
                            "X-RequestDigest": digest,
                            "X-HTTP-Method": "MERGE",
                            "IF-MATCH": "*"
                        },
                        body: JSON.stringify(identityPayload)
                    });
                } else {
                    // User does not exist in Employee Details — create them now
                    const created = await spJson(webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items`, {
                        method: "POST",
                        headers: {
                            "Content-Type": "application/json;odata=nometadata",
                            "X-RequestDigest": digest
                        },
                        body: JSON.stringify(identityPayload)
                    });
                    detailsItemId = created.Id;
                }
            } catch (err) { }

            try {
                const jobRes = await spJson(webUrl() + `/_api/web/lists/getbytitle('${JOB_LIST_NAME}')/items?$filter=(EmployeeID eq '${empID}') and (JobIDId eq ${jobId})&$top=1&$select=Id,ResumeId,${otherFieldInfo.valueProp}`);
                if (jobRes.value && jobRes.value.length > 0) {
                    existingJob = jobRes.value[0];
                    jobItemId = jobRes.value[0].Id;
                }
            } catch (err) { }

            // --- 2. CV HANDLING ---
            let resumeId = null;
            const hasManualCv = !!(fileInput && fileInput.files && fileInput.files[0]);
            if (hasManualCv) {
                // Manual upload always wins.
                try { if (checkbox) checkbox.checked = false; } catch (e) { }
                let newName = fileInput.getAttribute('data-new-name');
                if (!newName) newName = `${user.UserId.NameId}_CV_${Date.now()}.${fileInput.files[0].name.split('.').pop()}`;
                resumeId = await uploadFile(fileInput.files[0], newName, digest, LIB_SERVER_RELATIVE_URL);
            } else if (checkbox && checkbox.checked) {
                resumeId = await resolveInitialResumeId(user);
            }

            // If user explicitly removed the CV selection, do NOT fall back to cached/existing values
            const resumeRemoved = window.__jobDraftResumeRemoved === true;
            if (!resumeRemoved && !resumeId) {
                if (window.__jobDraftResumeId) {
                    resumeId = window.__jobDraftResumeId;
                } else if (existingJob && existingJob.ResumeId) {
                    resumeId = existingJob.ResumeId;
                }
            }

            // --- 3. ADDITIONAL FILES HANDLING ---
            const addFileInput = document.getElementById('additional-files-input');
            let additionalIds = [];

            if (Array.isArray(window.__jobAdditionalFiles) && window.__jobAdditionalFiles.length > 0) {
                for (let file of window.__jobAdditionalFiles) {
                    const ext = file.name.split('.').pop();
                    const uniqueName = `Attach_${user.UserId.NameId}_${Math.floor(Math.random() * 100000)}.${ext}`;
                    const attachId = await uploadFile(file, uniqueName, digest, OTHER_ATTACH_LIB_URL);
                    additionalIds.push(attachId);
                }
            }

            if (additionalIds.length === 0) {
                const additionalRemoved = window.__jobDraftAdditionalRemoved === true;
                if (!additionalRemoved) {
                    if (Array.isArray(window.__jobDraftAdditionalIds) && window.__jobDraftAdditionalIds.length > 0) {
                        additionalIds = window.__jobDraftAdditionalIds.slice(0);
                    } else if (existingJob && existingJob[otherFieldInfo.valueProp]) {
                        const ex = existingJob[otherFieldInfo.valueProp];
                        if (Array.isArray(ex)) {
                            additionalIds = ex.slice(0);
                        } else if (ex && ex.results && Array.isArray(ex.results)) {
                            additionalIds = ex.results.slice(0);
                        } else if (typeof ex === 'number') {
                            additionalIds = [ex];
                        }
                    }
                }
            }

            // --- 4. PREPARE PAYLOADS ---
            const detailsPayload = {
                Title: empName,

                EmployeeName: empName,
                EmployeeID: empID,
                Email: empEmail,
                ResumeId: resumeId
            };

            // Determine if OtherAttachments is multi-lookup using field schema (more reliable than guessing from item values)
            let isOtherMulti = (otherFieldInfo && typeof otherFieldInfo.allowMulti === 'boolean') ? otherFieldInfo.allowMulti : null;
            if (isOtherMulti === null) {
                // Fallback: if we can't read schema, assume multi when we have more than one file.
                isOtherMulti = additionalIds.length > 1;
            }
            const otherPayloadValue = (isOtherMulti === true)
                ? { results: additionalIds }
                : (additionalIds.length > 0 ? additionalIds[0] : null);

            const jobPayload = {
                "Title": `${empName}`,
                "EmployeeID": String(empID),
                "JobIDId": parseInt(jobId),
                "EmployeeEmail": empEmail,
                "IsActive": !isDraft,
                "Status": isDraft ? "Draft" : "Recieved",
                "AppliedDate": new Date(),
                "ResumeId": resumeId,
                [otherFieldInfo.valueProp]: otherPayloadValue
            };

            // --- 5. EXECUTE UPSERTS ---
            const upsertItem = async (listName, itemId, payload) => {
                const listInfo = await spJson(webUrl() + `/_api/web/lists/getbytitle('${listName}')?$select=ListItemEntityTypeFullName`);
                const entityTypeName = listInfo.ListItemEntityTypeFullName;

                let url = webUrl() + `/_api/web/lists/getbytitle('${listName}')/items`;
                let headers = {
                    "Accept": "application/json;odata=verbose",
                    "Content-Type": "application/json;odata=verbose",
                    "X-RequestDigest": digest
                };

                if (itemId) {
                    url += `(${itemId})`;
                    headers["X-HTTP-Method"] = "MERGE";
                    headers["IF-MATCH"] = "*";
                }

                payload["__metadata"] = { "type": entityTypeName };

                return fetch(url, {
                    method: "POST",
                    body: JSON.stringify(payload),
                    headers: headers
                });
            };

            const tryGetVacancyTitle = async (jobIdText) => {
                try {
                    const safeId = parseInt(String(jobIdText || "0"), 10);
                    if (!safeId || safeId <= 0) return "";
                    const res = await spJson(webUrl() + `/_api/web/lists/getbytitle('Vacancies')/items(${safeId})?$select=JobTitle/Title&$expand=JobTitle`);
                    return (res && res.JobTitle && res.JobTitle.Title) ? String(res.JobTitle.Title) : "";
                } catch (e) {
                    return "";
                }
            };

            const logNotification = async (opts) => {
                try {
                    const listInfo = await spJson(webUrl() + `/_api/web/lists/getbytitle('Notifications')?$select=ListItemEntityTypeFullName`);
                    const entityTypeName = listInfo.ListItemEntityTypeFullName;

                    const payload = {
                        __metadata: { type: entityTypeName },
                        Title: String(opts.jobTitle || '').trim(),
                        UserID: String(opts.userId || '').trim(),
                        UserEmail: String(opts.userEmail || '').trim(),
                        Status: String(opts.statusMessage || '').trim(),
                        IsView: false,
                        JobID: String(opts.jobId || '').trim()
                    };

                    const res = await fetch(webUrl() + `/_api/web/lists/getbytitle('Notifications')/items`, {
                        method: 'POST',
                        body: JSON.stringify(payload),
                        headers: {
                            "Accept": "application/json;odata=verbose",
                            "Content-Type": "application/json;odata=verbose",
                            "X-RequestDigest": digest
                        }
                    });

                    if (!res.ok) {
                        const t = await res.text();
                        // console.warn('[JobApply] Notifications add failed', res.status, t);
                    }
                } catch (e) {
                    // console.warn('[JobApply] Notifications add failed', e);
                }
            };

            await upsertItem(LIST_NAME, detailsItemId, detailsPayload);
            const finalRes = await upsertItem(JOB_LIST_NAME, jobItemId, jobPayload);

            if (!finalRes.ok) throw new Error("List update failed");

            // Cache IDs so refresh will rehydrate the same uploaded files
            try {
                // If the user removed selection, allow caching null/[] (do not fall back to previous cache)
                window.__jobDraftResumeId = resumeId || null;
                window.__jobDraftAdditionalIds = Array.isArray(additionalIds) ? additionalIds.slice(0) : [];
                window.__jobDraftResumeRemoved = false;
                window.__jobDraftAdditionalRemoved = false;
                // Clear accumulated File objects – they have been uploaded
                window.__jobAdditionalFiles = [];
            } catch (e) {
            }

            if (!isDraft) {
                setAppliedUiState(true, jobPayload.Status);
                const vacancyTitle = await tryGetVacancyTitle(jobId);
                const jobTitleForNotification = vacancyTitle || 'Job Application';
                await logNotification({
                    jobTitle: jobTitleForNotification,
                    jobId: jobId,
                    userId: empID,
                    userEmail: empEmail,
                    statusMessage: `Your application for the position of ${jobTitleForNotification} has been received.`
                });
            }

            submitSucceeded = true;
            showSuccessDialog(
                isDraft ? (isArabic ? "تم حفظ المسودة" : "Draft Saved") : (isArabic ? "تم إرسال بنجاح" : "Successfully Sent"),
                isDraft ? (isArabic ? "يمكنك العودة لاحقاً لإكمال الطلب" : "You can return later to complete your application.") : (isArabic ? "شكراً لك! تم استلام طلبك" : "Thank you! Your application has been received."),
                isArabic
            );
            // Redirect to AllJobOpenings after submit or draft
            const allJobsUrl = window.location.origin + window.location.pathname.replace(/\/[^/]+\.aspx$/i, '/AllJobOpenings.aspx');
            setTimeout(() => { window.location.href = allJobsUrl; }, 1500);

        } catch (error) {
            // console.error("Detailed Error:", error);
            showSuccessDialog(isArabic ? "خطأ" : "Error", isArabic ? "فشل الإرسال. تأكد من تحديد جميع الملفات المطلوبة." : "Submission failed. Ensure all required files are selected.", isArabic);
        } finally {
            // 3. Reset Button State (only on error; success redirects away)
            if (!submitSucceeded) {
                window.__jobIsSubmitting = false;
                submitBtn.disabled = false;
                draftBtn.disabled = false;
                activeBtn.innerHTML = originalContent;
            }
        }
    };

    function sanitizeFilePart(s) {
        return String(s || "").replace(/[~"#%&*:<>?\/\\{|}]+/g, " ").replace(/\s+/g, " ").trim().replace(/\s/g, "_");
    }

    async function getRequestDigest() {
        const res = await fetch(
            webUrl() + "/_api/contextinfo",
            {
                method: "POST",
                headers: {
                    Accept: "application/json;odata=verbose",
                },
            }
        );

        const data = await res.json();
        return data.d.GetContextWebInformation.FormDigestValue;
    }

    let __popupOriginalParent = null;
    let __popupOriginalNextSibling = null;
    window.showSuccessDialog = function (title, message, isArabic) {
        console.log("Success Dialog Shown", title, message, isArabic);
        const popup = document.getElementById("Popup-job-apply");
        if (!popup) return;

        if (!__popupOriginalParent) {
            __popupOriginalParent = popup.parentNode;
            __popupOriginalNextSibling = popup.nextSibling;
        }

        if (popup.parentNode !== document.body) {
            document.body.appendChild(popup);
        }

        if(String(title || '').trim() === "Warning") {
            document.getElementById("success-icon").style.display = "none";
            document.getElementById("warning-icon").style.display = "block";
        } else {
            document.getElementById("success-icon").style.display = "block";
            document.getElementById("warning-icon").style.display = "none";
        }

        const titleEl = document.getElementById("dialogTitle");
        const msgEl = document.getElementById("dialogMessage");

        if (titleEl) titleEl.textContent = String(title || '').trim() || (isArabic ? 'تم' : 'Done');
        if (msgEl) msgEl.textContent = String(message || '').trim();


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


    async function spJson(url, options) {
        const res = await fetch(url, {
            credentials: "same-origin",
            ...options,
            headers: { "Accept": "application/json;odata=nometadata", ...(options?.headers || {}) }
        });
        if (!res.ok) throw new Error(res.status);
        const text = await res.text();
        return text ? JSON.parse(text) : {};
    }

    function currentWebUrl() {
        try {
            const ctx = window._spPageContextInfo;
            if (ctx && ctx.webAbsoluteUrl) return String(ctx.webAbsoluteUrl);
            if (ctx && ctx.webServerRelativeUrl) return window.location.origin.replace(/\/$/, "") + String(ctx.webServerRelativeUrl);
        } catch (e) { }
        return window.location.origin;
    }

    async function getCurrentUser() {
        return await spJson(currentWebUrl().replace(/\/$/, "") + "/_api/web/currentuser", { method: "GET" });
    }

    function getPageWebAbsoluteUrl() {
        try {
            const origin = String(window.location && window.location.origin ? window.location.origin : '').replace(/\/$/, '');
            const path = String(window.location && window.location.pathname ? window.location.pathname : '');
            const sitePath = path.split('/SitePages/')[0];
            if (origin && sitePath) return origin + sitePath;
        } catch (e) { }
        return '';
    }

    async function getPageWebSiteUserIdByEmail(email) {
        const safeEmail = escapeODataString(String(email || '').trim());
        const pageWeb = getPageWebAbsoluteUrl();
        if (!safeEmail || !pageWeb) return '';

        try {
            const res = await spJson(pageWeb + `/_api/web/siteusers?$filter=Email eq '${safeEmail}'&$select=Id,Email&$top=1`, { method: 'GET' });
            if (res && Array.isArray(res.value) && res.value.length > 0 && res.value[0].Id != null) {
                return String(res.value[0].Id).trim();
            }
        } catch (e) { }

        return '';
    }

    async function getPageWebCurrentUserId() {
        const pageWeb = getPageWebAbsoluteUrl();
        if (!pageWeb) return '';

        try {
            const current = await spJson(pageWeb + '/_api/web/currentuser', { method: 'GET' });
            if (current && current.Id != null) return String(current.Id).trim();
        } catch (e) { }

        return '';
    }

    function getPageContextUserId() {
        try {
            const ctx = window._spPageContextInfo;
            if (ctx && ctx.userId != null) return String(ctx.userId).trim();
        } catch (e) { }
        return '';
    }

    async function getInterestedJobsIdentity(user) {
        const employeeEmail = String(user && user.Email ? user.Email : '').trim();

        if (user && user.UserId && user.UserId.NameId) {
            return { employeeId: String(user.UserId.NameId), employeeEmail, identitySource: 'pageWebCurrentUser' };
        }
        const pageContextId = getPageContextUserId();
        if (pageContextId) {
            return { employeeId: pageContextId, employeeEmail, identitySource: 'pageContextUserId' };
        }

        const pageWebSiteUserId = await getPageWebSiteUserIdByEmail(employeeEmail);
        if (pageWebSiteUserId) {
            return { employeeId: pageWebSiteUserId, employeeEmail, identitySource: 'pageWebSiteUsersByEmail' };
        }

        const pageWebCurrentUserId = await getPageWebCurrentUserId();
        if (pageWebCurrentUserId) {
            return { employeeId: pageWebCurrentUserId, employeeEmail, identitySource: 'pageWebCurrentUser' };
        }

        throw new Error('Unable to resolve canonical page user ID for Interested Jobs.');
    }

    async function buildInterestedJobsUserFilter(user) {
        const parts = [];
        const identity = await getInterestedJobsIdentity(user);
        const email = identity.employeeEmail;
        const userId = identity.employeeId;

        if (email) parts.push(`EmployeeEmail eq '${escapeODataString(email)}'`);
        if (userId) parts.push(`EmployeeID eq '${escapeODataString(userId)}'`);

        return parts.length ? `(${parts.join(' or ')})` : '';
    }

    async function getInterestedJobsForUser(user, jobId) {
        const filters = [await buildInterestedJobsUserFilter(user)];
        if (jobId) filters.push(`JobID eq '${escapeODataString(String(jobId))}'`);
        const query = filters.length ? `$filter=${filters.join(' and ')}&$select=Id,JobID,EmployeeID,EmployeeEmail` : '$select=Id,JobID,EmployeeID,EmployeeEmail';
        return await spJson(webUrl() + `/_api/web/lists/getbytitle('Interested Jobs')/items?${query}`);
    }

    async function getEmployeeIdByEmail(email) {
        const safeEmail = escapeODataString(String(email || "").trim());
        if (!safeEmail) return "";
        try {
            const detailsUrl = webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$filter=Email eq '${safeEmail}'&$select=EmployeeID`;
            const detailsRes = await spJson(detailsUrl);

            const employeeId = (detailsRes.value && detailsRes.value.length > 0 && detailsRes.value[0].EmployeeID) ? String(detailsRes.value[0].EmployeeID) : "";
            return employeeId;
        } catch (e) {
            return "";
        }
    }

    async function getFileInfoByUrl(serverRelUrl) {
        return await spJson(webUrl() + `/_api/web/GetFileByServerRelativeUrl('${encodeURIComponent(serverRelUrl).replace(/%2F/g, "/")}')?$select=Name,ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields`, { method: "GET" });
    }

    async function resolveInitialResumeId(user) {
        const safeEmail = escapeODataString(user.Email);
        const detailsUrl = webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$top=1&$orderby=Id desc&$filter=Email eq '${safeEmail}'&$select=Id,ResumeId`;
        const detailsRes = await spJson(detailsUrl);

        if (!detailsRes.value || detailsRes.value.length === 0) {
            throw new Error("No Resume record found.");
        }

        let resumeId = detailsRes.value[0].ResumeId;
        if (resumeId) return resumeId;

        // Fallback: query the folder directly. This avoids relying on list title or Author/Editor metadata.
        const folderUrl = webUrl() + `/_api/web/GetFolderByServerRelativeUrl('${LIB_SERVER_RELATIVE_URL}')/Files?$top=10&$orderby=TimeLastModified desc&$select=Name,ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields`;
        const folderRes = await spJson(folderUrl);
        if (folderRes && Array.isArray(folderRes.value) && folderRes.value.length > 0) {
            const files = folderRes.value;
            const uid = String(user.UserId.NameId);
            const uidMatches = files.filter(f => f && f.Name && String(f.Name).indexOf(uid) > -1);
            const nonManualForUser = uidMatches.find(f => f && f.Name && !isGeneratedManualCvName(f.Name, uid));
            const anyNonManual = files.find(f => f && f.Name && isGeneratedManualCvName(f.Name, uid));
            //|| files[0]
            const match = nonManualForUser || uidMatches[0] || anyNonManual;
            const id = match && match.ListItemAllFields && match.ListItemAllFields.Id;
            if (id) return id;
        }

        throw new Error("Initial CV not found.");
    }

    async function getLookupIsMulti(listTitle, fieldInternalOrTitle) {
        try {
            const url = webUrl() + `/_api/web/lists/getbytitle('${listTitle}')/fields/getbyinternalnameortitle('${fieldInternalOrTitle}')?$select=AllowMultipleValues,TypeAsString,InternalName`;
            const res = await spJson(url, { method: 'GET' });
            return !!(res && res.AllowMultipleValues);
        } catch (e) {
            return null;
        }
    }

    // === CORE LOGIC ===

    async function autoFillForm() {
        try {
            // console.log('[AutoFill] Starting auto-fill process...');
            const user = await getCurrentUser();
            // console.log('[AutoFill] Current User Data:', user);

            const selectors = [
                { name: 'Email', sel: 'input[name="Email-readonly"], input[name="Email"], .email-field input' },
                { name: 'EmployeeName', sel: 'input[name="EmployeeName-readonly"], input[name="EmployeeName"], .name-field input' },
                { name: 'EmployeeID', sel: 'input[name="EmployeeID-readonly"], input[name="EmployeeID"], .id-field input' }
            ];
            // Enhanced polling: 20 attempts (10 seconds), multiple selectors
            let attempts = 0;
            const maxAttempts = 20;
            const interval = setInterval(() => {
                attempts++;
                // console.log(`[AutoFill] Attempt ${attempts}/${maxAttempts}`);

                let allFieldsFound = true;
                selectors.forEach(({ name, sel }) => {
                    const field = document.querySelector(sel);
                    if (!field) {
                        // console.log(`[AutoFill] Field not found: ${name} (${sel})`);
                        allFieldsFound = false;
                        return;
                    }

                    const value = name === 'Email' ? (user.Email || '') :
                        name === 'EmployeeName' ? (user.Title || '') :
                            String(user.UserId && user.UserId.NameId != null ? user.UserId.NameId : '');

                    if (field.value !== value) {
                        // Force set multiple ways for readonly fields
                        field.value = value;
                        field.setAttribute('value', value);
                        field.innerText = value; // For contenteditable fallback

                        // Trigger full set of events
                        ['input', 'change', 'keyup', 'paste'].forEach(eventType => {
                            field.dispatchEvent(new Event(eventType, { bubbles: true }));
                        });

                        // console.log(`[AutoFill] Set ${name}: "${value}"`);
                    }
                });

                if (allFieldsFound) {
                    clearInterval(interval);
                    // console.log('[AutoFill] All fields filled successfully');
                    return;
                }

                if (attempts >= maxAttempts) {
                    clearInterval(interval);
                    // console.warn('[AutoFill] Timed out after', maxAttempts, 'attempts. Manual fields may be needed.');
                }
            }, 500);

        } catch (e) {
            // console.error('[AutoFill] Failed:', e);
        }
    }

    // --- Drag & Drop Support for CV ---
    // 2. Handle Manual Upload Selection
    function initManualUpload() {
        // CV Upload (Single)
        const cvWrapper = document.getElementById('job-file-upload-cv');
        const cvInput = cvWrapper.querySelector('input[type="file"]');
        const cvLabel = cvWrapper.querySelector('.job-file-title');

        const cvOriginalHTML = cvLabel.innerHTML; // Store original "Click to browse" text

        // Additional Files (Multiple)
        const addWrapper = document.getElementById('job-file-upload-additional');
        const addInput = addWrapper.querySelector('input[type="file"]');
        const addLabel = addWrapper.querySelector('.job-file-title');
        const addOriginalHTML = addLabel.innerHTML;

        // Prevent browser from navigating to / opening dropped files anywhere on the page.
        // Must be at document level — element-level stopPropagation alone is not enough.
        if (!document.__jobDragDropGuarded) {
            document.addEventListener('dragover', function (e) { e.preventDefault(); }, false);
            document.addEventListener('drop', function (e) { e.preventDefault(); }, false);
            document.__jobDragDropGuarded = true;
        }
        // --- CV Delete Logic ---
        cvWrapper.addEventListener('click', (e) => {
            if (e.target.classList.contains('delete-file-btn')) {
                e.preventDefault();
                cvInput.value = ""; // Clear the file input
                cvInput.removeAttribute('data-new-name');
                window.__jobDraftResumeId = null;
                window.__jobDraftResumeRemoved = true;
                cvLabel.innerHTML = cvOriginalHTML; // Show the upload prompt again
            }
        });

        // Prevent default behavior on drag events
        cvWrapper.addEventListener('dragover', function (e) {
            e.preventDefault(); // Prevent default to allow drop
            e.stopPropagation(); // Stop further propagation of the event
            cvWrapper.classList.add('dragover'); // Add visual cue that an item can be dropped
        });

        // Remove the dragover class when dragging leaves the drop zone
        cvWrapper.addEventListener('dragleave', function () {
            cvWrapper.classList.remove('dragover');
        });

        // Handle file drop
        cvWrapper.addEventListener('drop', async function (e) {
            e.preventDefault(); // Prevent default behavior (e.g., opening the file)
            e.stopPropagation(); // Stop further propagation of the event
            cvWrapper.classList.remove('dragover'); // Remove the visual cue

            const files = e.dataTransfer.files; // Get dropped files
            if (files.length > 0) {
                const file = files[0]; // Assuming single file drop for CV
                clearUploadError(cvWrapper);
                if (!validateFile(file, cvWrapper)) return; // Validate the file

                // Assign dropped file to input
                const dt = new DataTransfer();
                dt.items.add(file);
                cvInput.files = dt.files;
                cvInput.dispatchEvent(new Event('change')); // Trigger change event

                // Update label to show file name
                cvLabel.innerHTML = `
                <div>
                     <b>${file.name}</b>
                    <button type="button" class="btn btn-danger delete-file-btn">×</button>
                </div>`;
            }
        });

        cvInput.addEventListener('change', async function () {
            const file = this.files[0];
            if (!file) return;
            clearUploadError(cvWrapper);
            if (!validateFile(file, cvWrapper)) { this.value = ""; return; }

            const user = await getCurrentUser();
            const newName = `${sanitizeFilePart(user.Title)}_${user.UserId.NameId}_CV_${Math.floor(Math.random() * 1000)}.${file.name.split('.').pop()}`;
            this.setAttribute('data-new-name', newName);

            cvLabel.innerHTML = `
                    <div class="uploaded-file">
                        <div class="uploaded-file-icon">
                            <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                                <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                                <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                            </svg>
                            <div class="file-name-size d-flex flex-column gap-1">
                                <b style="color: #002F70; font-weight:500; font-size:14px">${file.name}</b>
                                <small style="color:#6c757d">${file.size >= 1048576 ? (file.size / 1048576).toFixed(1) + ' MB' : (file.size / 1024).toFixed(1) + ' KB'}</small>
                            </div>
                        </div>
                        <button type="button" class="delete-file-btn" 
                                style="color: #002F70;
                                border: 0.8px solid #D1DCE8 !important;
                                border-radius: 30px;
                                background:#FFFFFF;
                                height: 38px;
                                width: 85px;
                                display: flex !important;
                                align-items: center !important;
                                justify-content: center;">× Remove</button>
                    </div>`;
        });

        // --- Helper: render accumulated additional files in the UI ---
        function renderAdditionalFilesUI() {
            const accumulated = window.__jobAdditionalFiles || [];
            if (accumulated.length === 0) {
                addLabel.innerHTML = addOriginalHTML;
                return;
            }
            let fileNamesHTML = '';
            accumulated.forEach(function (file, i) {
                fileNamesHTML += `<div  class="uploaded-file mt-3">` +
                    `<div class="uploaded-file-icon">
                    <svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                        <path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                    </svg>
                    <div class="file-name-size d-flex flex-column gap-1">
                        <b style="color:#002F70;font-weight:500;font-size:14px">${file.name}</b>
                        <small style="color:#6c757d">${file.size >= 1048576 ? (file.size / 1048576).toFixed(1) + ' MB' : (file.size / 1024).toFixed(1) + ' KB'}</small>
                    </div>
                    </div>` +
                    `<button type="button" class="delete-file-btn" data-file-index="${i}" title="Remove"
                         style="color: #002F70;
                                border: 0.8px solid #D1DCE8 !important;
                                border-radius: 30px;
                                background:#FFFFFF;
                                height: 38px;
                                width: 85px;
                                display: flex !important;
                                align-items: center !important;
                                justify-content: center;">× Remove</button>` +
                    `</div>`;
            });
            addLabel.innerHTML =
                `<div class="mb-2"><b>Selected Files (${accumulated.length}/3):</b></div>` +
                fileNamesHTML +
                `<button type="button" class="btn btn-sm btn-outline-danger mt-4 delete-file-btn"
                 style="color: #002F70;
                                border: 0.8px solid #D1DCE8 !important;
                                border-radius: 30px;
                                background:#FFFFFF;
                                height: 38px;
                                width: 105px;
                                font-size:16px">Remove All</button>`;
        }

        // --- Additional Files Delete Logic (per-file or clear-all) ---
        addWrapper.addEventListener('click', (e) => {
            const btn = e.target.closest('.delete-file-btn');
            if (!btn) return;
            e.preventDefault();
            const fileIndex = btn.getAttribute('data-file-index');
            if (fileIndex !== null && fileIndex !== '' && !isNaN(parseInt(fileIndex, 10))) {
                // Remove a single file by index
                const i = parseInt(fileIndex, 10);
                if (window.__jobAdditionalFiles && i >= 0 && i < window.__jobAdditionalFiles.length) {
                    window.__jobAdditionalFiles.splice(i, 1);
                }
                if (!window.__jobAdditionalFiles || window.__jobAdditionalFiles.length === 0) {
                    window.__jobDraftAdditionalIds = [];
                    window.__jobDraftAdditionalRemoved = true;
                    try { addInput.value = ""; } catch (ex) { }
                    addLabel.innerHTML = addOriginalHTML;
                } else {
                    renderAdditionalFilesUI();
                }
            } else {
                // Remove all
                window.__jobAdditionalFiles = [];
                window.__jobDraftAdditionalIds = [];
                window.__jobDraftAdditionalRemoved = true;
                try { addInput.value = ""; } catch (ex) { }
                addLabel.innerHTML = addOriginalHTML;
            }
        });

        addWrapper.addEventListener('dragover', function (e) {
            e.preventDefault();
            e.stopPropagation();
            addWrapper.classList.add('dragover');
        });

        addWrapper.addEventListener('dragleave', function () {
            addWrapper.classList.remove('dragover');
        });

        addWrapper.addEventListener('drop', async function (e) {
            e.preventDefault();
            e.stopPropagation();
            addWrapper.classList.remove('dragover');

            const droppedFiles = Array.from((e.dataTransfer && e.dataTransfer.files) || []);
            if (!droppedFiles.length) return;

            if (!Array.isArray(window.__jobAdditionalFiles)) window.__jobAdditionalFiles = [];

            clearUploadError(addWrapper);
            let isValid = true;
            for (const file of droppedFiles) {
                if (!validateFile(file, addWrapper)) { isValid = false; break; }
            }
            if (!isValid) return;

            for (const file of droppedFiles) {
                if (!window.__jobAdditionalFiles.some(function (f) { return f.name === file.name && f.size === file.size; })) {
                    window.__jobAdditionalFiles.push(file);
                }
            }

            if (window.__jobAdditionalFiles.length > 3) {
                const isArabic = getIsArabic();
                showSuccessDialog(isArabic ? "تنبيه" : "Warning", isArabic ? "يمكنك رفع 3 ملفات كحد أقصى." : "You can only upload a maximum of 3 additional files.", isArabic);
                window.__jobAdditionalFiles = window.__jobAdditionalFiles.slice(0, 3);
            }

            window.__jobDraftAdditionalRemoved = false;
            try { addInput.value = ""; } catch (ex) { }
            renderAdditionalFilesUI();
        });

        addInput.addEventListener('change', async function (e) {

            if (e) {
                e.preventDefault();
                e.stopPropagation();
            }

            const newFiles = Array.from(this.files);
            // Reset input immediately so the same file can be re-selected later if needed
            this.value = "";

            if (!Array.isArray(window.__jobAdditionalFiles)) window.__jobAdditionalFiles = [];

            // Validate all newly picked files first
            clearUploadError(addWrapper);
            let isValid = true;
            for (const file of newFiles) {
                if (!validateFile(file, addWrapper)) { isValid = false; break; }
            }
            if (!isValid) return;

            // Merge – skip exact duplicates (same name + size)
            for (const file of newFiles) {
                if (!window.__jobAdditionalFiles.some(function (f) { return f.name === file.name && f.size === file.size; })) {
                    window.__jobAdditionalFiles.push(file);
                }
            }

            if (window.__jobAdditionalFiles.length > 3) {
                const isArabic = getIsArabic();
                showSuccessDialog(isArabic ? "تنبيه" : "Warning", isArabic ? "يمكنك رفع 3 ملفات كحد أقصى." : "You can only upload a maximum of 3 additional files.", isArabic);
                window.__jobAdditionalFiles = window.__jobAdditionalFiles.slice(0, 3);
            }

            window.__jobDraftAdditionalRemoved = false;
            renderAdditionalFilesUI();
        });

        // Helper: show inline upload validation error matching DynamicCRUD edit/add form style
        // - Red border on upload box + red summary line (like dynamic-error)
        // - Yellow detail box with ⚠ per-file message (like dynamic-crud-file-errors)
        function showUploadError(wrapper, specificMessage) {
            var isAr = getIsArabic();
            clearUploadError(wrapper);
            var uploadBox = wrapper ? wrapper.querySelector('.job-file-upload') : null;
            if (uploadBox) {
                uploadBox.style.borderColor = '#dc3545';
                uploadBox.style.borderWidth = '2px';
            }
            if (wrapper) {
                // Red summary line
                var errEl = document.createElement('div');
                errEl.className = 'job-upload-validation-error';
                errEl.style.cssText = 'color:#dc3545;font-size:13px;margin-top:6px;display:flex;align-items:flex-start;gap:6px;';
                errEl.innerHTML = '<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 16 16" fill="#dc3545" style="flex-shrink:0;margin-top:1px"><path d="M8 1.5a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13zM0 8a8 8 0 1 1 16 0A8 8 0 0 1 0 8z"/><path d="M7.25 4.5a.75.75 0 0 1 1.5 0v3a.75.75 0 0 1-1.5 0v-3zm0 6a1 1 0 1 1 0-2 1 1 0 0 1 0 2z"/></svg><span>' + (isAr ? '\u0645\u0644\u0641\u0627\u062a \u063a\u064a\u0631 \u0635\u0627\u0644\u062d\u0629. \u062a\u062d\u0642\u0642 \u0645\u0646 \u0627\u0644\u0646\u0648\u0639 \u0648\u0627\u0644\u062d\u062c\u0645.' : 'Invalid files selected. Check file type and size.') + '</span>';
                wrapper.appendChild(errEl);
                // Yellow detail box
                var warnEl = document.createElement('div');
                warnEl.className = 'job-upload-validation-error';
                warnEl.style.cssText = 'margin-top:4px;padding:8px 12px;background:#FFF3CD;border:1px solid #FFEAA7;border-radius:6px;';
                var warnMsg = document.createElement('div');
                warnMsg.style.cssText = 'color:#856404;font-size:12px;';
                warnMsg.textContent = '\u26a0 ' + specificMessage;
                warnEl.appendChild(warnMsg);
                wrapper.appendChild(warnEl);
            }
        }

        // Helper: clear inline upload validation error
        function clearUploadError(wrapper) {
            var uploadBox = wrapper ? wrapper.querySelector('.job-file-upload') : null;
            if (uploadBox) {
                uploadBox.style.borderColor = '';
                uploadBox.style.borderWidth = '';
            }
            if (wrapper) {
                wrapper.querySelectorAll('.job-upload-validation-error').forEach(function (el) { el.remove(); });
            }
        }

        // Helper validation
        function validateFile(file, wrapper) {
            const isPdfOrDoc = /\.(pdf|doc|docx)$/i.test(file.name);
            if (!isPdfOrDoc) {
                const isArabic = getIsArabic();
                showUploadError(wrapper, isArabic ? `الملف "${file.name}" ليس PDF أو Word.` : `File "${file.name}" is not a PDF or Word document.`);
                return false;
            }
            if (file.size > MAX_MB * 1024 * 1024) {
                const isArabic = getIsArabic();
                showUploadError(wrapper, isArabic ? `الملف "${file.name}" يتجاوز الحد ${MAX_MB}MB.` : `File "${file.name}" exceeds the ${MAX_MB}MB limit.`);
                return false;
            }
            return true;
        }
    }

    async function uploadFile(file, newName, digest, targetLibUrl) {
        if (!newName) throw new Error("Filename missing.");

        // Dynamic URL based on targetLibUrl parameter
        const uploadUrl = webUrl() + `/_api/web/GetFolderByServerRelativeUrl('${targetLibUrl}')/Files/add(url='${newName}',overwrite=true)?$expand=ListItemAllFields`;

        const arrayBuffer = await file.arrayBuffer();
        const res = await spJson(uploadUrl, {
            method: "POST",
            body: arrayBuffer,
            headers: { "X-RequestDigest": digest }
        });

        return res.ListItemAllFields.Id;
    }

    async function getAttachmentFileInfoByItemId(itemId) {
        const id = parseInt(String(itemId || ''), 10);
        if (!id || id <= 0) return null;

        // 1) Try by list title (if correct)
        try {
            const fileUrl = webUrl() + `/_api/web/lists/getbytitle('${OTHER_ATTACH_LIST_TITLE}')/items(${id})/File?$select=Name,ServerRelativeUrl`;
            const info = await spJson(fileUrl);
            if (info && info.ServerRelativeUrl) return info;
        } catch (e) {
            // ignore
        }

        // 2) Try by list server-relative URL
        try {
            const listUrl = encodeURIComponent(OTHER_ATTACH_LIB_URL);
            const fileUrl = webUrl() + `/_api/web/GetList(@v1)/items(${id})/File?$select=Name,ServerRelativeUrl&@v1='${listUrl}'`;
            const info = await spJson(fileUrl);
            if (info && info.ServerRelativeUrl) return info;
        } catch (e) {
            // ignore
        }

        // 3) Fallback: enumerate files in the folder and match ListItemAllFields.Id
        try {
            const folderUrl = webUrl() + `/_api/web/GetFolderByServerRelativeUrl('${OTHER_ATTACH_LIB_URL}')/Files?$top=200&$select=Name,ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields`;
            const res = await spJson(folderUrl);
            if (res && Array.isArray(res.value)) {
                const match = res.value.find(f => f && f.ListItemAllFields && String(f.ListItemAllFields.Id) === String(id));
                if (match && match.ServerRelativeUrl) {
                    return { Name: match.Name, ServerRelativeUrl: match.ServerRelativeUrl };
                }
            }
        } catch (e) {
            // ignore
        }

        return null;
    }

    window.displayInitialCv = async function () {
        const section = document.getElementById('job-file-upload-cv');
        const checkbox = document.getElementById('template');
        const previewSection = document.getElementById('initial-cv-preview');
        const nameLabel = document.getElementById('display-file-name');
        const downloadBtn = document.getElementById('dynamic-download-link');

        if (checkbox.checked) {
            nameLabel.innerText = "Fetching your CV...";

            try {
                const user = await getCurrentUser();

                const resumeId = await resolveInitialResumeId(user);

                // 2. Fetch File details
                const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${resumeId})/File?$select=Name,ServerRelativeUrl`;
                const fileInfo = await spJson(fileUrl);

                if (fileInfo && fileInfo.ServerRelativeUrl) {
                    // 3. Update UI
                    nameLabel.innerText = fileInfo.Name;
                    downloadBtn.href = toAbsoluteUrl(fileInfo.ServerRelativeUrl);
                    downloadBtn.setAttribute('download', fileInfo.Name);

                    // 4. Add/Update Delete Button in the preview area
                    // We check if it exists, if not, we append it next to the download button
                    let deleteBtn = document.getElementById('remove-initial-cv');
                    if (!deleteBtn) {
                        deleteBtn = document.createElement('button');
                        deleteBtn.id = 'remove-initial-cv';
                        deleteBtn.type = 'button';
                        deleteBtn.className = 'cv-selected-clear';
                        deleteBtn.innerHTML = `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"></path>
                    <path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
                  </svg>`;
                        deleteBtn.addEventListener('click', function (e) {
                            e.preventDefault();
                            checkbox.checked = false; // Uncheck the box
                            window.displayInitialCv(); // Re-run toggle logic
                        });
                        downloadBtn.parentNode.appendChild(deleteBtn);
                    }

                    previewSection.style.display = 'block';
                    section.style.display = 'none';
                } else {
                    throw new Error("File not found.");
                }

            } catch (e) {
                // console.error("Initial CV lookup failed:", e);
                const isArabic = getIsArabic();
                showSuccessDialog(isArabic ? "تنبيه" : "Warning", isArabic ? "تعذر العثور على السيرة الذاتية المرفوعة مسبقاً. الرجاء رفعها يدوياً." : "Could not find your initial CV. Please upload one manually.", isArabic);
                checkbox.checked = false;
                previewSection.style.display = 'none';
                section.style.display = 'block';
            }
        } else {
            // Reset view to manual upload
            previewSection.style.display = 'none';
            section.style.display = 'block';

            // Remove delete button if it exists to keep DOM clean
            const deleteBtn = document.getElementById('remove-initial-cv');
            if (deleteBtn) deleteBtn.remove();
        }
    };

    window.viewPreviouslyAddedCv = async function () {
        const isArabic = getIsArabic();
        try {
            const user = await getCurrentUser();
            const resumeId = await resolveInitialResumeId(user);
            const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${resumeId})/File?$select=Name,ServerRelativeUrl`;
            const fileInfo = await spJson(fileUrl);

            if (!fileInfo || !fileInfo.ServerRelativeUrl) {
                throw new Error('Initial CV file not found');
            }

            const a = document.createElement('a');
            a.href = toAbsoluteUrl(fileInfo.ServerRelativeUrl);
            a.download = String(fileInfo.Name || 'CV');
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
        } catch (e) {
            // console.error('[JobDetails] viewPreviouslyAddedCv failed:', e);
            showSuccessDialog(
                isArabic ? 'تنبيه' : 'Warning',
                isArabic ? 'تعذر العثور على السيرة الذاتية المضافة مسبقاً.' : 'Could not find your previously added CV.',
                isArabic
            );
        }
    };

    // Check if the current user has an initial CV and show/hide the checkbox + download button
    window.checkInitialCvAvailability = async function () {
        const setControlsVisibility = (visible) => {
            const wrapper = document.getElementById('initial-cv-controls-wrapper');
            const cb = document.getElementById('template');
            const checkboxItem = cb ? cb.closest('.checkbox-item') : null;
            const viewBtn = document.getElementById('view-previous-cv-btn');
            const parentCol = wrapper || (cb ? cb.closest('.col-md-12') : null);

            if (parentCol) {
                parentCol.style.display = visible ? '' : 'none';
            } else {
                if (checkboxItem) checkboxItem.style.display = visible ? 'flex' : 'none';
                if (viewBtn) viewBtn.style.display = visible ? 'inline-flex' : 'none';
            }

            if (!visible && cb && cb.checked) {
                cb.checked = false;
                const previewSection = document.getElementById('initial-cv-preview');
                const uploadSection = document.getElementById('job-file-upload-cv');
                if (previewSection) previewSection.style.display = 'none';
                if (uploadSection) uploadSection.style.display = 'block';
            }
        };

        try {
            await waitForElement('#template', 6000);
            const user = await getCurrentUser();
            const resumeId = await resolveInitialResumeId(user);

            if (!resumeId) {
                setControlsVisibility(false);
                return;
            }

            // Verify the file actually exists in the 'My Resume' library
            const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${resumeId})/File?$select=Name,ServerRelativeUrl`;
            const fileInfo = await spJson(fileUrl);

            if (fileInfo && fileInfo.ServerRelativeUrl) {
                setControlsVisibility(true);
            } else {
                setControlsVisibility(false);
            }
        } catch (e) {
            // console.log('[JobDetails] No initial CV found for user — hiding initial CV options.');
            setControlsVisibility(false);
        }
    };

    // === NEW FUNCTIONS FOR JOB DETAILS PAGE ===

    // Check if user has already applied to this job
    window.checkApplicationStatus = async function () {
        try {
            const urlParams = new URLSearchParams(window.location.search);
            const jobId = urlParams.get('JobId') || urlParams.get('JobID');
            if (!jobId) {
                // console.log('[JobDetails] No JobId parameter found');
                return;
            }

            const user = await getCurrentUser();
            const safeEmail = escapeODataString(String(user && user.Email ? user.Email : '').trim());

            const otherFieldInfo = await getOtherAttachmentsFieldInfo();
            let candidateEmpIds = [];

            // Prefer EmployeeID from Employee Details, but keep fallbacks in case that lookup fails.
            if (safeEmail) {
                try {
                    const detailsUrl = webUrl() + `/_api/web/lists/getbytitle('${LIST_NAME}')/items?$filter=Email eq '${safeEmail}'&$select=EmployeeID`;
                    const detailsRes = await spJson(detailsUrl);
                    if (detailsRes && detailsRes.value && detailsRes.value.length > 0 && detailsRes.value[0].EmployeeID) {
                        candidateEmpIds.push(String(detailsRes.value[0].EmployeeID));
                    }
                } catch (e) {
                    // console.warn('[JobDetails] Employee Details lookup by email failed', e);
                }
            }

            if (user && user.UserId && user.UserId.NameId != null) {
                candidateEmpIds.push(String(user.UserId.NameId));
            }

            const empIdField = document.querySelector('input[name="EmployeeID-readonly"], input[name="EmployeeID"]');
            if (empIdField && String(empIdField.value || '').trim()) {
                candidateEmpIds.push(String(empIdField.value).trim());
            }

            candidateEmpIds = Array.from(new Set(candidateEmpIds.filter(Boolean)));

            let result = { value: [] };

            // 1) Try finding application by EmployeeID candidates.
            for (const empId of candidateEmpIds) {
                try {
                    const safeEmpId = escapeODataString(empId);
                    const query = `$filter=(EmployeeID eq '${safeEmpId}') and (JobIDId eq ${jobId})&$top=1&$orderby=Id desc&$select=Id,Status,ResumeId,AppliedDate,EmployeeID,EmployeeEmail,${otherFieldInfo.valueProp}`;
                    const url = webUrl() + `/_api/web/lists/getbytitle('${JOB_LIST_NAME}')/items?${query}`;
                    const byEmpId = await spJson(url);
                    if (byEmpId && byEmpId.value && byEmpId.value.length > 0) {
                        result = byEmpId;
                        // console.log('[JobDetails] Found application by EmployeeID:', empId);
                        break;
                    }
                } catch (e) {
                    // console.warn('[JobDetails] EmployeeID application lookup failed for:', empId, e);
                }
            }

            // 2) Fallback by EmployeeEmail when Employee Details/ID data is inconsistent.
            if ((!result.value || result.value.length === 0) && safeEmail) {
                try {
                    const queryByEmail = `$filter=(EmployeeEmail eq '${safeEmail}') and (JobIDId eq ${jobId})&$top=1&$orderby=Id desc&$select=Id,Status,ResumeId,AppliedDate,EmployeeID,EmployeeEmail,${otherFieldInfo.valueProp}`;
                    const urlByEmail = webUrl() + `/_api/web/lists/getbytitle('${JOB_LIST_NAME}')/items?${queryByEmail}`;
                    result = await spJson(urlByEmail);
                    if (result && result.value && result.value.length > 0) {
                        // console.log('[JobDetails] Found application by EmployeeEmail:', safeEmail);
                    }
                } catch (e) {
                    // console.warn('[JobDetails] EmployeeEmail application lookup failed', e);
                }
            }

            // console.log('[JobDetails] Application status query result:', result);

            if (result.value && result.value.length > 0) {
                const application = result.value[0];
                const status = String(application.Status || '').trim();
                // console.log('[JobDetails] Found application with Status:', status);

                // If status is empty or "Draft", hydrate draft data into the form
                if (!status || status.toLowerCase() === 'draft') {
                    // console.log('[JobDetails] Application exists but status is Draft - hydrating saved files');
                    await hydrateDraftFiles(application);
                    return;
                }

                // User has applied - show status badge and CV display
                // console.log('[JobDetails] User has applied - Status:', status);

                // Show status badge and keep it stable across re-renders
                setAppliedUiState(true, status);

                // Hide form
                const formSection = document.querySelector('.job-application-form');
                if (formSection) {
                    formSection.classList.add('d-none');
                }

                // Show CV display section
                const cvDisplaySection = document.getElementById('job-cv-display-section');
                if (cvDisplaySection && application.ResumeId) {
                    cvDisplaySection.classList.remove('d-none');

                    // Fetch CV file details
                    const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${application.ResumeId})/File?$select=Name,ServerRelativeUrl`;
                    const fileInfo = await spJson(fileUrl);

                    if (fileInfo && fileInfo.ServerRelativeUrl) {
                        const fileNameEl = document.getElementById('applied-cv-file-name');
                        const downloadLink = document.getElementById('applied-cv-download-link');
                        const dateText = document.getElementById('applied-date-text');

                        if (fileNameEl) fileNameEl.textContent = fileInfo.Name;
                        if (downloadLink) {
                            downloadLink.href = toAbsoluteUrl(fileInfo.ServerRelativeUrl);
                            downloadLink.setAttribute('download', fileInfo.Name);
                        }
                        if (dateText && application.AppliedDate) {
                            const date = new Date(application.AppliedDate);
                            dateText.textContent = `Applied on: ${date.toLocaleDateString()}`;
                        }
                    }
                }

                // Show additional files (supports single/multi lookup shapes across REST modes)
                const extractLookupIds = function (value) {
                    if (value == null) return [];
                    if (Array.isArray(value)) {
                        return value
                            .map(function (v) {
                                if (typeof v === 'number') return v;
                                if (typeof v === 'string') return parseInt(v, 10);
                                if (v && typeof v.Id === 'number') return v.Id;
                                if (v && typeof v.Id === 'string') return parseInt(v.Id, 10);
                                return NaN;
                            })
                            .filter(function (n) { return Number.isFinite(n) && n > 0; });
                    }
                    if (value && value.results && Array.isArray(value.results)) {
                        return extractLookupIds(value.results);
                    }
                    if (typeof value === 'number') return value > 0 ? [value] : [];
                    if (typeof value === 'string') {
                        const parsed = parseInt(value, 10);
                        return Number.isFinite(parsed) && parsed > 0 ? [parsed] : [];
                    }
                    if (value && typeof value.Id === 'number') return value.Id > 0 ? [value.Id] : [];
                    if (value && typeof value.Id === 'string') {
                        const parsed = parseInt(value.Id, 10);
                        return Number.isFinite(parsed) && parsed > 0 ? [parsed] : [];
                    }
                    return [];
                };

                const lookupCandidates = [
                    application[otherFieldInfo.valueProp],
                    application[(otherFieldInfo.baseInternalName || 'OtherAttachments') + 'Id'],
                    application.OtherAttachmentsId,
                    application.OtherAttachments
                ];
                const otherIds = Array.from(new Set(lookupCandidates.flatMap(extractLookupIds)));
                const addList = document.getElementById('applied-additional-files-list');
                if (otherIds.length > 0) {
                    if (cvDisplaySection) cvDisplaySection.classList.remove('d-none');
                    if (addList) {
                        addList.innerHTML = '';
                        for (const fileId of otherIds) {
                            try {
                                const fInfo = await getAttachmentFileInfoByItemId(fileId);
                                if (fInfo && fInfo.ServerRelativeUrl) {
                                    const row = document.createElement('div');
                                    row.className = 'uploaded-file mt-2';
                                    row.innerHTML = `
                                        <div class="me-3 uploaded-file-icon">
                                            <svg width="22" height="22" viewBox="0 0 22 22" fill="none" xmlns="http://www.w3.org/2000/svg">
                                                <path d="M13.7503 1.83203H5.50033C5.0141 1.83203 4.54778 2.02519 4.20396 2.369C3.86015 2.71282 3.66699 3.17913 3.66699 3.66536V18.332C3.66699 18.8183 3.86015 19.2846 4.20396 19.6284C4.54778 19.9722 5.0141 20.1654 5.50033 20.1654H16.5003C16.9866 20.1654 17.4529 19.9722 17.7967 19.6284C18.1405 19.2846 18.3337 18.8183 18.3337 18.332V6.41536L13.7503 1.83203Z" stroke="#002F70" stroke-width="1.83333" stroke-linecap="round" stroke-linejoin="round" />
                                                <path d="M12.833 1.83203V5.4987C12.833 5.98493 13.0262 6.45124 13.37 6.79506C13.7138 7.13888 14.1801 7.33203 14.6663 7.33203H18.333" stroke="#002F70" stroke-width="1.83333" stroke-linecap="round" stroke-linejoin="round" />
                                                <path d="M14.6663 11.918H7.33301" stroke="#002F70" stroke-width="1.83333" stroke-linecap="round" stroke-linejoin="round" />
                                                <path d="M14.6663 15.582H7.33301" stroke="#002F70" stroke-width="1.83333" stroke-linecap="round" stroke-linejoin="round" />
                                            </svg>
                                            <div class="flex-grow-1">
                                                <div class="fw-bold text-dark mb-0">${fInfo.Name}</div>
                                                <small class="text-muted">Additional attachment</small>
                                            </div>
                                        </div>
                                        <a href="${toAbsoluteUrl(fInfo.ServerRelativeUrl)}" class="btn btn-sm btn-light border d-flex align-items-center gap-2" download="${fInfo.Name}">
                                            <svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
                                                <path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"/>
                                            </svg>
                                            <span class="fw-bold" style="color:#003366;">Download</span>
                                        </a>`;
                                    addList.appendChild(row);
                                }
                            } catch (e) {
                                // console.warn('[JobDetails] Could not fetch additional file', fileId, e);
                            }
                        }
                    }
                } else {
                    if (addList) {
                        addList.innerHTML = '<p style="color:#6c757d; font-size:14px; margin:0;">No additional files were uploaded with this application.</p>';
                    }
                }
            } else {
                setAppliedUiState(false, '');
                // console.log('[JobDetails] No application found - showing form');
            }
        } catch (error) {
            // console.error('[JobDetails] Error checking application status:', error);
            // console.error('[JobDetails] Error details:', error.message, error.stack);
        } finally {
            // Rebind event handlers after DOM changes
            try {
                setTimeout(() => {
                    initCspSafeHandlers();
                }, 100);
            } catch (e) {
                // console.error('[JobDetails] Error rebinding handlers:', e);
            }
        }
    };

    async function hydrateDraftFiles(application) {
        try {
            if (!application) return;

            const otherFieldInfo = await getOtherAttachmentsFieldInfo();

            const cvWrapper = await waitForElement('#job-file-upload-cv');
            const addWrapper = await waitForElement('#job-file-upload-additional');

            // Cache IDs so draft save doesn't overwrite them
            // IMPORTANT: allow null from SharePoint to overwrite local cache
            window.__jobDraftResumeId = (application.ResumeId != null) ? application.ResumeId : null;
            const rawOther = application[otherFieldInfo.valueProp] != null ? application[otherFieldInfo.valueProp] : application.OtherAttachmentsId;
            if (Array.isArray(rawOther)) {
                window.__jobDraftAdditionalIds = rawOther.slice(0);
            } else if (rawOther && rawOther.results && Array.isArray(rawOther.results)) {
                window.__jobDraftAdditionalIds = rawOther.results.slice(0);
            } else if (typeof rawOther === 'number') {
                window.__jobDraftAdditionalIds = [rawOther];
            } else {
                // IMPORTANT: allow empty from SharePoint to overwrite local cache
                window.__jobDraftAdditionalIds = [];
            }

            // Reset explicit removal flags on hydration (SharePoint is now the source of truth)
            window.__jobDraftResumeRemoved = false;
            window.__jobDraftAdditionalRemoved = false;

            // CV UI
            if (cvWrapper && window.__jobDraftResumeId) {
                try {
                    // Decide initial vs manual based on filename when possible.
                    let isInitial = false;
                    let isManualByName = false;
                    let fileInfo0 = null;
                    try {
                        const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${window.__jobDraftResumeId})/File?$select=Name,ServerRelativeUrl`;
                        fileInfo0 = await spJson(fileUrl);
                    } catch (e) {
                        isManualByName = false;
                    }

                    try {
                        const user = await getCurrentUser();
                        if (fileInfo0 && fileInfo0.Name) {
                            isManualByName = isGeneratedManualCvName(fileInfo0.Name, user.UserId.NameId);
                        }
                        const initialId = await resolveInitialResumeId(user);
                        isInitial = (!isManualByName) && (String(initialId) === String(window.__jobDraftResumeId));
                    } catch (e) {
                        isInitial = false;
                    }

                    if (isInitial) {
                        try {
                            const checkbox = document.getElementById('template');
                            if (checkbox) checkbox.checked = true;
                        } catch (e) { }
                        try {
                            await window.displayInitialCv();
                        } catch (e) { }
                    } else {
                        try {
                            const checkbox = document.getElementById('template');
                            if (checkbox) checkbox.checked = false;
                        } catch (e) { }
                        const fileUrl = webUrl() + `/_api/web/lists/getbytitle('My Resume')/items(${window.__jobDraftResumeId})/File?$select=Name,ServerRelativeUrl,Length`;
                        const fileInfo = await spJson(fileUrl);
                        const cvLabel = cvWrapper.querySelector('.job-file-title');
                        const cvInput = cvWrapper.querySelector('input[type="file"]');
                        if (cvLabel && fileInfo && fileInfo.Name) {

                            const name = String(fileInfo.Name);
                            cvLabel.innerHTML = `
                                 <div id="cvSelectedWrap" class="cv-current cv-selected" style="display: flex; opacity: 1;">
<div class="cv-selected-left">
<div class="cv-icon" style="border:none  !important;">
<svg width="23" height="29" viewBox="0 0 23 29" fill="none" xmlns="http://www.w3.org/2000/svg">
<path d="M15.4165 1.41797V3.41797C15.4165 5.3033 15.4165 6.24597 16.0032 6.8313C16.5872 7.41797 17.5298 7.41797 19.4165 7.41797H21.4165" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
<path d="M6.08333 12.75H16.75M6.08333 16.75H16.75M6.08333 20.75H11.6433M0.75 19.4167V8.75C0.75 4.97933 0.75 3.09267 1.922 1.922C3.09267 0.75 4.97933 0.75 8.75 0.75H14.3127C14.8567 0.75 15.13 0.75 15.3753 0.851333C15.6193 0.952667 15.8127 1.14467 16.198 1.53133L21.302 6.63533C21.6887 7.022 21.8807 7.214 21.982 7.45933C22.0833 7.70333 22.0833 7.97667 22.0833 8.52067V19.4167C22.0833 23.1873 22.0833 25.074 20.9113 26.2447C19.7407 27.4167 17.854 27.4167 14.0833 27.4167H8.75C4.97933 27.4167 3.09267 27.4167 1.922 26.2447C0.75 25.074 0.75 23.1873 0.75 19.4167Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
</svg>
 
                            </div>
<div class="file-container d-flex flex-column gap-2 ">
<div id="cvSelectedName" class="cv-filename" style="text-decoration: none;">${name}</div>
<div id="cvSelectedSize" class="cv-filesize">${(fileInfo.Length / 1024).toFixed(1)} KB</div>
</div>
 
                        </div>
<div class="justify-content-end align-items-center d-flex gap-2 ">
<a id="cvSelectedLink" class="cv-tile" href="${fileInfo.ServerRelativeUrl}" rel="noopener" download="${name}" target="_blank"><svg width="19" height="19" viewBox="0 0 19 19" fill="none" xmlns="http://www.w3.org/2000/svg">
<path d="M9.5 13.25L4.8125 8.5625L6.125 7.20312L8.5625 9.64062V2H10.4375V9.64062L12.875 7.20312L14.1875 8.5625L9.5 13.25ZM3.875 17C3.35938 17 2.91812 16.8166 2.55125 16.4497C2.18437 16.0828 2.00062 15.6412 2 15.125V12.3125H3.875V15.125H15.125V12.3125H17V15.125C17 15.6406 16.8166 16.0822 16.4497 16.4497C16.0828 16.8172 15.6412 17.0006 15.125 17H3.875Z" fill="#002F70"></path>
</svg>
 
                            </a>
<button id="cvSelectedClearBtn" style="border:none  !important;" type="button" class="cv-selected-clear" aria-label="Clear selected file"><svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
<path d="M12 2.75C17.0968 2.75 21.25 6.90321 21.25 12C21.25 17.0968 17.0968 21.25 12 21.25C6.90321 21.25 2.75 17.0968 2.75 12C2.75 6.90321 6.90321 2.75 12 2.75Z" stroke="#002F70" stroke-width="1.5"></path>
<path d="M16 8L8 16M8 8L16 16" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"></path>
</svg>
</button>
</div>
 
                    </div>`;
                            const removeBtn = cvWrapper.querySelector('#cvSelectedClearBtn');
                            if (removeBtn) {
                                removeBtn.addEventListener('click', (e) => {
                                    e.preventDefault();
                                    window.__jobDraftResumeId = null;
                                    window.__jobDraftResumeRemoved = true;
                                    try { if (cvInput) { cvInput.value = ""; cvInput.removeAttribute('data-new-name'); } } catch { }
                                    try {
                                        const checkbox = document.getElementById('template');
                                        if (checkbox) checkbox.checked = false;
                                    } catch { }

                                    cvLabel.innerHTML = 'Drag and drop files here, or <span>click to browse</span>';
                                });
                            }
                        }
                    }
                } catch (e) {
                    // ignore
                }
            }

            // Additional attachments UI
            if (addWrapper && Array.isArray(window.__jobDraftAdditionalIds) && window.__jobDraftAdditionalIds.length > 0) {
                const addLabel = addWrapper.querySelector('.job-file-title');
                const addInput = addWrapper.querySelector('input[type="file"]');
                if (addLabel) {

                    const ids = window.__jobDraftAdditionalIds.slice(0, 3);
                    const names = [];
                    for (const id of ids) {
                        try {
                            const info = await getAttachmentFileInfoByItemId(id);
                            if (info && info.Name && info.ServerRelativeUrl) {
                                names.push({
                                    name: String(info.Name),
                                    url: toAbsoluteUrl(info.ServerRelativeUrl)
                                });
                            }

                        } catch (e) {
                            // ignore
                        }
                    }

                    if (names.length > 0) {
                        const lines = names.map(f => `<div style="color: #003366; font-size: 0.9em;"><a href="${f.url}" download="${f.name}">${f.name}</a></div>`).join('');
                        addLabel.innerHTML = `
                             <div class="mb-2"><b>Saved Files (${names.length}/3):</b></div>
                             ${lines}
                             <button type="button" class="btn btn-sm btn-outline-danger mt-2" id="remove-draft-additional">Remove All</button>
                         `;
                        const removeBtn = addWrapper.querySelector('#remove-draft-additional');
                        if (removeBtn) {
                            removeBtn.addEventListener('click', (e) => {
                                e.preventDefault();
                                window.__jobDraftAdditionalIds = [];
                                window.__jobDraftAdditionalRemoved = true;
                                try { if (addInput) addInput.value = ""; } catch { }
                                addLabel.innerHTML = 'Drag and drop files here, or <span>click to browse</span>';
                            });
                        }
                    }
                }
            }
        } catch (e) {
            // ignore
        }
    }

    // Toggle interested job (heart icon)
    window.toggleInterestedJob = async function () {
        try {
            const urlParams = new URLSearchParams(window.location.search);
            const jobId = urlParams.get('JobId') || urlParams.get('JobID');
            try {
                window.__jobInterestedDebug = {
                    phase: 'toggle-start',
                    source: 'JobDetails-PropertyPaneConfig.md',
                    loadedAt: (window.__jobRuntimeSource && window.__jobRuntimeSource.loadedAt) || '',
                    href: String(window.location && window.location.href ? window.location.href : ''),
                    jobId: String(jobId || '')
                };
            } catch (e) { }
            if (!jobId) {
                const isArabic = getIsArabic();
                showSuccessDialog(isArabic ? "تنبيه" : "Warning", isArabic ? "لم يتم العثور على Job ID" : "Job ID not found", isArabic);
                return;
            }

            const user = await getCurrentUser();
            const identity = await getInterestedJobsIdentity(user);
            const digest = await getRequestDigest();

            // Check if job is already in Interested Jobs
            const checkResult = await getInterestedJobsForUser(user, jobId);

            if (checkResult.value && checkResult.value.length > 0) {
                // Remove from Interested Jobs
                const itemId = checkResult.value[0].Id;
                try {
                    window.__jobInterestedDebug = {
                        ...(window.__jobInterestedDebug || {}),
                        phase: 'remove-existing',
                        existingItemId: itemId,
                        identitySource: identity.identitySource || '',
                        pageContextUserId: getPageContextUserId(),
                        apiUserId: user && user.UserId && user.UserId.NameId != null ? String(user.UserId.NameId) : '',
                        payloadEmployeeID: identity.employeeId,
                        payloadEmployeeEmail: identity.employeeEmail
                    };
                } catch (e) { }
                const deleteUrl = webUrl() + `/_api/web/lists/getbytitle('Interested Jobs')/items(${itemId})`;
                await fetch(deleteUrl, {
                    method: 'POST',
                    headers: {
                        'Accept': 'application/json;odata=verbose',
                        'X-RequestDigest': digest,
                        'IF-MATCH': '*',
                        'X-HTTP-Method': 'DELETE'
                    }
                });

                // Re-query after async op to avoid stale reference after any re-render
                setHeartVisual(false);
                showToast('Removed from interested jobs');
            } else {
                // Get vacancy details for Category
                const vacancyUrl = webUrl() + `/_api/web/lists/getbytitle('Vacancies')/items(${jobId})?$select=JobTitle/Title,CategoryId&$expand=JobTitle`;
                const vacancy = await spJson(vacancyUrl);

                // Add to Interested Jobs
                const listInfo = await spJson(webUrl() + `/_api/web/lists/getbytitle('Interested Jobs')?$select=ListItemEntityTypeFullName`);
                const payload = {
                    __metadata: { type: listInfo.ListItemEntityTypeFullName },
                    Title: (vacancy && vacancy.JobTitle && vacancy.JobTitle.Title) ? vacancy.JobTitle.Title : (vacancy.Title || 'Job'),
                    JobID: String(jobId),
                    EmployeeID: identity.employeeId,
                    EmployeeEmail: identity.employeeEmail,
                    CategoryId: vacancy.CategoryId || null
                };

                const createRes = await fetch(webUrl() + `/_api/web/lists/getbytitle('Interested Jobs')/items`, {
                    method: 'POST',
                    body: JSON.stringify(payload),
                    headers: {
                        'Accept': 'application/json;odata=verbose',
                        'Content-Type': 'application/json;odata=verbose',
                        'X-RequestDigest': digest
                    }
                });

                if (!createRes.ok) {
                    const txt = await createRes.text();
                    try {
                        window.__jobInterestedDebug = {
                            ...(window.__jobInterestedDebug || {}),
                            phase: 'create-failed',
                            status: createRes.status,
                            responseText: String(txt || '')
                        };
                    } catch (e) { }
                    throw new Error(`[JobDetails] Interested Jobs create failed: ${createRes.status} ${txt}`);
                }

                try {
                    const created = await createRes.json();
                    const createdId = created && created.d && created.d.Id ? created.d.Id : null;
                    let saved = null;
                    if (createdId) {
                        saved = await spJson(webUrl() + `/_api/web/lists/getbytitle('Interested Jobs')/items(${createdId})?$select=Id,EmployeeID,EmployeeEmail`);
                    }
                    window.__jobInterestedDebug = {
                        identitySource: identity.identitySource || '',
                        pageContextUserId: getPageContextUserId(),
                        apiUserId: user && user.UserId.NameId != null ? String(user.UserId.NameId) : '',
                        payloadEmployeeID: identity.employeeId,
                        payloadEmployeeEmail: identity.employeeEmail,
                        createdItemId: createdId,
                        savedEmployeeID: saved && saved.EmployeeID ? String(saved.EmployeeID) : '',
                        savedEmployeeEmail: saved && saved.EmployeeEmail ? String(saved.EmployeeEmail) : ''
                    };
                    if (saved && String(saved.EmployeeID || '') !== String(identity.employeeId || '')) {
                        // console.warn('[JobDetails] Interested Jobs EmployeeID changed after create (possible flow/automation):', window.__jobInterestedDebug);
                    }
                } catch (verifyErr) {
                    try {
                        window.__jobInterestedDebug = {
                            ...(window.__jobInterestedDebug || {}),
                            phase: 'create-ok-verify-skipped',
                            verifyError: String(verifyErr && verifyErr.message ? verifyErr.message : verifyErr)
                        };
                    } catch (e) { }
                    // console.warn('[JobDetails] Interested Jobs create verification skipped:', verifyErr);
                }

                // Re-query after async op to avoid stale reference after any re-render
                setHeartVisual(true);
                showToast('Added to interested jobs');
            }
        } catch (error) {
            try {
                window.__jobInterestedDebug = {
                    ...(window.__jobInterestedDebug || {}),
                    phase: 'toggle-error',
                    error: String(error && error.message ? error.message : error)
                };
            } catch (e) { }
            // console.error('[JobDetails] Error toggling interested job:', error);
            const isArabic = getIsArabic();
            showSuccessDialog(isArabic ? "خطأ" : "Error", isArabic ? "فشل تحديث الوظائف المهتم بها" : "Failed to update interested jobs", isArabic);
        }
    };

    // Check if job is already in interested jobs on page load
    window.checkInterestedJobStatus = async function () {
        try {
            const urlParams = new URLSearchParams(window.location.search);
            const jobId = urlParams.get('JobId') || urlParams.get('JobID');
            if (!jobId) return;

            const user = await getCurrentUser();
            const result = await getInterestedJobsForUser(user, jobId);

            // Wait for DynamicCRUD to finish rendering the header before applying state
            await waitForElement('#job-heart-icon', 10000);
            setHeartVisual(result.value && result.value.length > 0);
        } catch (error) {
            // console.error('[JobDetails] Error checking interested job status:', error);
        }
    };

    // Download job description (as text file)
    window.downloadJobDescription = function () {
        try {
            const titleEl = document.querySelector('.job-title');
            const descEl = document.querySelector('.job-description');
            const jobTitle = (titleEl && titleEl.textContent) ? String(titleEl.textContent).trim() : 'Job Description';
            const desc = (descEl && descEl.textContent) ? String(descEl.textContent).trim() : '';

            const text = `${jobTitle}\n\n${desc}`;
            const blob = new Blob([text], { type: 'text/plain;charset=utf-8' });
            const url = URL.createObjectURL(blob);

            const a = document.createElement('a');
            a.href = url;
            a.download = `${jobTitle.replace(/[^a-z0-9\-\_\s]/gi, '').replace(/\s+/g, '_') || 'Job_Description'}.txt`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);

            setTimeout(() => URL.revokeObjectURL(url), 1000);
        } catch (e) {
            // console.error('[JobDetails] downloadJobDescription failed:', e);
        }
    };

    // Download job description SP attachment
    window.downloadJobDescriptionAttachment = function () {
        try {
            const url = window.__jobDescriptionAttachmentUrl;
            if (!url) return;
            const a = document.createElement('a');
            a.href = url;
            a.target = '_blank';
            a.rel = 'noopener noreferrer';
            const parts = url.split('/');
            a.download = decodeURIComponent(parts[parts.length - 1].split('?')[0]) || 'Job_Description';
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
        } catch (e) {
            // console.error('[JobDetails] downloadJobDescriptionAttachment failed:', e);
        }
    };

    // Check if vacancy has a job description attachment and show/hide the download button
    window.checkJobDescriptionAttachment = async function () {
        try {
            const urlParams = new URLSearchParams(window.location.search);
            const jobId = urlParams.get('JobId') || urlParams.get('JobID');
            if (!jobId) {
                // console.log('[JobDetails] checkJobDescriptionAttachment: no jobId');
                return;
            }
            // Step 1: get the lookup ID — JobAttachments points to 'Job Description Attachments' library
            const res = await spJson(webUrl() + `/_api/web/lists/getbytitle('Vacancies')/items(${encodeURIComponent(jobId)})?$select=JobAttachmentsId`, { method: 'GET' });
            console.log('[JobDetails] checkJobDescriptionAttachment res:', JSON.stringify(res));
            if (!res) return;
            const raw = res['JobAttachmentsId'];
            // Handles single-value (number) and multi-value ({ results: [...] })
            let fileItemId = null;
            if (raw && typeof raw === 'object' && Array.isArray(raw.results)) {
                fileItemId = raw.results.length > 0 ? raw.results[0] : null;
            } else if (raw != null && raw !== '') {
                fileItemId = parseInt(String(raw), 10) || null;
            }
            // console.log('[JobDetails] checkJobDescriptionAttachment fileItemId:', fileItemId);
            if (!fileItemId) return;
            // Step 2: get file URL from the 'Job Description Attachments' library
            const fileRes = await spJson(webUrl() + `/_api/web/lists/getbytitle('Job Description Attachments')/items(${fileItemId})/File?$select=ServerRelativeUrl,Name`, { method: 'GET' });
            // console.log('[JobDetails] checkJobDescriptionAttachment fileRes:', JSON.stringify(fileRes));
            if (!fileRes || !fileRes.ServerRelativeUrl) return;
            const attachUrl = toAbsoluteUrl(fileRes.ServerRelativeUrl);
            // Step 3: wait for the button to be rendered into the DOM by DynamicCRUD
            const btn = await waitForElement('#job-desc-download-btn', 10000);
            // console.log('[JobDetails] checkJobDescriptionAttachment btn found:', !!btn, 'url:', attachUrl);
            if (attachUrl && btn) {
                window.__jobDescriptionAttachmentUrl = attachUrl;
                btn.style.display = 'inline-flex';
            }
        } catch (e) {
            // console.error('[JobDetails] checkJobDescriptionAttachment failed:', e);
        }
    };

    // Print job details
    window.printJobDetails = function () {
        try {
            window.print();
        } catch (error) {
            // console.error('[JobDetails] Error printing:', error);
            const isArabic = getIsArabic();
            showSuccessDialog(isArabic ? "خطأ" : "Error", isArabic ? "فشلت عملية الطباعة. يرجى المحاولة باستخدام Ctrl+P." : "Failed to print. Please try using your browser's print function (Ctrl+P or Cmd+P).", isArabic);
        }
    };

    // Share job details (mailto)
    window.shareJobDetails = async function () {
        try {
            const url = window.location.href;
            const subject = encodeURIComponent('Dubai Health Job Portal');
            const body = encodeURIComponent(url);
            window.location.href = `mailto:?cc=&subject=${subject}&body=${body}`;
        } catch (error) {
            // console.error('[JobDetails] Error sharing:', error);
            const isArabic = getIsArabic();
            showSuccessDialog(isArabic ? "خطأ" : "Error", (isArabic ? "تعذر فتح تطبيق البريد. شارك الرابط يدوياً: " : "Failed to open email client. Please share manually: ") + window.location.href, isArabic);
        }
    };

    // Set heart icon visual state — always re-queries to avoid stale refs after async/re-render
    function setHeartVisual(liked) {
        window.__jobLikedState = liked; // persist so MutationObserver can reapply after re-render
        _applyHeartVisual();
    }

    function _applyHeartVisual() {
        if (window.__jobLikedState === null || window.__jobLikedState === undefined) return;

        const icon = document.getElementById('job-heart-icon');
        if (!icon) return;

        if (icon.getAttribute('data-liked') === String(window.__jobLikedState)) return;

        const outline = icon.querySelector('.heart-outline') || icon.querySelector('svg:not(.heart-filled)');
        const filled = icon.querySelector('.heart-filled');

        if (outline) outline.style.display = window.__jobLikedState ? 'none' : 'inline-block';
        if (filled) filled.style.display = window.__jobLikedState ? 'inline-block' : 'none';

        icon.setAttribute('data-liked', String(window.__jobLikedState));
    }

    // Watches for DynamicCRUD re-renders that replace #job-heart-icon and reapplies liked state
    function initHeartObserver() {
        if (window.__jobHeartObserver) return;
        let _debounce = null;
        window.__jobHeartObserver = new MutationObserver(function () {
            if (window.__jobLikedState === null || window.__jobLikedState === undefined) return;
            clearTimeout(_debounce);
            _debounce = setTimeout(function () {
                // Only act if #job-heart-icon exists and was freshly rendered (no data-liked attr)
                const icon = document.getElementById('job-heart-icon');
                if (icon && icon.getAttribute('data-liked') !== String(window.__jobLikedState)) {
                    _applyHeartVisual();
                }
            }, 30);
        });
        window.__jobHeartObserver.observe(document.body, { childList: true, subtree: true });
    }

    function setAppliedUiState(hasApplied, statusText) {
        window.__jobHasApplied = !!hasApplied;
        if (typeof statusText === 'string') {
            window.__jobAppliedStatusText = statusText;
        }
        applyAppliedUiState();
    }

    function translateStatusLabel(statusText) {
        const raw = String(statusText || '').trim();
        if (!raw) return '';
        const isArabicUi = getIsArabic();
        if (!isArabicUi) return raw;
        const key = raw
            .toLowerCase()
            .replace(/[_-]+/g, ' ')
            .replace(/[^a-z\s]/g, '')
            .replace(/\s+/g, ' ')
            .trim();
        const map = {
            draft: 'مسودة',
            received: 'تم الاستلام',
            recieved: 'تم الاستلام',
            submitted: 'تم الإرسال',
            approved: 'معتمد',
            rejected: 'مرفوض',
            pending: 'قيد الانتظار',
            review: 'قيد المراجعة',
            'under review': 'قيد المراجعة',
            completed: 'مكتمل'
        };
        return map[key] || raw;
    }

    function applyAppliedUiState() {
        // Guard against recursive observer-triggered updates.
        if (window.__jobApplyingStatusUi) return;

        // Re-detect IsArabic in case header was updated during render.
        detectIsArabicFromHeader();

        const statusBadge = document.getElementById('job-status-badge');
        if (statusBadge) {
            if (window.__jobHasApplied) {
                const translated = translateStatusLabel(window.__jobAppliedStatusText || '');
                const nextText = String(translated || '');
                const needsTextUpdate = String(statusBadge.textContent || '') !== nextText;
                const needsShowClassUpdate = statusBadge.classList.contains('job-status-hidden');
                const needsHiddenAttrUpdate = statusBadge.hasAttribute('hidden');

                if (needsTextUpdate || needsShowClassUpdate || needsHiddenAttrUpdate) {
                    window.__jobApplyingStatusUi = true;
                    try {
                        if (needsTextUpdate) statusBadge.textContent = nextText;
                        if (needsShowClassUpdate) statusBadge.classList.remove('job-status-hidden');
                        if (needsHiddenAttrUpdate) statusBadge.removeAttribute('hidden');
                    } finally {
                        window.__jobApplyingStatusUi = false;
                    }
                }
            } else {
                const needsTextReset = String(statusBadge.textContent || '') !== '';
                const needsHideClassUpdate = !statusBadge.classList.contains('job-status-hidden');

                if (needsTextReset || needsHideClassUpdate) {
                    window.__jobApplyingStatusUi = true;
                    try {
                        if (needsTextReset) statusBadge.textContent = '';
                        if (needsHideClassUpdate) statusBadge.classList.add('job-status-hidden');
                    } finally {
                        window.__jobApplyingStatusUi = false;
                    }
                }
            }
        }

    }

    function initAppliedUiObserver() {
        if (window.__jobAppliedObserver) return;
        let _debounce = null;
        window.__jobAppliedObserver = new MutationObserver(function () {
            if (!window.__jobHasApplied) return;
            clearTimeout(_debounce);
            _debounce = setTimeout(function () {
                applyAppliedUiState();
            }, 30);
        });
        window.__jobAppliedObserver.observe(document.body, {
            childList: true,
            subtree: true,
            attributes: true,
            attributeFilter: ['style', 'class', 'hidden']
        });
    }

    // Show toast notification
    function showToast(message) {
        const toast = document.createElement('div');
        toast.className = 'job-toast-notification';
        toast.textContent = message;
        document.body.appendChild(toast);

        setTimeout(() => {
            toast.classList.add('show');
        }, 100);

        setTimeout(() => {
            toast.classList.remove('show');
            setTimeout(() => {
                document.body.removeChild(toast);
            }, 300);
        }, 3000);
    }

    function initCspSafeHandlers() {
        try {
            if (!window.__jobGlobalSubmitBound) {
                document.addEventListener('submit', (e) => {
                    try {
                        const form = e.target;
                        const inJobSection = !!(form && (
                            (form.closest && form.closest('.job-application-form')) ||
                            (form.querySelector && (
                                form.querySelector('.job-btn-submit') ||
                                form.querySelector('.job-btn-draft') ||
                                form.querySelector('#job-file-upload-cv') ||
                                form.querySelector('input[name="EmployeeName-readonly"], input[name="EmployeeID-readonly"], input[name="Email-readonly"]')
                            ))
                        ));

                        if (!inJobSection) return;

                        e.preventDefault();
                        e.stopPropagation();
                        if (window.handleFormSubmit) window.handleFormSubmit(e, false);
                    } catch (ex) {
                        // console.warn('[JobDetails] submit handler error', ex);
                    }
                }, true);
                window.__jobGlobalSubmitBound = true;
            }

            // Use delegated click handling so buttons keep working after DynamicCRUD re-renders.
            if (!window.__jobGlobalClickBound) {
                document.addEventListener('click', (e) => {
                    try {
                        const target = e.target && e.target.closest
                            ? e.target.closest('#job-heart-icon, .job-print-btn, .job-share-btn, #job-desc-download-btn, #view-previous-cv-btn, .job-btn-submit, .job-btn-draft, #Popup-job-apply .btn-close, #Popup-job-apply .btn-done')
                            : null;
                        if (!target) return;

                        if (target.matches('#job-heart-icon')) {
                            e.preventDefault();
                            e.stopPropagation();
                            // console.log('[JobDetails] Heart clicked');
                            window.toggleInterestedJob && window.toggleInterestedJob();
                            return;
                        }

                        if (target.matches('.job-print-btn')) {
                            e.preventDefault();
                            e.stopPropagation();
                            // console.log('[JobDetails] Print clicked');
                            window.printJobDetails && window.printJobDetails();
                            return;
                        }

                        if (target.matches('.job-share-btn')) {
                            e.preventDefault();
                            e.stopPropagation();
                            // console.log('[JobDetails] Share clicked');
                            window.shareJobDetails && window.shareJobDetails();
                            return;
                        }

                        if (target.matches('#job-desc-download-btn')) {
                            e.preventDefault();
                            e.stopPropagation();
                            window.downloadJobDescriptionAttachment && window.downloadJobDescriptionAttachment();
                            return;
                        }

                        if (target.matches('#view-previous-cv-btn')) {
                            e.preventDefault();
                            e.stopPropagation();
                            window.viewPreviouslyAddedCv && window.viewPreviouslyAddedCv();
                            return;
                        }

                        if (target.matches('.job-btn-submit')) {
                            e.preventDefault();
                            e.stopPropagation();
                            if (window.__jobIsSubmitting) return;
                            window.__jobIsSubmitting = true;
                            window.handleFormSubmit && window.handleFormSubmit(e, false);
                            return;
                        }

                        if (target.matches('.job-btn-draft')) {
                            e.preventDefault();
                            e.stopPropagation();
                            if (window.__jobIsSubmitting) return;
                            window.__jobIsSubmitting = true;
                            window.handleFormSubmit && window.handleFormSubmit(e, true);
                            return;
                        }

                        if (target.matches('#Popup-job-apply .btn-close, #Popup-job-apply .btn-done')) {
                            e.preventDefault();
                            e.stopPropagation();
                            window.closeSuccessDialog && window.closeSuccessDialog();
                        }
                    } catch (ex) {
                        // console.warn('[JobDetails] click handler error', ex);
                    }
                }, true);
                window.__jobGlobalClickBound = true;
            }

            const templateCb = document.getElementById('template');
            if (templateCb && !templateCb.getAttribute('data-csp-bound')) {
                templateCb.addEventListener('change', () => {
                    window.displayInitialCv && window.displayInitialCv();
                });
                templateCb.setAttribute('data-csp-bound', 'true');
            }

            // Ensure form action buttons do not trigger native submit in different render variants.
            document.querySelectorAll('.job-btn-submit, .job-btn-draft').forEach((btn) => {
                try { btn.setAttribute('type', 'button'); } catch (e) { }
            });
        } catch (e) {
            // console.warn('[JobDetails] initCspSafeHandlers failed', e);
        }
    }

    function detectIsArabicFromHeader() {
        try {
            const headerEl = document.getElementById('job-details-header-root');
            if (headerEl) {
                window.__jobHeaderNotFoundLogged = false;
                const isArabicAttr = String(headerEl.getAttribute('data-is-arabic') || '').trim();
                // console.log('[JobDetails] detectIsArabicFromHeader - raw data-is-arabic attr:', JSON.stringify(isArabicAttr));

                // Check if attribute is empty or still contains the template token
                if (!isArabicAttr || isArabicAttr.includes('{') || isArabicAttr.includes('}')) {
                    // console.log('[JobDetails] Header attribute not populated (empty or token), might need to wait for render');
                    // Try to look at the class or other attributes that might indicate Arabic
                    const headerHtml = headerEl.outerHTML.substring(0, 200);
                    // console.log('[JobDetails] Header element start:', headerHtml);
                    return;
                }

                if (isArabicAttr === '1' || isArabicAttr === 'true' || isArabicAttr === 'True') {
                    window.__jobIsArabic = true;
                    window.__jobCurrentItem = { IsArabic: 1 };
                    // console.log('[JobDetails] IsArabic detected from header: true');
                } else if (isArabicAttr === '0' || isArabicAttr === 'false' || isArabicAttr === 'False') {
                    window.__jobIsArabic = false;
                    window.__jobCurrentItem = { IsArabic: 0 };
                    // console.log('[JobDetails] IsArabic detected from header: false');
                } else {
                    // console.log('[JobDetails] Unknown IsArabic value:', isArabicAttr, '(type:', typeof isArabicAttr, ')');
                }
            } else {
                if (!window.__jobHeaderNotFoundLogged) {
                    // console.log('[JobDetails] Header root element not found');
                    window.__jobHeaderNotFoundLogged = true;
                }
            }
        } catch (e) {
            // console.warn('[JobDetails] detectIsArabicFromHeader failed', e);
        }
    }

    function initStatusBadgeObserver() {
        try {
            if (window.__jobStatusBadgeObserver) return;

            let _debounce = null;
            window.__jobStatusBadgeObserver = new MutationObserver(function (mutations) {
                if (window.__jobApplyingStatusUi) return;
                // Watch for any changes to the status badge
                const statusBadge = document.getElementById('job-status-badge');
                if (!statusBadge) return;

                clearTimeout(_debounce);
                _debounce = setTimeout(function () {
                    // console.log('[JobDetails] StatusBadgeObserver - detected change, re-applying with fresh IsArabic detection');
                    detectIsArabicFromHeader();
                    applyAppliedUiState();
                }, 50);
            });

            // Observe the status badge for changes
            const statusBadge = document.getElementById('job-status-badge');
            if (statusBadge) {
                window.__jobStatusBadgeObserver.observe(statusBadge.parentNode || document.body, {
                    childList: true,
                    subtree: true,
                    attributes: true,
                    characterData: true,
                    attributeFilter: ['data-is-arabic', 'class', 'style']
                });
                // console.log('[JobDetails] StatusBadgeObserver initialized');
            }
        } catch (e) {
            // console.warn('[JobDetails] initStatusBadgeObserver failed', e);
        }
    }

    // === Hide heart / print / share / apply form when vacancy is Closed, Cancelled or inactive ===
    window.__jobUnavailable = false;

    function isVacancyUnavailable(item) {
        if (!item) return false;
        const pick = function (names) {
            for (let i = 0; i < names.length; i++) {
                const v = item[names[i]];
                if (v !== undefined && v !== null && v !== '') return v;
            }
            return undefined;
        };
        const isFalse = function (v) {
            if (v === false || v === 0) return true;
            const s = String(v).trim().toLowerCase();
            return s === '0' || s === 'false' || s === 'no' || s === 'off';
        };

        // Status text: Closed / Cancelled / Deactivated
        const st = pick(['Status', 'VacancyStatus', 'JobStatus']);
        const statusText = String(st && typeof st === 'object' ? (st.Label || st.Value || '') : (st == null ? '' : st)).trim().toLowerCase();
        if (/(closed|cancel|deactivat|inactive)/.test(statusText)) return true;

        // IsActive = false
        const active = pick(['IsActive', 'Active']);
        if (active !== undefined && isFalse(active)) return true;

        // Optional separate flag, if the list has one
        const closed = pick(['IsClosed', 'Closed']);
        if (closed !== undefined && parseTruthyFlag(closed)) return true;

        return false;
    }

    window.applyJobAvailability = async function () {
        try {
            const urlParams = new URLSearchParams(window.location.search);
            const jobId = urlParams.get('JobId') || urlParams.get('JobID');
            if (!jobId) return;
            // No $select on purpose: works whatever the exact internal names are (Status / IsActive ...)
            const item = await spJson(webUrl() + `/_api/web/lists/getbytitle('Vacancies')/items(${encodeURIComponent(jobId)})`, { method: 'GET' });
            window.__jobUnavailable = isVacancyUnavailable(item);
            // The class lives on <html>, so it survives DynamicCRUD re-renders; the CSS does the hiding.
            document.documentElement.classList.toggle('job-unavailable', window.__jobUnavailable);
            // console.log('[JobDetails] Vacancy unavailable:', window.__jobUnavailable, { Status: item && item.Status, IsActive: item && item.IsActive });
        } catch (e) {
            // console.warn('[JobDetails] applyJobAvailability failed', e);
        }
    };

    // Safety net: never submit an application for an unavailable job
    document.addEventListener('click', function (e) {
        if (!window.__jobUnavailable) return;
        const t = e.target && e.target.closest ? e.target.closest('.job-btn-submit, .job-btn-draft') : null;
        if (t) { e.preventDefault(); e.stopImmediatePropagation(); }
    }, true);

    try { applyJobAvailability(); } catch (e) { }
    setTimeout(applyJobAvailability, 600); // re-check after DynamicCRUD finishes rendering

    try { initCspSafeHandlers(); } catch (e) { }
    try { initHeartObserver(); } catch (e) { }
    try { initAppliedUiObserver(); } catch (e) { }
    try { initStatusBadgeObserver(); } catch (e) { }
    try { detectIsArabicFromHeader(); } catch (e) { }
    setTimeout(initManualUpload, 300);
    setTimeout(initCspSafeHandlers, 400);
    setTimeout(detectIsArabicFromHeader, 100); // Re-detect after DynamicCRUD renders
    // Initialize everything — hide the startup loader only after autofill + status check both finish
    setTimeout(async () => {
        try {
            detectIsArabicFromHeader();
            await Promise.all([
                autoFillForm(),
                window.checkInitialCvAvailability(),
                (async () => {
                    // console.log('[JobDetails] Before checkApplicationStatus - re-detecting IsArabic');
                    detectIsArabicFromHeader();
                    await checkApplicationStatus();
                })()
            ]);
        } catch (e) {
            // console.warn('[JobDetails] Startup tasks failed', e);
        } finally {
            window.__dahcHideFormLoader?.();
        }
    }, 300);
    setTimeout(checkInterestedJobStatus, 300);
    setTimeout(checkJobDescriptionAttachment, 200);
})();