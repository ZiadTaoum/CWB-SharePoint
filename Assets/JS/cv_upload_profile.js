(function () {
  // === CONFIG ===
  const LIST_NAME = "Employee Details";
  const LOOKUP_INTERNAL_NAME = "Resume";
const TARGET_WEB_URL = "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/ManageCareer";
  // Option A (most common): library title (exactly as shown in Site Contents)
  //const LIB_TITLE = "My Resume";

  // Option B (recommended): library root folder server-relative url (uncomment and set)
  // Example: "/sites/HR/My Resume" or "/sites/HR/Shared Documents/My ResumeFolder"
  const LIB_SERVER_RELATIVE_URL = "/sites/Dev-DubaiHealth/English/admin/ManageCareer/MyResume";

  const MAX_MB = 5;

  // === HELPERS ===    
function webUrl() {
  return TARGET_WEB_URL;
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
    // Prefer direct download param to avoid download.aspx returning an HTML error page
    // (which would get saved as .pdf and fail to open).
    return absolute + (absolute.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
  }

  function sanitizeFilePart(s) {
    return String(s || "")
      .replace(/[~"#%&*:<>?\/\\{|}]+/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .replace(/\s/g, "_");
  }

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

  async function getListEntityType(listTitle) {
    const info = await spJson(
      webUrl() + "/_api/web/lists/getbytitle('" + encodeURIComponent(listTitle) + "')?$select=ListItemEntityTypeFullName",
      { method: "GET" }
    );
    return info.ListItemEntityTypeFullName;
  }

  function setStatus(msg) {
    const el = document.getElementById("cvStatus");
    if (el) el.textContent = msg || "";
  }

  function setDisabledSave(disabled) {
    const btn = document.getElementById("cvSaveBtn");
    if (btn) btn.disabled = !!disabled;
  }

  function showCurrent(serverRelativeUrl, fileName) {
    const wrap = document.getElementById("cvCurrentWrap");
    const link = document.getElementById("cvCurrentLink");
    const name = document.getElementById("cvCurrentName");
    if (!wrap || !link || !name) return;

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
    wrap.style.display = "block";
  }

  function hideCurrent() {
    const wrap = document.getElementById("cvCurrentWrap");
    if (wrap) wrap.style.display = "none";
  }

async function getLibraryRootFolderServerRelativeUrl() {
  return LIB_SERVER_RELATIVE_URL;
}

async function getOrCreateEmployeeDetailsItemId(userId, digest) {
  const userIdText = String(userId);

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
  if (existing) return existing.Id;

  // Create if not found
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
      Title: "Resume - " + userIdText,
      EmployeeID: userIdText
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
      encodeURIComponent(fieldTitleOrInternalName) + "')?$select=Title,InternalName,TypeAsString,AllowMultipleValues",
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
    body[updateFieldName] = { results: [Number(libraryItemId)] };
  } else {
    body[updateFieldName] = Number(libraryItemId);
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
        "')?$select=ServerRelativeUrl,Name,ListItemAllFields/Id&$expand=ListItemAllFields",
      { method: "GET" }
    );
  }

  async function loadCurrentForUser(user) {
    try {
      const folderUrl = await getLibraryRootFolderServerRelativeUrl();
      const safeName = sanitizeFilePart(user.Title || "User");
      const fileName = safeName + "_" + user.Id + ".pdf";
      const serverRelUrl = folderUrl.replace(/\/$/, "") + "/" + fileName;

      const info = await getFileInfoByUrl(serverRelUrl);

      showCurrent(info.ServerRelativeUrl, info.Name || fileName);
    } catch (e) {
      // If not found, hide current
      hideCurrent();
    }
  }

  async function init() {
    let tries = 0;
    while (tries < 60 && !document.getElementById("cvSaveBtn")) {
      await new Promise(r => setTimeout(r, 200));
      tries++;
    }

    const input = document.getElementById("cvFileInput");
    const saveBtn = document.getElementById("cvSaveBtn");
    if (!input || !saveBtn) return;

    setDisabledSave(false);
    setStatus("Loading current CV...");
    const user = await getCurrentUser();
    await loadCurrentForUser(user);
    setStatus("");

    saveBtn.addEventListener("click", async function () {
      try {
        const file = input.files && input.files[0];
        if (!file) {
          setStatus("Please choose a PDF first.");
          return;
        }

        const isPdf =
          (file.type && file.type.toLowerCase() === "application/pdf") ||
          (file.name && file.name.toLowerCase().endsWith(".pdf"));

        if (!isPdf) {
          setStatus("Only PDF files are allowed.");
          return;
        }

        const maxBytes = MAX_MB * 1024 * 1024;
        if (file.size > maxBytes) {
          setStatus("File is too large. Max size is " + MAX_MB + " MB.");
          return;
        }

        setDisabledSave(true);
        setStatus("Saving...");

        const digest = await spDigest();
        const me = await getCurrentUser();

        const safeName = sanitizeFilePart(me.Title || "User");
        const fileName = safeName + "_" + me.Id + ".pdf";

        const folderUrl = await getLibraryRootFolderServerRelativeUrl();
        const uploaded = await uploadOverwrite(file, folderUrl, fileName, digest);

        // resolve library item id + url (upload response varies)
        let libraryItemId = uploaded && uploaded.ListItemAllFields && uploaded.ListItemAllFields.Id;
        let serverRel = uploaded && uploaded.ServerRelativeUrl;

        if (!libraryItemId || !serverRel) {
          const info = await getFileInfoByUrl(folderUrl.replace(/\/$/, "") + "/" + fileName);
          libraryItemId = info.ListItemAllFields.Id;
          serverRel = info.ServerRelativeUrl;
        }

        const employeeItemId = await getOrCreateEmployeeDetailsItemId(me.Id, digest);
        await updateResumeLookup(employeeItemId, libraryItemId, digest);

        showCurrent(serverRel, fileName);

        setStatus("Saved.");
        input.value = "";
      } catch (e) {
        console.error(e);
        setStatus("Save failed: " + (e && e.message ? e.message : e));
      } finally {
        setDisabledSave(false);
      }
    });
  }

  init().catch(function (e) {
    console.error(e);
    setStatus("Init failed: " + (e && e.message ? e.message : e));
  });
})();