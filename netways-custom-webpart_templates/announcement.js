let tinyReady = false;
let editorsReady = false;
function showButtonMessage(id, message, type = "success") {
  const el = document.getElementById(id);
  if (!el) return;

  el.textContent = message;
  el.className = `btn-msg ${type}`;
  el.style.display = "inline";

  setTimeout(() => {
    el.style.display = "none";
    el.textContent = "";
  }, 3000);
}

function showNotification(message, type = "success") {
  let toast = document.getElementById("custom-toast");
  if (!toast) {
    toast = document.createElement("div");
    toast.id = "custom-toast";
    document.body.appendChild(toast);
  }
  toast.className = `toast-msg toast-${type}`;
  toast.innerText = message;
  toast.style.display = "block";

  setTimeout(() => {
    toast.style.display = "none";
  }, 4000);
}

function toggleLoader(show) {
  const loader = document.querySelector("#directorPopup #form-loader");
  if (loader) loader.style.display = show ? "flex" : "none";
}
async function initPopupOnce() {
  if (editorsReady) return;

  await setupEditor(); // TinyMCE
  await fetchTypes();
  await fetchDepartments();
  await fetchGroupes();

  editorsReady = true;
}

async function waitForTinyMCE() {
  while (!window.tinymce || !tinyReady) {
    await new Promise((r) => setTimeout(r, 50));
  }
}

async function addAnnouncement() {
  toggleFormState(true);
  openPopup();
  await initPopupOnce();
  await waitForTinyMCE(); // ✅ مهم
  resetForm();
  toggleFormState(false);
}

let popupInitialized = false;

function openPopup() {
  const source = document.getElementById("add-announcement-popup-content");
  const target = document.getElementById("directorPopup");
  if (!popupInitialized) {
    target.innerHTML = source.innerHTML;
    popupInitialized = true;
  }

  target.style.display = "block";
}

async function addAnnouncementById(id) {
  toggleFormState(true);
  openPopup();
  await initPopupOnce();
  await waitForTinyMCE();

  if (!id) return;
  await loadAnnouncementById(id);
  toggleFormState(false);
}

function loadScript(src) {
  return new Promise((resolve, reject) => {
    // Check if the script is already loaded to prevent duplicates
    if (document.querySelector(`script[src="${src}"]`)) {
      resolve();
      return;
    }

    const script = document.createElement("script");
    script.src = src;
    script.async = true;
    script.onload = () => resolve();
    script.onerror = () => reject(new Error(`Failed to load ${src}`));
    document.head.appendChild(script);
  });
}
/**
 * Sets error message and adds visual red border
 */
function setFieldError(fieldId, message) {
  // 1. Find the error small tag.
  // We look for a small tag with an ID matching 'error-' + fieldId
  let errorElement = document.getElementById("error-" + fieldId);

  // Fallback: look for the next sibling small.field-error if no ID exists
  if (!errorElement) {
    const input = document.getElementById(fieldId);
    if (input) errorElement = input.parentElement.querySelector(".field-error");
  }

  if (errorElement) {
    errorElement.innerText = message;
    errorElement.style.display = "block";
  }

  // 2. Add red border to the input or the TinyMCE container
  const inputField = document.getElementById(fieldId);
  if (inputField) {
    if (fieldId.includes("editor")) {
      // Special handling for TinyMCE
      const editorContainer = inputField.nextElementSibling; // This is usually the TinyMCE div
      if (editorContainer) editorContainer.style.border = "1px solid red";
    } else {
      inputField.classList.add("is-invalid"); // Bootstrap class or custom CSS
      inputField.style.borderColor = "red";
    }
  }
}

/**
 * Resets all error messages and styles
 */
function clearFieldErrors() {
  document.querySelectorAll(".field-error").forEach((el) => {
    el.innerText = "";
    el.style.display = "none";
  });

  document.querySelectorAll(".form-control, .tox-tinymce").forEach((el) => {
    el.style.borderColor = "";
    el.classList.remove("is-invalid");
  });
}

async function setupEditor() {
  const src =
    "https://cdn.tiny.cloud/1/gy4wk6jl0jjvhedvis36a3lk94q7qr3wz659wbk35xggc2gy/tinymce/6/tinymce.min.js";

  await loadScript(src);

  if (!window.tinymce) {
    console.error("TinyMCE not loaded");
    return;
  }

  // shared handler for both editors
  const imageUploadHandler = async (blobInfo, progress) => {
    try {
      const fileName = `${Date.now()}_${blobInfo.filename()}`;
      const buffer = blobInfo.blob();
      const digest = await getRequestDigest();

      const siteUrl =
        "https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem";
      const folderRelativePath =
        "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/Library/Announcements";

      const uploadUrl = `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folderRelativePath}')/Files/add(url='${fileName}',overwrite=true)`;

      const res = await fetch(uploadUrl, {
        method: "POST",
        headers: {
          Accept: "application/json;odata=verbose",
          "X-RequestDigest": digest,
        },
        body: buffer,
      });

      if (!res.ok) {
        const errJson = await res.json().catch(() => ({}));
        throw new Error(
          errJson.error?.message?.value || "SharePoint upload failed"
        );
      }

      const data = await res.json();

      // ✅ FIX: Construct the Full Absolute URL
      // window.location.origin will give you "https://dubaihealthae.sharepoint.com"
      const fullImageUrl = window.location.origin + data.d.ServerRelativeUrl;

      console.log("Image Full URL:", fullImageUrl);
      return fullImageUrl;
    } catch (err) {
      console.error("Image upload error:", err);
      throw err.message || "Image upload failed";
    }
  };
  tinymce.init({
    selector: "#my-editor, #my-ar-editor",
    height: 400,
    plugins: "lists link image table code media wordcount",
    toolbar:
      "undo redo | fontfamily fontsize | bold italic underline forecolor backcolor | " +
      "alignleft aligncenter alignright alignjustify | bullist numlist | link image media | code",
    menubar: true,
    images_upload_handler: imageUploadHandler,

    // ✅ IMPORTANT: These settings prevent TinyMCE from making URLs relative
    relative_urls: false,
    remove_script_host: false,
    convert_urls: true, // ✅ add this
    setup: () => {
      tinyReady = true; // ✅
      editorsReady = true;
      console.log("TinyMCE ready");
    },
  });
}

function displayArEditor() {
  const checkBox = document.getElementById("template");
  const arEditorSection = document.getElementById("ar-editor");

  arEditorSection.style.display = checkBox.checked ? "block" : "none";
}

async function fetchFromList(list) {
  const siteUrl =
    window.location.origin +
    "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem";

  const res = await fetch(
    `${siteUrl}/_api/web/lists/getbytitle('${list}')/items`,
    {
      headers: {
        Accept: "application/json;odata=nometadata",
      },
    }
  );

  const data = await res.json();
  return data.value; // ✅ رجّع البيانات
}

async function fetchTypes() {
  const types = await fetchFromList("Types");

  const typeSelect = document.getElementById("type-add-announcement");
  typeSelect.innerHTML = "";

  types.forEach((type) => {
    const option = document.createElement("option");
    option.value = type.Id;
    option.textContent = type.Title;
    typeSelect.appendChild(option);
  });
}
async function fetchDepartments() {
  const departments = await fetchFromList("Departments");
  const departmentSelect = document.getElementById(
    "department-add-announcement"
  );
  departmentSelect.innerHTML = "";
  departments.forEach((department) => {
    const option = document.createElement("option");
    option.value = department.Id;
    option.textContent = department.Title;
    departmentSelect.appendChild(option);
  });
}

async function fetchGroupes() {
  const groupes = await fetchFromList("Mail Recipients");
  const groupesOption = document.getElementById("groupes");

  groupesOption.innerHTML = "";

  groupes.forEach((department) => {
    // wrapper (div)
    const wrapper = document.createElement("div");
    wrapper.className = "checkbox-item";

    // checkbox
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.name = "to";
    checkbox.value = department.Id; // أو Id حسب حاجتك
    checkbox.id = "item-" + department.Id;

    // label
    const label = document.createElement("label");
    label.setAttribute("for", checkbox.id);
    label.textContent = department.Title;

    wrapper.appendChild(checkbox);
    wrapper.appendChild(label);
    groupesOption.appendChild(wrapper);
  });
}

function closePopup() {
  const target = document.getElementById("directorPopup");

  // 1. Clear TinyMCE contents safely
  if (tinymce.get("my-editor")) {
    tinymce.get("my-editor").setContent("");
  }
  if (tinymce.get("my-ar-editor")) {
    tinymce.get("my-ar-editor").setContent("");
  }

  // 2. Reset the Form fields
  const subject = document.getElementById("subject-add-announcement");
  const department = document.getElementById("department-add-announcement");
  const type = document.getElementById("type-add-announcement");
  const arabicCheckbox = document.getElementById("template");
  const arEditorContainer = document.getElementById("ar-editor");

  if (subject) subject.value = "";
  if (department) department.value = "";
  if (type) type.value = "";

  if (arabicCheckbox) arabicCheckbox.checked = false;
  if (arEditorContainer) arEditorContainer.style.display = "none";

  // 3. Uncheck all checkboxes in the groups section
  const checkboxes = target.querySelectorAll("#groupes input[type='checkbox']");
  checkboxes.forEach((cb) => (cb.checked = false));

  // 4. Remove the ID attribute so the next "New" item doesn't overwrite an old one
  const submitButtons = target.querySelectorAll(
    "button.btn-annoucement-system"
  );
  submitButtons.forEach((btn) => {
    btn.removeAttribute("data-item-id");
  });

  // 5. Hide the popup
  target.style.display = "none";

  console.log("Form reset and closed.");
}
// Function to handle the toggle for Arabic Template
function displayArEditor() {
  const checkBox = document.getElementById("template");
  const arEditorSection = document.getElementById("ar-editor");

  if (checkBox.checked) {
    arEditorSection.style.display = "block";
  } else {
    arEditorSection.style.display = "none";
  }
}
async function getRequestDigest() {
  const res = await fetch(
    "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/_api/contextinfo",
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
async function loadAnnouncementById(id) {
  const res = await fetch(
    `/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/_api/web/lists(guid'A9646BAB-3390-443A-BE98-E7EFC3413D8F')/items(${id})`,
    { headers: { Accept: "application/json;odata=verbose" } }
  );

  const { d: item } = await res.json();

  document.getElementById("subject-add-announcement").value =
    item.Subject || "";
  document.getElementById("department-add-announcement").value =
    item.DepartmentsId || "";
  document.getElementById("type-add-announcement").value = item.TypesId || "";

  tinymce.get("my-editor").setContent(item.Body || "");
  tinymce.get("my-ar-editor").setContent(item.ArabicBody || "");

  if (item.ArabicBody) {
    document.getElementById("template").checked = true;
    document.getElementById("ar-editor").style.display = "block";
  }

  if (Array.isArray(item.GroupId?.results)) {
    item.GroupId.results.forEach((id) => {
      const cb = document.querySelector(`#groupes input[value='${id}']`);
      if (cb) cb.checked = true;
    });
  }
}

function resetForm() {
  document.getElementById("subject-add-announcement").value = "";
  document.getElementById("department-add-announcement").value = "";
  document.getElementById("type-add-announcement").value = "";

  tinymce.get("my-editor").setContent("");
  tinymce.get("my-ar-editor").setContent("");

  document.getElementById("template").checked = false;
  document.getElementById("ar-editor").style.display = "none";

  document
    .querySelectorAll("#groupes input[type='checkbox']")
    .forEach((cb) => (cb.checked = false));
}

// Function to handle form submission
async function submit() {
  // 1. Identify UI elements
  const loader = document.getElementById("form-loader");

  // 2. Data Extraction
  const departmentDropdown = document.getElementById(
    "department-add-announcement"
  );
  const department = departmentDropdown.value;
  const departmentText =
    departmentDropdown.options[departmentDropdown.selectedIndex].text;
  const type = document.getElementById("type-add-announcement").value;
  const typeText = document.getElementById("type-add-announcement").value;
  const subject = document
    .getElementById("subject-add-announcement")
    .value.trim();
  const hasArabicTemplate = document.getElementById("template").checked;

  const groups = [];
  document
    .querySelectorAll("#groupes input[type='checkbox']:checked")
    .forEach((cb) => groups.push(parseInt(cb.value)));

  const enEditor = tinymce.get("my-editor");
  const arEditor = tinymce.get("my-ar-editor");
  const englishTemplate = enEditor ? enEditor.getContent().trim() : "";
  const arabicTemplate =
    hasArabicTemplate && arEditor ? arEditor.getContent().trim() : "";

  // 3. Validation with Custom Toasts (Replaces Alert)
  // 3. Validation (FIELD LEVEL)
  clearFieldErrors();

  if (!department) {
    setFieldError("department-add-announcement", "Please select a department");
    return;
  }

  if (!type) {
    setFieldError("type-add-announcement", "Please select a type");
    return;
  }

  if (!subject) {
    setFieldError("subject-add-announcement", "Subject is required");
    return;
  }
  if (groups.length === 0) {
    setFieldError("groupes", "Please select at least one recipient group");
    return;
  }

  if (!englishTemplate || englishTemplate === "<p><br></p>") {
    setFieldError("my-editor", "English template is required");
    // Scroll to the editor so user sees the error
    document.getElementById("my-editor").scrollIntoView({ behavior: "smooth" });
    return;
  }

  // if (hasArabicTemplate && (!arabicTemplate || arabicTemplate === "<p><br></p>")) {
  //     setFieldError("my-ar-editor", "Arabic template is required");
  //     return;
  // }

  // 4. Start Loading State
  toggleFormState(true);

  const payload = {
    __metadata: { type: "SP.Data.AnnoucementsListItem" },
    DepartmentsId: parseInt(department),
    TypesId: type ? parseInt(type) : null,
    Subject: subject,
    GroupId: { results: groups },
    Body: englishTemplate,
    ArabicBody: hasArabicTemplate ? arabicTemplate : null,
    Status: "Not Sent",
    Date: new Date().toISOString(),
    Sender: "",

    EmailBody: `
  <!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>

<body style="margin:0; padding:20px; background:#f5f5f5; font-family:Segoe UI, Arial, sans-serif;">

<p style="text-align:center; font-size:16px; margin-bottom:15px;">
${departmentText}
</p>

<table width="100%" cellpadding="0" cellspacing="0">
<tr>
<td align="center">
  
  <!-- Main Container -->
  <table width="700" cellpadding="0" cellspacing="0"
    style="background:#ffffff; border:1px solid #dcdcdc; border-radius:6px;">

    <!-- Titles Row -->
    <tr style="background:#fafafa;">
      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc;">
        <strong style="font-size:15px;">Announcement</strong>
      </td>

      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc; text-align:right;" dir="rtl">
        <strong style="font-size:15px;">إعلان</strong>
      </td>
    </tr>

    <!-- Content Row -->
    <tr>
      <td width="50%" valign="top"
        style="padding:15px; font-size:14px; line-height:1.6; border-right:1px solid #e5e5e5;">
        ${englishTemplate}
      </td>

      <td width="50%" valign="top" dir="rtl"
        style="padding:15px; font-size:15px; line-height:1.8; text-align:right;">
        ${arabicTemplate}
      </td>
    </tr>

  </table>
  <!-- /Main Container -->

</td>
</tr>
</table>

<p style="text-align:center; margin-top:10px;">
<a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/SitePages/AnnouncementArchive.aspx"
 style="font-size:12px; color:#666; text-decoration:none;">
Archived Announcements
</a>
</p>

</body>
</html>

        `,
  };

  try {
    const digest = await getRequestDigest();
    const res = await fetch(
      "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/_api/web/lists(guid'A9646BAB-3390-443A-BE98-E7EFC3413D8F')/items",
      {
        method: "POST",
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": digest,
        },
        body: JSON.stringify(payload),
      }
    );

    if (!res.ok) throw new Error("Submission rejected by server.");

    // Success Feedback
    showButtonMessage("submit-msg", "✓ Sent successfully");

    setTimeout(() => {
      closePopup();
      // location.reload();
    }, 2000);
  } catch (err) {
    console.error("Submission error:", err);
    showToast("Error: Failed to send. Please check your connection.", "error");
  } finally {
    toggleFormState(false);
  }
}
// --- UI Helper Functions ---

function toggleFormState(isLoading) {
  // Look for the loader inside the actual visible popup container
  const activePopup = document.getElementById("directorPopup");
  const loader = activePopup ? activePopup.querySelector("#form-loader") : null;

  // Select buttons inside the active popup
  const buttons = activePopup ? activePopup.querySelectorAll("button") : [];

  if (loader) {
    loader.style.display = isLoading ? "flex" : "none";
  }

  buttons.forEach((btn) => (btn.disabled = isLoading));
}
/**
 * Displays a non-blocking message at the top-right of the screen
 * @param {string} message - Text to display
 * @param {string} type - 'success', 'warning', or 'error'
 */
function showToast(message, type = "success") {
  let container = document.getElementById("toast-container");
  if (!container) {
    container = document.createElement("div");
    container.id = "toast-container";
    document.body.appendChild(container);
  }

  const toast = document.createElement("div");
  toast.className = `custom-toast toast-${type}`;

  // Add icon based on type
  const icon = type === "success" ? "✓" : type === "warning" ? "!" : "✕";

  toast.innerHTML = `<span class="toast-icon">${icon}</span> <span class="toast-text">${message}</span>`;
  container.appendChild(toast);

  // Fade in and out
  setTimeout(() => toast.classList.add("show"), 100);
  setTimeout(() => {
    toast.classList.remove("show");
    setTimeout(() => toast.remove(), 500);
  }, 4000);
}

function toggleFormState(isLoading) {
  const loader = document.getElementById("form-loader");
  const buttons = document.querySelectorAll("#add-announcement-popup button");

  if (loader) loader.style.display = isLoading ? "flex" : "none";
  buttons.forEach((btn) => (btn.disabled = isLoading));
}
async function testSubmit() {
  // ===== Basic fields =====
  const departmentDropdown = document.getElementById(
    "department-add-announcement"
  );
  const department = departmentDropdown.value;
  const departmentText =
    departmentDropdown.options[departmentDropdown.selectedIndex].text;
  //   const type = document.getElementById("type-add-announcement").value;
  const type = document.getElementById("type-add-announcement").value;
  const subject = document
    .getElementById("subject-add-announcement")
    .value.trim();
  const hasArabicTemplate = document.getElementById("template").checked;
  // ===== Groups =====
  const groups = [];
  document
    .querySelectorAll("#groupes input[type='checkbox']:checked")
    .forEach((cb) => groups.push(parseInt(cb.value)));

  // ===== TinyMCE content =====
  const enEditor = tinymce.get("my-editor");
  const arEditor = tinymce.get("my-ar-editor");

  const englishTemplate = enEditor ? enEditor.getContent().trim() : "";
  const arabicTemplate =
    hasArabicTemplate && arEditor ? arEditor.getContent().trim() : "";

  // ===== Validation =====
  // 3. Validation (FIELD LEVEL)
  clearFieldErrors();

  if (!department) {
    setFieldError("department-add-announcement", "Please select a department");
    return;
  }

  if (!type) {
    setFieldError("type-add-announcement", "Please select a type");
    return;
  }

  if (!subject) {
    setFieldError("subject-add-announcement", "Subject is required");
    return;
  }
  if (groups.length === 0) {
    setFieldError("groupes", "Please select at least one recipient group");
    return;
  }

  if (!englishTemplate || englishTemplate === "<p><br></p>") {
    setFieldError("my-editor", "English template is required");
    // Scroll to the editor so user sees the error
    document.getElementById("my-editor").scrollIntoView({ behavior: "smooth" });
    return;
  }

  // if (hasArabicTemplate && (!arabicTemplate || arabicTemplate === "<p><br></p>")) {
  //     setFieldError("my-ar-editor", "Arabic template is required");
  //     return;
  // }

  // ===== Payload =====
  // ===== Payload =====
  const payload = {
    __metadata: { type: "SP.Data.AnnouncementsTestListItem" },

    // Single Lookup: Send just the ID as a number, not an object
    DepartmentsId: parseInt(department),

    // Single Lookup: Ensure this matches the internal name (usually TypesId)
    TypesId: type ? parseInt(type) : null,

    Subject: subject,

    // FIX: If 'Group' is a single-select lookup, pass the ID directly.
    // Use the first selected group from your array.
    GroupId: groups.length > 0 ? groups[0] : null,

    Body: englishTemplate,
    ArabicBody: hasArabicTemplate ? arabicTemplate : null,

    Status: "Not Sent",
    Date: new Date().toISOString(),
    Sender: "test",
    EmailBody: `
  <!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>

<body style="margin:0; padding:20px; background:#f5f5f5; font-family:Segoe UI, Arial, sans-serif;">

<p style="text-align:center; font-size:16px; margin-bottom:15px;">
${departmentText}
</p>

<table width="100%" cellpadding="0" cellspacing="0">
<tr>
<td align="center">
  
  <!-- Main Container -->
  <table width="700" cellpadding="0" cellspacing="0"
    style="background:#ffffff; border:1px solid #dcdcdc; border-radius:6px;">

    <!-- Titles Row -->
    <tr style="background:#fafafa;">
      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc;">
        <strong style="font-size:15px;">Announcement</strong>
      </td>

      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc; text-align:right;" dir="rtl">
        <strong style="font-size:15px;">إعلان</strong>
      </td>
    </tr>

    <!-- Content Row -->
    <tr>
      <td width="50%" valign="top"
        style="padding:15px; font-size:14px; line-height:1.6; border-right:1px solid #e5e5e5;">
        ${englishTemplate}
      </td>

      <td width="50%" valign="top" dir="rtl"
        style="padding:15px; font-size:15px; line-height:1.8; text-align:right;">
        ${arabicTemplate}
      </td>
    </tr>

  </table>
  <!-- /Main Container -->

</td>
</tr>
</table>

<p style="text-align:center; margin-top:10px;">
<a href="https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/SitePages/AnnouncementArchive.aspx"
 style="font-size:12px; color:#666; text-decoration:none;">
Archived Announcements
</a>
</p>

</body>
</html>

        `,
  };
  const digest = await getRequestDigest();
  // const digest = await getRequestDigest();

  try {
    const res = await fetch(
      "/sites/Dev-DubaiHealth/English/admin/AnnouncementSystem/_api/web/lists(guid'cd96ad58-82a7-421c-951d-6aee83cfc547')/items",
      {
        // <--- Start of options object
        method: "POST", // <--- Required for creating items
        headers: {
          Accept: "application/json;odata=verbose",
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": digest,
        },
        body: JSON.stringify(payload),
      } // <--- End of options object
    );

    if (!res.ok) {
      // Try to get the error details from SharePoint if the request fails
      const errorData = await res.json();
      console.error("SharePoint Error:", errorData);
      throw new Error("Failed to create item");
    }

    showButtonMessage("test-submit-msg", "✓ Test sent");

    // closePopup(); // Optionally close the popup after success
  } catch (err) {
    console.error("Submission error:", err);
    alert("An error occurred: " + err.message);
  }
}
// 1. Initialize dependencies
document.addEventListener("DOMContentLoaded", async () => {
  initSorting();
  await Promise.all([
    // setupEditor(),
    fetchTypes(),
    fetchDepartments(),
    fetchGroupes(),
  ]);
});
function initSorting() {
  document.addEventListener("click", (e) => {
    const header = e.target.closest(".annoucementSystemTable th[data-column]");
    if (!header) return;

    const table = header.closest("table");
    const tbody = table.querySelector("tbody");
    const rows = Array.from(tbody.querySelectorAll("tr"));

    const columnIndex = Array.from(header.parentNode.children).indexOf(header);
    const type = header.dataset.type;
    const isAscending = header.classList.contains("th-sort-asc");

    rows.sort((a, b) => {
      let aCol = a.children[columnIndex]?.innerText.trim() || "";
      let bCol = b.children[columnIndex]?.innerText.trim() || "";

      if (type === "number") return parseFloat(aCol) - parseFloat(bCol);
      if (type === "date") return new Date(aCol) - new Date(bCol);
      return aCol.localeCompare(bCol, undefined, {
        numeric: true,
        sensitivity: "base",
      });
    });

    if (isAscending) rows.reverse();

    tbody.innerHTML = "";
    tbody.append(...rows);

    // UI reset
    table.querySelectorAll("th").forEach((th) => {
      th.classList.remove("th-sort-asc", "th-sort-desc");
      const arrow = th.querySelector(".sort-arrow");
      if (arrow) arrow.textContent = "⇅";
    });

    header.classList.toggle("th-sort-asc", !isAscending);
    header.classList.toggle("th-sort-desc", isAscending);
    header.querySelector(".sort-arrow").textContent = isAscending ? "↑" : "↓";
  });
}

function updateArrows(activeHeader, asc) {
  document
    .querySelectorAll(".sort-arrow")
    .forEach((a) => (a.textContent = "⇅"));
  activeHeader.querySelector(".sort-arrow").textContent = asc ? "↑" : "↓";
}





//////////////////////////
function getNormalSiteUrl() {
  const url = window.location.href.split('?')[0]; // Remove query strings
  const lowerUrl = url.toLowerCase();

  // Most SharePoint sites follow /sites/ or /teams/ structures
  const siteMarkers = ['/_layouts/', '/lists/', '/sitepages/', '/forms/', '/_api/'];

  let siteUrl = url;

  for (let marker of siteMarkers) {
    if (lowerUrl.indexOf(marker) > -1) {
      siteUrl = url.substring(0, lowerUrl.indexOf(marker));
      break;
    }
  }

  // Clean up trailing slashes
  return siteUrl.replace(/\/$/, "");
}

// Usage

async function getArchiveLink() {
  const siteUrl = getNormalSiteUrl();
  const listName = "Site Settings";
  const archiveKey = "Archive";

  // 1. Ensure we use the correct column name (often 'Title' is used for the key)
  // 2. I'm adding 'select' to make the response cleaner
  const endpoint = `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items?$filter=Title eq '${archiveKey}'`;

  try {
    const response = await fetch(endpoint, {
      headers: { "Accept": "application/json;odata=verbose" }
    });

    if (!response.ok) {
      const errorDetails = await response.text();
      console.error("SharePoint API Error:", errorDetails);
      return null;
    }

    const data = await response.json();

    if (data.d.results && data.d.results.length > 0) {
      // Adjust 'Link' to your actual internal column name
      const result = data.d.results[0].Link || data.d.results[0].Value;
      console.log("Success! Link found:", result);
      return result;
    } else {
      console.warn("No item found with Key:", archiveKey);
      return null;
    }
  } catch (err) {
    console.error("Fetch failed:", err);
  }
}
async function getRichTextByFieldName(fieldName) {
  // Force TinyMCE to sync iframe content to the textarea
  if (window.tinymce) {
    window.tinymce.triggerSave();
  }

  const selector = `textarea[data-tinymce-field="${fieldName}"]`;
  const textarea = document.querySelector(selector);

  if (textarea && textarea.id) {
    const editor = window.tinymce.get(textarea.id);
    if (editor) {
      await editor.uploadImages();

      // 4. Extract the final HTML
      const content = targetEditor.getContent();
      return content;
    }
  }
  return textarea ? textarea.value : "";
}
window.PrepareBody = async function () {
  try {
    if (window.tinymce) window.tinymce.triggerSave();

    const departmentDropdown = document.getElementById("Departments");
    // Check if element exists before accessing properties
    if (!departmentDropdown) throw new Error("Department dropdown not found");

    const departmentText = departmentDropdown.options[departmentDropdown.selectedIndex].text;

    const bodyEn = getRichTextByFieldName('Body');
    const bodyAr = getRichTextByFieldName('ArabicBody');
    // Build your concatenated EmailBody
    const finalHtml = `
               <!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>

<body style="margin:0; padding:20px; background:#f5f5f5; font-family:Segoe UI, Arial, sans-serif;">

<p style="text-align:center; font-size:16px; margin-bottom:15px;">
${departmentText}
</p>

<table width="100%" cellpadding="0" cellspacing="0">
<tr>
<td align="center">
  
  <!-- Main Container -->
  <table width="700" cellpadding="0" cellspacing="0"
    style="background:#ffffff; border:1px solid #dcdcdc; border-radius:6px;">

    <!-- Titles Row -->
    <tr style="background:#fafafa;">
      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc;">
        <strong style="font-size:15px;">Announcement</strong>
      </td>

      <td width="50%" style="padding:10px 15px; border-bottom:1px solid #dcdcdc; text-align:right;" dir="rtl">
        <strong style="font-size:15px;">إعلان</strong>
      </td>
    </tr>

    <!-- Content Row -->
    <tr>
      <td width="50%" valign="top"
        style="padding:15px; font-size:14px; line-height:1.6; border-right:1px solid #e5e5e5;">
        ${bodyEn}
      </td>

      <td width="50%" valign="top" dir="rtl"
        style="padding:15px; font-size:15px; line-height:1.8; text-align:right;">
        ${bodyAr}
      </td>
    </tr>

  </table>
  <!-- /Main Container -->

</td>
</tr>
</table>


</body>
</html>
            `;
    const emailBodyInput = document.getElementById('EmailBody');
    if (emailBodyInput) {
      emailBodyInput.value = finalHtml;
    }
    console.log("EmailBody updated successfully");

  } catch (error) {
    console.error("Error in send process:", error);
    alert("Error sending email.");
  } finally {
  }
};