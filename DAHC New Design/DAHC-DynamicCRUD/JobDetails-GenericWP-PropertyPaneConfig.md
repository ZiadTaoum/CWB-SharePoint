GenericItemsDetails
GenericItemsDetails • Simplified Universal Details WebPart
Mode
Enable Error Page Mode (Error.aspx)

Off
Data Source
Site Root
/English/admin/ManageCareer
Site root path (e.g., '/English' or '' for current site). Current site: https://dubaihealthae.sharepoint.com/sites/Dev-DubaiHealth
List Name

Vacancies
Auto-Selected Fields
27 fields: Title, ArabicTitle, StartDate, ClosingDate, PostedBy, Applicants, History, Qualification, Sector, Evaluation, Category, Department, Grade, Nationality, JobPurpose, Experience, JobTitle, JobAttachments, Location, IsActive, Status, JobType, IsArabic, ArabicLocation, ArabicJobType, ContentType, Attachments
Primary ID Parameter

JobId
Fetch Folder Files Mode

Enable Image Download

Off
Date & Formatting
Date Format

Default Text for Empty Fields (English)
N/A
Text to display when a field is empty or null in English (e.g., 'N/A', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Default Text for Empty Fields (Arabic)
لا يوجد بيانات
Text to display when a field is empty or null in Arabic (e.g., 'لا يوجد بيانات', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Templates & Styling
Details Template (HTML)
  <!-- /.job-form-main-col -->

  <div class="job-aside-col">
    <div class="job-summary-card">
      <div class="job-summary-header">ملخص الوظيفة</div>
      <div class="job-summary-body">
        <div class="job-summary-row">
          <div class="job-summary-label">تاريخ الانتهاء</div>
          <div class="job-summary-value" id="form-summary-closing-date">{{ClosingDate|date:dd MMM yyyy}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">الموقع</div>
          <div class="job-summary-value" id="form-summary-location">{{ArabicLocation}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">الفئة</div>
          <div class="job-summary-value" id="form-summary-category">{{Category.ArabicTitle}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">القسم</div>
          <div class="job-summary-value" id="form-summary-department">{{Department.ArabicTitle}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">ساعات العمل</div>
          <div class="job-summary-value" id="form-summary-jobtype">{{ArabicJobType}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">المؤهل العلمي</div>
          <div class="job-summary-value" id="form-summary-qualification">{{Qualification.ArabicTitle}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">الجنسية</div>
          <div class="job-summary-value" id="form-summary-nationality">{{Nationality.ArabicTitle}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">الدرجة الوظيفية</div>
          <div class="job-summary-value" id="form-summary-grade">{{Grade.ArabicTitle||Grade.Title}}</div>
        </div>
        <div class="job-summary-row">
          <div class="job-summary-label">الخبرة</div>
          <div class="job-summary-value" id="form-summary-experience">{{Experience}}</div>
        </div>
      </div>
    </div>
  </div>
Date/Time Formatting: {{Date|date}}, {{Date|time}}, {{Date|date:dd MMMM yyyy}}, {{Date|time:h:mm tt}}, {{Date|datetime}}. Use {{FieldName}} for fields, {{#if Field}}...{{/if}} for conditions. Add {{socialComponent}} for likes/comments
No Item Found HTML

HTML to display when item is not found
Custom CSS

Additional CSS styles for this web part
Custom JavaScript

Custom JS code (has access to context, item, isArabic variables)
Social Features
Enable Likes

Enable Comments

Filter/Sorting Features
Enable Order By Field

No
Order By Field

Order Direction

Descending (Z → A)
Visibility
Show in mobile and email view

On
