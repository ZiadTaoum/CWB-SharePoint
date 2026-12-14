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

CustomID
Fetch Folder Files Mode

Date & Formatting
Date Format

DD MMM YYYY (25 Dec 2024)
Default Text for Empty Fields (English)
Not Listed
Text to display when a field is empty or null in English (e.g., 'N/A', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Default Text for Empty Fields (Arabic)
لا يوجد بيانات
Text to display when a field is empty or null in Arabic (e.g., 'لا يوجد بيانات', or leave empty to hide). This applies to all fields except date/time which return empty strings.
Templates & Styling
Details Template (HTML)
<div class="job-summary-card">
  <div class="job-summary-header">
ملخص الوظيفة  </div>

  <div class="job-summary-body">
    <div class="job-summary-row">
      <div class="job-summary-label">تاريخ الإغلاق</div>
      <div class="job-summary-value">{{ClosingDate|date:dd MMM yyyy}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">الموقع</div>
      <div class="job-summary-value">{{ArabicLocation}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">الفئة</div>
      <div class="job-summary-value">{{Category.ArabicTitle}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">القسم</div>
      <div class="job-summary-value">{{Department.ArabicTitle}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">المؤهلات</div>
      <div class="job-summary-value">{{Qualification.ArabicTitle}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">الجنسية</div>
      <div class="job-summary-value">{{Nationality.ArabicTitle}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">الدرجة</div>
      <div class="job-summary-value">{{Grade.Title}}</div>
    </div>

    <div class="job-summary-row">
      <div class="job-summary-label">التجربة</div>
      <div class="job-summary-value">{{Experience}}</div>
    </div>
  </div>
</div>
Date/Time Formatting: {{Date|date}}, {{Date|time}}, {{Date|date:dd MMMM yyyy}}, {{Date|time:h:mm tt}}, {{Date|datetime}}. Use {{FieldName}} for fields, {{#if Field}}...{{/if}} for conditions. Add {{socialComponent}} for likes/comments
No Item Found HTML
HTML to display when item is not found
Custom CSS
.job-summary-card{
  background:#fff;
  border-radius:12px;
  overflow:hidden;
  border:1px solid #E6EEF6;
}

.job-summary-header{
  background:#ECF2F5;
  padding:14px 20px 10px;
  font-weight:700;
  font-size:18px;
  color:#0B3A73;
}

.job-summary-body{
  padding:14px 20px 18px 20px;
}

.job-summary-row{
  padding:12px 0;
}

.job-summary-label{
  font-size:14px;
  font-weight:500;
  color:#7A8DA6;
  margin-bottom:0px;
}

.job-summary-value{
  font-size:14px;
  font-weight:500;
  color:#0B3A73;
  line-height:1.3;
}
Additional CSS styles for this web part