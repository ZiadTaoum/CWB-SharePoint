Items List

Vacancies
Site Root
/English/admin/ManageCareer
Site root path (e.g., "/English" or leave empty for current site)
User Lookup List

Evaluators
User Email Field (in User Lookup List)

Email (Email)
User Active Field (Optional)

is Active (isActive)
Assigned Items (Derived)
Show only items assigned to me (derive from assignments list)

Enabled
Assignments List

Evaluated Job
Assignments: Assignee Field (Lookup)

Evaluator ID (EvaluatorID) [Multi]
Assignments: Target Item Lookup Field

Job ID (JobID)
Closed Items: Hide Selectors (Optional)
Comma-separated CSS selectors to hide for closed items. Standard edit/delete are always handled.
Tabs Configuration
Custom Tabs (JSON)
[
  {
    "title": "Pending",
    "titleAr": "قيد الانتظار",
    "relatedList": "Evaluated Job",
    "relatedJoinField": "JobIDId",
    "relatedFilterField": "IsSubmitted",
    "relatedFilterOperator": "eq",
    "relatedFilterValue": false
  },
  {
    "title": "Completed",
    "titleAr": "مكتمل",
    "relatedList": "Evaluated Job",
    "relatedJoinField": "JobIDId",
    "relatedFilterField": "IsSubmitted",
    "relatedFilterOperator": "eq",
    "relatedFilterValue": true
  }
]
Define custom tabs without relying on list fields. Format: [{"title":"Pending","titleAr":"قيد الانتظار","filterField":"Status","filterValue":"Pending","filterOperator":"eq"}]. Leave empty to use field-based tabs below.



--------------------------------------------------------
--------------------------------------------------------


Evaluated Job List:

11	Ziad Job Title edit	Ziad	25	0	14	Muna Abedalaziz Yousef	Physician	40
this is mine and not appear.

12	Ziad Job Title edit 12	Muna	27	0	14	Muna Abedalaziz Yousef	Professional	17
this is not mine and appears

13	JobTitle2	Ziad	28	0	14	Muna Abedalaziz Yousef	Professional	0
this is mine and appear.