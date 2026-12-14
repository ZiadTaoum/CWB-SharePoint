import { SPFI } from "@pnp/sp";

export type AssignmentRole = 'HiringManager' | 'Evaluator' | 'Approver';

export interface ISelectedPerson {
  Id: number;
  Title?: string;
  Email?: string;
}

export interface IAssignmentInput {
  employeeJobListTitle: string;
  employeeJobItemIds: number[];
  employeeIdByEmployeeJobItemId?: { [employeeJobItemId: number]: string | number };
  role: AssignmentRole;
  selectedPeople: ISelectedPerson[];
  jobIdText: string | null;
}

export class ApplicantAssignmentService {
  private static toStartNodeMismatchMessage(err: any): string {
    try {
      const raw = err?.message || err?.toString?.() || '';
      return String(raw);
    } catch {
      return '';
    }
  }

  private static isStartNodeMismatchError(err: any): boolean {
    const msg = this.toStartNodeMismatchMessage(err).toLowerCase();
    return msg.includes('startobject') && msg.includes('startarray');
  }

  private static multiValue(ids: number[], useResultsWrapper: boolean): any {
    const safe = Array.from(new Set((ids || []).filter((n) => Number.isFinite(n) && n > 0)));
    return useResultsWrapper ? { results: safe } : safe;
  }

  private static extractIds(val: any): number[] {
    if (val === null || val === undefined) return [];
    if (typeof val === 'number') {
      return Number.isFinite(val) && val > 0 ? [val] : [];
    }
    if (typeof val === 'string') {
      return val
        .split(/[;,]/)
        .map((s) => Number(s.trim()))
        .filter((n) => Number.isFinite(n) && n > 0);
    }
    if (Array.isArray(val)) {
      const res: number[] = [];
      val.forEach((v) => {
        if (typeof v === 'number' && Number.isFinite(v) && v > 0) {
          res.push(v);
        } else if (typeof v === 'string') {
          const n = Number(v.trim());
          if (Number.isFinite(n) && n > 0) res.push(n);
        } else if (v && typeof v === 'object') {
          const id = Number(v.Id ?? v.ID ?? v.lookupId);
          if (Number.isFinite(id) && id > 0) res.push(id);
        }
      });
      return res;
    }
    if (typeof val === 'object') {
      if (Array.isArray(val.results)) {
        return this.extractIds(val.results);
      }
      const id = Number(val.Id ?? val.ID ?? val.lookupId);
      if (Number.isFinite(id) && id > 0) {
        return [id];
      }
    }
    return [];
  }

  private static getRoleFieldNames(role: AssignmentRole): { assigneeField: string; statusField: string; remarksPrefix: string } {
    if (role === 'HiringManager') {
      return {
        assigneeField: 'HiringManager',
        statusField: 'HiringManagerStatus',
        remarksPrefix: 'The application has been assigned to hiring manager',
      };
    }
    if (role === 'Evaluator') {
      return {
        // Employee Job list may not contain an evaluator field; evaluator assignment is tracked
        // in Application Flow and Evaluated Job only.
        assigneeField: '',
        statusField: '',
        remarksPrefix: 'The application has been assigned to evaluator',
      };
    }
    return {
      assigneeField: 'Approver',
      statusField: 'ApproverStatus',
      remarksPrefix: 'The application has been assigned to approver',
    };
  }

  private static async buildAssigneeUpdatePayload(
    sp: SPFI,
    employeeJobListTitle: string,
    assigneeField: string,
    selectedPeople: ISelectedPerson[],
    useResultsWrapperForMulti: boolean = false
  ): Promise<any> {
    const list = sp.web.lists.getByTitle(employeeJobListTitle);

    const person = (selectedPeople || []).find(p => p && Number.isFinite(p.Id));
    if (!person) {
      throw new Error('No selected person');
    }

    let fieldInfo: any = null;
    try {
      fieldInfo = await list.fields.getByInternalNameOrTitle(assigneeField)
        .select('InternalName', 'TypeAsString', 'FieldTypeKind', 'AllowMultipleValues')();
    } catch {
      // Fallback
    }

    const fieldInternalName = String(fieldInfo?.InternalName || '').trim() || assigneeField;
    const assigneeText = String(person.Title || '').trim();
    const typeAsString = String(fieldInfo?.TypeAsString || '').toLowerCase();
    const allowMulti = !!fieldInfo?.AllowMultipleValues || typeAsString === 'lookupmulti' || typeAsString === 'usermulti';

    // Text-like fields
    if (!fieldInfo || typeAsString.includes('text') || typeAsString === 'note') {
      return { [fieldInternalName]: assigneeText };
    }

    // Lookup fields (Single person selected, but format as array if SharePoint column is still LookupMulti)
    if (typeAsString === 'lookup' || typeAsString === 'lookupmulti') {
      const idField = `${fieldInternalName}Id`;
      return {
        [idField]: allowMulti ? this.multiValue([person.Id], useResultsWrapperForMulti) : person.Id
      };
    }

    // Person fields (User/UserMulti)
    if (typeAsString === 'user' || typeAsString === 'usermulti') {
      let userId = person.Id;
      if (person.Email) {
        try {
          const ensured = await sp.web.ensureUser(person.Email);
          const ensuredAny = ensured as any;
          const resolvedId = ensuredAny?.Id ?? ensuredAny?.data?.Id;
          if (typeof resolvedId === 'number') userId = resolvedId;
        } catch {
          // ignore
        }
      }
      const idField = `${fieldInternalName}Id`;
      return {
        [idField]: allowMulti ? this.multiValue([userId], useResultsWrapperForMulti) : userId
      };
    }

    return { [fieldInternalName]: assigneeText };
  }

  private static isAssigneeAlreadyAssigned(currentItem: any, rawAssigneeField: string, targetPersonId: number, targetTitle: string): boolean {
    if (!currentItem) return false;

    const candidateKeys = [
      rawAssigneeField,
      `${rawAssigneeField}Id`,
      `${rawAssigneeField}_x003a_Id`,
      `${rawAssigneeField}StringId`
    ];

    const existingIds = new Set<number>();
    for (const key of candidateKeys) {
      const val = currentItem[key] ?? currentItem[key.toLowerCase()];
      this.extractIds(val).forEach((id) => existingIds.add(id));
    }

    if (existingIds.size === 1 && existingIds.has(targetPersonId)) {
      return true;
    }

    for (const key of candidateKeys) {
      const val = currentItem[key] ?? currentItem[key.toLowerCase()];
      if (val !== null && val !== undefined) {
        if (typeof val === 'object' && !Array.isArray(val)) {
          const title = String(val.Title ?? val.lookupValue ?? '').trim().toLowerCase();
          if (title && targetTitle && title === targetTitle.toLowerCase()) return true;
        } else if (typeof val === 'string') {
          const strVal = val.trim().toLowerCase();
          if (targetTitle && strVal === targetTitle.toLowerCase()) return true;
        }
      }
    }
    return false;
  }

  public static async assign(sp: SPFI, input: IAssignmentInput): Promise<void> {
    const { employeeJobListTitle, employeeJobItemIds, employeeIdByEmployeeJobItemId, role, selectedPeople, jobIdText } = input;

    const rawPeople = (selectedPeople || []).filter(p => p && (p.Title || p.Email || p.Id));
    if (rawPeople.length === 0) {
      throw new Error('No selected people');
    }

    // HiringManager and Approver only assign ONE person; Evaluator can assign multiple
    const people = (role === 'HiringManager' || role === 'Approver') ? [rawPeople[0]] : rawPeople;
    const person = people[0];

    const roleFields = this.getRoleFieldNames(role);
    const targetPersonId = Number(person.Id);
    const personTitle = String(person.Title || '').trim();

    // Track items where the assignment is completely unchanged so we skip Employee Job & Application Flow
    const unchangedEmployeeJobItemIds = new Set<number>();

    // =========================================================================
    // 1. HIRING MANAGER & APPROVER: Check & Update Employee Job List
    // =========================================================================
    if (role !== 'Evaluator') {
      const empList = sp.web.lists.getByTitle(employeeJobListTitle);
      const assigneePayload = await this.buildAssigneeUpdatePayload(sp, employeeJobListTitle, roleFields.assigneeField, [person], false);

      const currentItems = await Promise.all(
        (employeeJobItemIds || []).map(async (id) => {
          try {
            return await empList.items
              .getById(id)
              .select('*', `${roleFields.assigneeField}Id`, `${roleFields.assigneeField}/Id`, `${roleFields.assigneeField}/Title`)
              .expand(roleFields.assigneeField)();
          } catch {
            try {
              return await empList.items.getById(id).select('*')();
            } catch {
              return null;
            }
          }
        })
      );

      const idsToUpdate: number[] = [];
      (employeeJobItemIds || []).forEach((id, idx) => {
        const item = currentItems[idx];
        const alreadyAssigned = item ? this.isAssigneeAlreadyAssigned(item, roleFields.assigneeField, targetPersonId, personTitle) : false;
        if (alreadyAssigned) {
          unchangedEmployeeJobItemIds.add(id);
        } else {
          idsToUpdate.push(id);
        }
      });

      if (idsToUpdate.length > 0) {
        const runUpdate = async (useWrapper: boolean): Promise<void> => {
          const payload = useWrapper
            ? await this.buildAssigneeUpdatePayload(sp, employeeJobListTitle, roleFields.assigneeField, [person], true)
            : assigneePayload;

          const updateData: any = {
            ...payload,
            [roleFields.statusField]: 'Pending',
          };

          await Promise.all(
            idsToUpdate.map((id) => empList.items.getById(id).update(updateData))
          );
        };

        try {
          await runUpdate(false);
        } catch (e: any) {
          if (this.isStartNodeMismatchError(e)) {
            await runUpdate(true);
          } else {
            throw e;
          }
        }
      }
    }

    // =========================================================================
    // 2. EVALUATOR: Upsert Evaluated Job (Supports Multiple Evaluators & Applications)
    // =========================================================================
    if (role === 'Evaluator') {
      try {
        const evaluatedJobListTitle = 'Evaluated Job';
        const vacanciesListTitle = 'Vacancies';

        const evaluatedJobList = sp.web.lists.getByTitle(evaluatedJobListTitle);
        const employeeJobList = sp.web.lists.getByTitle(employeeJobListTitle);
        const vacanciesList = sp.web.lists.getByTitle(vacanciesListTitle);

        const resolveInternalName = async (list: any, titleOrInternal: string): Promise<string> => {
          try {
            const fi: any = await list.fields.getByInternalNameOrTitle(titleOrInternal).select('InternalName')();
            const n = String(fi?.InternalName || '').trim();
            return n || titleOrInternal;
          } catch {
            return titleOrInternal;
          }
        };

        const resolveAnyInternalName = async (list: any, candidates: string[]): Promise<string | null> => {
          for (const c of (candidates || [])) {
            const name = String(c || '').trim();
            if (!name) continue;
            try {
              const fi: any = await list.fields.getByInternalNameOrTitle(name).select('InternalName')();
              const n = String(fi?.InternalName || '').trim();
              return n || name;
            } catch {
              // keep trying
            }
          }
          return null;
        };

        const resolveAnyInternalNameByScan = async (list: any, candidates: string[]): Promise<string | null> => {
          try {
            const wanted = new Set((candidates || []).map((c) => String(c || '').trim().toLowerCase()).filter(Boolean));
            if (wanted.size === 0) return null;
            const fields: any[] = await list.fields.select('InternalName', 'Title').top(5000)();
            for (const f of (fields || [])) {
              const internal = String(f?.InternalName || '').trim();
              const title = String(f?.Title || '').trim();
              if (wanted.has(internal.toLowerCase()) || wanted.has(title.toLowerCase())) {
                return internal || title || null;
              }
            }
          } catch {
            // ignore
          }
          return null;
        };

        const jobLookupInternal = await resolveInternalName(evaluatedJobList, 'JobID');
        const jobTitleLookupInternal = await resolveInternalName(evaluatedJobList, 'JobTitle');
        let employeeLookupInternal = await resolveInternalName(evaluatedJobList, 'EmployeeID');
        const evaluatorLookupInternal = await resolveInternalName(evaluatedJobList, 'EvaluatorID');
        const isSubmittedInternal = await resolveInternalName(evaluatedJobList, 'IsSubmitted');
        const formTypeInternal = await resolveInternalName(evaluatedJobList, 'FormType');

        const jobLookupIdField = `${jobLookupInternal}Id`;
        const jobTitleLookupIdField = `${jobTitleLookupInternal}Id`;
        let employeeLookupIdField = `${employeeLookupInternal}Id`;
        const evaluatorLookupIdField = `${evaluatorLookupInternal}Id`;

        // Determine whether Evaluated Job.EmployeeID is lookup or text
        let evaluatedJobEmployeeIsLookup = false;
        let evaluatedJobEmployeeAllowMulti = false;
        let evaluatedJobEmployeeLookupListId: string | null = null;
        try {
          const fiEmp: any = await evaluatedJobList.fields.getByInternalNameOrTitle(employeeLookupInternal)
            .select('InternalName', 'TypeAsString', 'FieldTypeKind', 'LookupList', 'LookupField', 'AllowMultipleValues')();
          const realInternal = String(fiEmp?.InternalName || '').trim();
          if (realInternal) {
            employeeLookupInternal = realInternal;
          }
          const tEmp = String(fiEmp?.TypeAsString || '').toLowerCase();
          evaluatedJobEmployeeIsLookup = tEmp === 'lookup' || tEmp === 'lookupmulti' || Number(fiEmp?.FieldTypeKind) === 7 || Number(fiEmp?.FieldTypeKind) === 6;
          evaluatedJobEmployeeAllowMulti = !!fiEmp?.AllowMultipleValues || tEmp === 'lookupmulti';
          const ll = String(fiEmp?.LookupList || '').trim().replace(/^\{+|\}+$/g, '');
          evaluatedJobEmployeeLookupListId = ll ? ll : null;
        } catch {
          evaluatedJobEmployeeIsLookup = false;
          evaluatedJobEmployeeAllowMulti = false;
          evaluatedJobEmployeeLookupListId = null;
        }

        employeeLookupIdField = `${employeeLookupInternal}Id`;

        // Determine whether EvaluatorID is single or multi lookup
        let evaluatorAllowMulti = false;
        try {
          const fiEval: any = await evaluatedJobList.fields.getByInternalNameOrTitle(evaluatorLookupInternal)
            .select('TypeAsString', 'AllowMultipleValues')();
          const tEval = String(fiEval?.TypeAsString || '').toLowerCase();
          evaluatorAllowMulti = !!fiEval?.AllowMultipleValues || tEval === 'lookupmulti';
        } catch {
          evaluatorAllowMulti = false;
        }

        const evaluatorIds = Array.from(new Set((people || []).map(p => Number(p?.Id)).filter((n) => Number.isFinite(n) && n > 0)));

        const jobLookupIdFromUrl = jobIdText ? Number(jobIdText) : NaN;
        const jobLookupId = Number.isFinite(jobLookupIdFromUrl) && jobLookupIdFromUrl > 0 ? jobLookupIdFromUrl : null;

        // Resolve Vacancies.Evaluation -> FormType (supports text/choice/lookup)
        let formTypeValue: string = '';
        let jobTitleLookupId: number | null = null;
        if (jobLookupId) {
          try {
            const evalInternal = await resolveAnyInternalName(vacanciesList, ['Evaluation', 'EvaluationType', 'FormType', 'Form', 'EvaluationForm']);
            if (evalInternal) {
              let evalTypeAsString = '';
              try {
                const fiEval: any = await vacanciesList.fields.getByInternalNameOrTitle(evalInternal)
                  .select('TypeAsString')();
                evalTypeAsString = String(fiEval?.TypeAsString || '').toLowerCase();
              } catch {
                evalTypeAsString = '';
              }

              if (evalTypeAsString === 'lookup' || evalTypeAsString === 'lookupmulti') {
                const v: any = await vacanciesList.items.getById(jobLookupId)
                  .select('Title', `${evalInternal}/Title`, `${evalInternal}/Id`)
                  .expand(evalInternal)();
                const evalObj = v?.[evalInternal];
                if (Array.isArray(evalObj)) {
                  formTypeValue = String(evalObj?.[0]?.Title || '').trim();
                } else {
                  formTypeValue = String(evalObj?.Title || '').trim();
                }
              } else {
                const v: any = await vacanciesList.items.getById(jobLookupId)
                  .select('Title', evalInternal)();
                formTypeValue = String(v?.[evalInternal] || '').trim();
              }
            }
          } catch {
            // ignore
          }

          try {
            const vacJobTitleInternal = await resolveAnyInternalName(vacanciesList, ['JobTitle', 'JobTitleId', 'Job_x0020_Title']);
            if (vacJobTitleInternal) {
              const v: any = await vacanciesList.items.getById(jobLookupId)
                .select(`${vacJobTitleInternal}Id`)();
              const jtId = Number(v?.[`${vacJobTitleInternal}Id`]);
              if (Number.isFinite(jtId) && jtId > 0) {
                jobTitleLookupId = jtId;
              }
            }
          } catch {
            // ignore
          }
        }

        let evaluatorAnswerFields: Array<{ internal: string; entity: string }> | null = null;
        const getEvaluatorAnswerFields = async (): Promise<Array<{ internal: string; entity: string }>> => {
          if (evaluatorAnswerFields) return evaluatorAnswerFields;
          const fields: any[] = await evaluatedJobList.fields
            .select('Title', 'InternalName', 'EntityPropertyName')
            .top(5000)();
          evaluatorAnswerFields = fields
            .filter((field) => /^(A\d+|BC\d+|TC\d+|SCORE)$/i.test(String(field?.Title || '').replace(/\s+/g, '')))
            .map((field) => ({
              internal: String(field?.InternalName || '').trim(),
              entity: String(field?.EntityPropertyName || field?.InternalName || '').trim()
            }))
            .filter((field) => field.internal && field.entity);
          if (evaluatorAnswerFields.length === 0) {
            throw new Error('No evaluator answer fields were found to split shared evaluation records');
          }
          return evaluatorAnswerFields;
        };

        const employeeJobEmployeeInternal = await resolveAnyInternalName(employeeJobList, ['EmployeeID', 'EmployeeId', 'Employee', 'Applicant', 'ApplicantID', 'ApplicantId']);
        const employeeJobJobInternal = await resolveAnyInternalName(employeeJobList, ['JobID', 'JobId', 'Job', 'Vacancy', 'VacancyID', 'VacancyId']);

        if (employeeJobEmployeeInternal && employeeJobJobInternal) {
          const employeeJobEmployeeTextField = employeeJobEmployeeInternal;
          const employeeJobEmployeeIdField = `${employeeJobEmployeeInternal}Id`;
          const employeeJobJobIdField = `${employeeJobJobInternal}Id`;

          let employeeJobEmployeeIsLookup = false;
          try {
            const fiEmpJob: any = await employeeJobList.fields
              .getByInternalNameOrTitle(employeeJobEmployeeInternal)
              .select('TypeAsString', 'FieldTypeKind')();
            const t = String(fiEmpJob?.TypeAsString || '').toLowerCase();
            employeeJobEmployeeIsLookup =
              t === 'lookup' ||
              t === 'lookupmulti' ||
              t === 'user' ||
              t === 'usermulti' ||
              Number(fiEmpJob?.FieldTypeKind) === 7 ||
              Number(fiEmpJob?.FieldTypeKind) === 20;
          } catch {
            employeeJobEmployeeIsLookup = false;
          }

          const apps = await Promise.all(
            (employeeJobItemIds || []).map(async (employeeJobItemId: number) => {
              try {
                const selectFields = ['Id', employeeJobEmployeeTextField, employeeJobJobIdField];
                if (employeeJobEmployeeIsLookup) {
                  selectFields.push(employeeJobEmployeeIdField);
                }

                const r: any = await employeeJobList.items.getById(employeeJobItemId)
                  .select(...selectFields)();

                const employeeLookupIdFromEmployeeJob = Number(r?.[employeeJobEmployeeIdField]);
                return {
                  employeeJobItemId,
                  employeeText: String(r?.[employeeJobEmployeeTextField] || '').trim() || null,
                  employeeLookupIdFromEmployeeJob: Number.isFinite(employeeLookupIdFromEmployeeJob) && employeeLookupIdFromEmployeeJob > 0
                    ? employeeLookupIdFromEmployeeJob
                    : null,
                  jobLookupId: typeof r?.[employeeJobJobIdField] === 'number' ? Number(r[employeeJobJobIdField]) : jobLookupId,
                };
              } catch {
                return { employeeJobItemId, employeeText: null, employeeLookupIdFromEmployeeJob: null, jobLookupId };
              }
            })
          );

          const resolveEmployeeLookupId = async (employeeText: string): Promise<number | null> => {
            if (!employeeText || !evaluatedJobEmployeeLookupListId) return null;
            try {
              const lookupList = sp.web.lists.getById(evaluatedJobEmployeeLookupListId);
              const employeeIdCandidates = ['EmployeeID', 'EmployeeId', 'EmpID', 'EmpId'];
              const employeeIdInternal = await resolveAnyInternalNameByScan(lookupList, employeeIdCandidates);

              const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
              const q = lookupList.items.select('Id');

              let rows: any[] = [];
              if (employeeIdInternal) {
                try {
                  rows = await q.filter(`${employeeIdInternal} eq '${escapeOData(employeeText)}'`).top(1)();
                } catch {
                  rows = [];
                }
              }

              if (!rows || rows.length === 0) {
                try {
                  rows = await q.filter(`Title eq '${escapeOData(employeeText)}'`).top(1)();
                } catch {
                  rows = [];
                }
              }

              const n = Number(rows?.[0]?.Id);
              return (Number.isFinite(n) && n > 0) ? n : null;
            } catch {
              return null;
            }
          };

          for (const app of (apps || [])) {
            const jId = app?.jobLookupId;
            const employeeText = String(app?.employeeText || '').trim();
            const employeeLookupIdFromEmployeeJob = Number(app?.employeeLookupIdFromEmployeeJob);
            const hasEmployeeLookupIdFromEmployeeJob = Number.isFinite(employeeLookupIdFromEmployeeJob) && employeeLookupIdFromEmployeeJob > 0;
            const hasEmployeeIdentifier = !!employeeText || hasEmployeeLookupIdFromEmployeeJob;
            if (!(typeof jId === 'number' && jId > 0) || !hasEmployeeIdentifier) {
              continue;
            }

            let employeeLookupIdResolved: number | null = evaluatedJobEmployeeIsLookup
              ? (hasEmployeeLookupIdFromEmployeeJob
                ? employeeLookupIdFromEmployeeJob
                : await resolveEmployeeLookupId(employeeText))
              : null;

            if (evaluatedJobEmployeeIsLookup && !(typeof employeeLookupIdResolved === 'number' && employeeLookupIdResolved > 0)) {
              const parsedEmployeeId = parseInt(employeeText, 10);
              if (Number.isFinite(parsedEmployeeId) && parsedEmployeeId > 0) {
                employeeLookupIdResolved = parsedEmployeeId;
              }
            }

            if (evaluatedJobEmployeeIsLookup && !(typeof employeeLookupIdResolved === 'number' && employeeLookupIdResolved > 0)) {
              continue;
            }

            let existingRecords: any[] = [];
            try {
              const employeeFilter = evaluatedJobEmployeeIsLookup
                ? (evaluatedJobEmployeeAllowMulti
                  ? `${employeeLookupInternal}/any(x:x/Id eq ${employeeLookupIdResolved})`
                  : `${employeeLookupIdField} eq ${employeeLookupIdResolved}`)
                : `${employeeLookupInternal} eq '${String(employeeText).replace(/'/g, "''")}'`;
              const existingFilter = `${jobLookupIdField} eq ${jId} and ${employeeFilter}`;

              try {
                existingRecords = await evaluatedJobList.items
                  .select('*', evaluatorLookupIdField, `${evaluatorLookupInternal}/Id`)
                  .expand(evaluatorLookupInternal)
                  .filter(existingFilter)
                  .top(5000)();
              } catch {
                const fallbackSelect = ['*', evaluatorLookupIdField, `${evaluatorLookupInternal}/Id`];
                const fallbackExpand = [evaluatorLookupInternal];
                if (evaluatedJobEmployeeIsLookup) {
                  fallbackSelect.push(employeeLookupIdField, `${employeeLookupInternal}/Id`);
                  fallbackExpand.push(employeeLookupInternal);
                }
                const candidateRows: any[] = await evaluatedJobList.items
                  .select(...fallbackSelect)
                  .expand(...fallbackExpand)
                  .filter(`${jobLookupIdField} eq ${jId}`)
                  .top(5000)();
                const targetLookupId = Number(employeeLookupIdResolved);
                existingRecords = (candidateRows || []).filter((row: any) => {
                  if (!evaluatedJobEmployeeIsLookup) {
                    return String(row?.[employeeLookupInternal] || '').trim().toLowerCase() === employeeText.toLowerCase();
                  }
                  const rowEmployeeIds = Array.from(new Set([
                    ...this.extractIds(row?.[employeeLookupIdField]),
                    ...this.extractIds(row?.[employeeLookupInternal])
                  ]));
                  return rowEmployeeIds.indexOf(targetLookupId) >= 0;
                });
              }

            const getRecordEvaluatorIds = (row: any): number[] => Array.from(new Set([
              ...this.extractIds(row?.[evaluatorLookupIdField]),
              ...this.extractIds(row?.[evaluatorLookupInternal])
            ]));

            const orderedRecords = (existingRecords || []).slice().sort((a: any, b: any) => Number(a?.Id) - Number(b?.Id));
            const existingEvaluatorIds = new Set<number>();
            const evaluatorIdsByRecordId = new Map<number, number[]>();
            orderedRecords.forEach((row: any) => {
              const id = Number(row?.Id);
              const ids = getRecordEvaluatorIds(row);
              if (Number.isFinite(id) && id > 0) evaluatorIdsByRecordId.set(id, ids);
              ids.forEach((evaluatorId) => existingEvaluatorIds.add(evaluatorId));
            });

            const targetEvaluatorIds = Array.from(new Set(evaluatorIds)).sort((a, b) => a - b);
            const existingSortedIds = Array.from(existingEvaluatorIds).sort((a, b) => a - b);
            const assignmentsAreIndividualized = targetEvaluatorIds.every((evaluatorId) =>
              orderedRecords.filter((row: any) => {
                const ids = evaluatorIdsByRecordId.get(Number(row?.Id)) || [];
                return ids.length === 1 && ids[0] === evaluatorId;
              }).length === 1
            ) && orderedRecords.every((row: any) =>
              (evaluatorIdsByRecordId.get(Number(row?.Id)) || []).length <= 1
            );
            const isAssignmentUnchanged = assignmentsAreIndividualized
              && existingSortedIds.length === targetEvaluatorIds.length
              && existingSortedIds.every((id, index) => id === targetEvaluatorIds[index]);
            if (isAssignmentUnchanged) {
              unchangedEmployeeJobItemIds.add(app.employeeJobItemId);
            }

            const sharedSource = orderedRecords.find((row: any) => (evaluatorIdsByRecordId.get(Number(row?.Id)) || []).length > 1) || null;
            const answerFields = sharedSource ? await getEvaluatorAnswerFields() : [];
            const rowsByEvaluator = new Map<number, any>();
            orderedRecords.forEach((row: any) => {
              const ids = evaluatorIdsByRecordId.get(Number(row?.Id)) || [];
              if (ids.length === 1 && targetEvaluatorIds.indexOf(ids[0]) >= 0 && !rowsByEvaluator.has(ids[0])) {
                rowsByEvaluator.set(ids[0], row);
              }
            });

            const basePayload: any = {
              [jobLookupIdField]: jId,
              [jobTitleLookupIdField]: jobTitleLookupId || jId,
              [isSubmittedInternal]: false
            };
            if (evaluatedJobEmployeeIsLookup) {
              if (typeof employeeLookupIdResolved === 'number' && employeeLookupIdResolved > 0) {
                basePayload[employeeLookupIdField] = evaluatedJobEmployeeAllowMulti
                  ? this.multiValue([employeeLookupIdResolved], false)
                  : employeeLookupIdResolved;
              }
            } else {
              basePayload[employeeLookupInternal] = employeeText;
            }
            if (formTypeValue) basePayload[formTypeInternal] = formTypeValue;

            const evaluatorFieldValue = (evaluatorId: number): any => evaluatorAllowMulti
              ? this.multiValue([evaluatorId], false)
              : evaluatorId;

            const updateEvaluatorRow = async (rowId: number, evaluatorId: number, resetSubmitted: boolean): Promise<void> => {
              const update: any = {
                [evaluatorLookupIdField]: evaluatorFieldValue(evaluatorId)
              };
              if (resetSubmitted) update[isSubmittedInternal] = false;
              try {
                await evaluatedJobList.items.getById(rowId).update(update);
              } catch (e: any) {
                if (this.isStartNodeMismatchError(e) && evaluatorAllowMulti) {
                  await evaluatedJobList.items.getById(rowId).update({
                    ...update,
                    [evaluatorLookupIdField]: this.multiValue([evaluatorId], true)
                  });
                } else {
                  throw e;
                }
              }
            };

            const addEvaluatorRow = async (evaluatorId: number, copyAnswersFrom: any): Promise<void> => {
              const payload: any = {
                ...basePayload,
                [evaluatorLookupIdField]: evaluatorFieldValue(evaluatorId)
              };
              answerFields.forEach((field) => {
                const value = copyAnswersFrom?.[field.internal] !== undefined
                  ? copyAnswersFrom[field.internal]
                  : copyAnswersFrom?.[field.entity];
                if (value !== undefined) payload[field.internal] = value;
              });
              try {
                await evaluatedJobList.items.add(payload);
              } catch (e: any) {
                if (this.isStartNodeMismatchError(e) && evaluatorAllowMulti) {
                  await evaluatedJobList.items.add({
                    ...payload,
                    [evaluatorLookupIdField]: this.multiValue([evaluatorId], true)
                  });
                } else {
                  throw e;
                }
              }
            };

            const claimedRecordIds = new Set<number>();
            for (const evaluatorId of targetEvaluatorIds) {
              const existingForEvaluator = rowsByEvaluator.get(evaluatorId);
              if (existingForEvaluator) {
                claimedRecordIds.add(Number(existingForEvaluator.Id));
                continue;
              }

              const sharedForEvaluator = orderedRecords.find((row: any) => {
                const ids = evaluatorIdsByRecordId.get(Number(row?.Id)) || [];
                return ids.length > 1 && ids.indexOf(evaluatorId) >= 0;
              });
              if (sharedForEvaluator) {
                const sharedId = Number(sharedForEvaluator.Id);
                if (!claimedRecordIds.has(sharedId)) {
                  await updateEvaluatorRow(sharedId, evaluatorId, false);
                  claimedRecordIds.add(sharedId);
                } else {
                  await addEvaluatorRow(evaluatorId, sharedForEvaluator);
                }
                continue;
              }

              await addEvaluatorRow(evaluatorId, null);
            }

            for (const row of orderedRecords) {
              const rowId = Number(row?.Id);
              if (!Number.isFinite(rowId) || rowId <= 0 || claimedRecordIds.has(rowId)) continue;
              const ids = evaluatorIdsByRecordId.get(rowId) || [];
              if (ids.length === 0) continue;

              const clearValue = evaluatorAllowMulti ? this.multiValue([], false) : null;
              const clearPayload: any = {
                [evaluatorLookupIdField]: clearValue,
                [isSubmittedInternal]: false
              };
              try {
                await evaluatedJobList.items.getById(rowId).update(clearPayload);
              } catch (e: any) {
                if (this.isStartNodeMismatchError(e) && evaluatorAllowMulti) {
                  await evaluatedJobList.items.getById(rowId).update({
                    ...clearPayload,
                    [evaluatorLookupIdField]: this.multiValue([], true)
                  });
                } else {
                  throw e;
                }
              }
            }
          } catch (err: any) {
            console.warn('[ApplicantAssignmentService] Failed to upsert evaluator-specific Evaluated Job records:', err?.message || err);
          }
          }
        }
      } catch (e) {
        console.warn('[ApplicantAssignmentService] Evaluator upsert failed:', e);
      }

      // Update EvaluatorStatus = 'Pending' ONLY on Employee Job items whose Evaluator assignment actually changed
      const evaluatorIdsToUpdateStatus = (employeeJobItemIds || []).filter(
        (id) => !unchangedEmployeeJobItemIds.has(id)
      );

      if (evaluatorIdsToUpdateStatus.length > 0) {
        try {
          const list = sp.web.lists.getByTitle(employeeJobListTitle);
          const fi: any = await list.fields.getByInternalNameOrTitle('EvaluatorStatus').select('InternalName')();
          const statusInternal = String(fi?.InternalName || '').trim() || 'EvaluatorStatus';
          if (statusInternal) {
            await Promise.all(
              evaluatorIdsToUpdateStatus.map((id) => list.items.getById(id).update({ [statusInternal]: 'Pending' }))
            );
          }
        } catch {
          // ignore
        }
      }
    }

    // =========================================================================
    // 3. APPLICATION FLOW: Prevent duplicate records for same JobID + EmployeeID + Person
    // =========================================================================
    if (!jobIdText) return;

    const now = new Date();
    const flowList = sp.web.lists.getByTitle('Application Flow');
    const adds: Array<Promise<any>> = [];

    const coerceFlowFieldValue = async (fieldInternalName: string, value: any): Promise<any> => {
      try {
        const fi: any = await flowList.fields.getByInternalNameOrTitle(fieldInternalName)
          .select('TypeAsString', 'FieldTypeKind')();
        const typeAsString = String(fi?.TypeAsString || '').toLowerCase();

        if (typeAsString.includes('text') || typeAsString === 'note') {
          return value === null || value === undefined ? '' : String(value);
        }
        if (typeAsString === 'number' || typeAsString === 'integer' || typeAsString === 'currency') {
          const n = Number(value);
          return Number.isFinite(n) ? n : null;
        }
      } catch {
        // ignore
      }
      return value;
    };

    const employeeIdValue = await coerceFlowFieldValue('EmployeeID', (employeeJobItemIds || [])[0]);

    // Fetch existing Application Flow rows for this JobID so we never add the same assignment twice
    const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
    let existingFlowItems: any[] = [];
    try {
      existingFlowItems = await flowList.items
        .select('Id', 'JobID', 'EmployeeID', 'Remarks', 'Status', 'Comments')
        .filter(`JobID eq '${escapeOData(jobIdText)}'`)
        .top(5000)();
    } catch {
      try {
        const numJob = Number(jobIdText);
        if (Number.isFinite(numJob)) {
          existingFlowItems = await flowList.items
            .select('Id', 'JobID', 'EmployeeID', 'Remarks', 'Status', 'Comments')
            .filter(`JobID eq ${numJob}`)
            .top(5000)();
        }
      } catch {
        existingFlowItems = [];
      }
    }

    const targetJobId = String(jobIdText).trim().toLowerCase();

    (employeeJobItemIds || []).forEach((employeeJobItemId: number) => {
      // 1. If the Employee Job / Evaluated Job assignment was already identical, skip Application Flow
      if (unchangedEmployeeJobItemIds.has(employeeJobItemId)) {
        return;
      }

      const rawEmployeeId = employeeIdByEmployeeJobItemId && Object.prototype.hasOwnProperty.call(employeeIdByEmployeeJobItemId, employeeJobItemId)
        ? (employeeIdByEmployeeJobItemId as any)[employeeJobItemId]
        : employeeJobItemId;

      const normEmpId = String(rawEmployeeId || '').trim().toLowerCase();
      const normItemId = String(employeeJobItemId).trim().toLowerCase();

      people.forEach((p) => {
        const pTitle = String(p?.Title || '').trim();
        if (!pTitle) return;

        const expectedRemarks = `${roleFields.remarksPrefix} - ${pTitle}`;
        const expectedRemarksLower = expectedRemarks.toLowerCase();

        // 2. Also check Application Flow directly: if this exact (JobID + EmployeeID + Remarks) is already there, skip
        const alreadyExistsInFlow = (existingFlowItems || []).some((item) => {
          const itemJobId = String(item?.JobID ?? item?.JobId ?? '').trim().toLowerCase();
          if (itemJobId && targetJobId && itemJobId !== targetJobId) return false;

          const itemEmpId = String(item?.EmployeeID ?? item?.EmployeeId ?? '').trim().toLowerCase();
          const matchesEmp = (normEmpId && itemEmpId === normEmpId) || (normItemId && itemEmpId === normItemId);
          if (!matchesEmp) return false;

          const itemRemarks = String(item?.Remarks || '').trim().toLowerCase();
          return itemRemarks === expectedRemarksLower;
        });

        if (alreadyExistsInFlow) {
          return;
        }

        // Push to local cache so duplicates aren't added in the same batch
        existingFlowItems.push({
          JobID: jobIdText,
          EmployeeID: String(rawEmployeeId),
          Remarks: expectedRemarks,
          Status: 'Pending',
        });

        adds.push(
          flowList.items.add({
            Status: 'Pending',
            UpdatedOn: now,
            Remarks: expectedRemarks,
            Comments: '',
            JobID: jobIdText,
            EmployeeID: (typeof employeeIdValue === 'number' || typeof employeeIdValue === 'string')
              ? (typeof employeeIdValue === 'number' ? Number(rawEmployeeId) : String(rawEmployeeId))
              : String(rawEmployeeId),
          })
        );
      });
    });

    if (adds.length > 0) {
      await Promise.all(adds);
    }
  }
}