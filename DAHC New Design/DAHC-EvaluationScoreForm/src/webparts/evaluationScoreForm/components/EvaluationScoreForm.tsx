import * as React from 'react';
import * as ReactDOM from 'react-dom';
import styles from './EvaluationScoreForm.module.scss';
import type { IEvaluationScoreFormProps } from './IEvaluationScoreFormProps';

import { Stack, Text, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

const SUBMIT_SUCCESS_STORAGE_KEY = 'EvaluationScoreForm_SubmitSuccessMessage';

type SubmitSuccessPayload = {
  message: string;
  jobId?: number;
};

interface IEvaluatedJobItem {
  Id: number;
  FormType: string;
  [key: string]: any;
}

const SCORE_LIMITS: Record<string, number> = {
  'Managerial': 60,
  'Professional': 35,
  'Physician': 50
};

const normalizeFormTypeKey = (raw: string): string => {
  const v = String(raw || '').trim();
  const lower = v.toLowerCase();
  if (lower === 'physicians' || lower === 'physician') return 'Physician';
  if (lower === 'managerial') return 'Managerial';
  if (lower === 'professional') return 'Professional';
  return v;
};

const getVacancyId = (item: any): number | null => {
  const jobId = item?.JobID;
  const candidates = [
    item?.JobIDId,
    typeof jobId === 'object' ? jobId?.Id ?? jobId?.ID : jobId
  ];

  for (const candidate of candidates) {
    const id = Number(candidate);
    if (Number.isFinite(id) && id > 0) return id;
  }

  return null;
};

type EvaluatedJobFieldMap = Record<string, string>; // friendly Title (e.g., BC1) -> EntityPropertyName

type ListFieldInfoMap = Record<string, { entity: string; type: string }>; // normalized title -> info

const normalizeSchemaTitleKey = (raw: string): string => {
  return String(raw || '')
    .replace(/\s+/g, '')
    .replace(/\u00a0/g, '')
    .trim()
    .toUpperCase();
};

const isAnswerKey = (k: string): boolean => {
  return /^(A\d+|BC\d+|TC\d+)$/i.test(String(k || '').trim());
};

const createFormSnapshot = (form: HTMLFormElement): string => {
  const controls = Array.from(form.elements).filter((element): element is HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement =>
    element instanceof HTMLInputElement
    || element instanceof HTMLSelectElement
    || element instanceof HTMLTextAreaElement
  );
  return JSON.stringify(controls.reduce((snapshot: Array<[number, string, string, string | boolean]>, control, index) => {
    if (control.disabled) return snapshot;
    const type = String(control.getAttribute('type') || control.tagName).toLowerCase();
    if (type === 'submit' || type === 'button' || type === 'reset') return snapshot;
    const value = control instanceof HTMLInputElement && (type === 'checkbox' || type === 'radio')
      ? control.checked
      : control.value;
    snapshot.push([index, control.name, type, value]);
    return snapshot;
  }, []));
};

const EvaluationScoreForm = (props: IEvaluationScoreFormProps): React.ReactElement<IEvaluationScoreFormProps> => {
  const {
    hasTeamsContext,
    headerHtml,
    bodyHtml,
    footerHtml,
    customCss,
    customJs,
    spHttpClient,
    siteUrl
  } = props;

  const params = React.useMemo(() => new URLSearchParams(window.location.search || ''), []);
  const formId = (params.get('FormID') || params.get('FormId') || '').trim();
  const evalId = (params.get('EvalID') || params.get('EvalId') || '').trim();
  
  const recordId = formId || evalId;
  const isReadOnlyMode = Boolean(formId);

  const [loading, setLoading] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [showSuccessDialog, setShowSuccessDialog] = React.useState<boolean>(false);
  const [successDialogMessage, setSuccessDialogMessage] = React.useState<string>('');
  const [successDialogJobId, setSuccessDialogJobId] = React.useState<number | null>(null);
  const [formData, setFormData] = React.useState<IEvaluatedJobItem | null>(null);
  const [formType, setFormType] = React.useState<string>('');
  const [formTypeKey, setFormTypeKey] = React.useState<string>('');
  const [localSubmitted, setLocalSubmitted] = React.useState<boolean>(false);
  const [hasUnsavedChanges, setHasUnsavedChanges] = React.useState<boolean>(false);

  const isReadOnly = isReadOnlyMode || localSubmitted;

  const rootRef = React.useRef<HTMLDivElement | null>(null);
  const headerHostRef = React.useRef<HTMLDivElement | null>(null);
  const bodyHostRef = React.useRef<HTMLDivElement | null>(null);
  const footerHostRef = React.useRef<HTMLDivElement | null>(null);
  const styleTagRef = React.useRef<HTMLStyleElement | null>(null);
  const evaluatedJobFieldMapRef = React.useRef<EvaluatedJobFieldMap | null>(null);
  const applicationFlowFieldMapRef = React.useRef<ListFieldInfoMap | null>(null);
  const employeeJobFieldMapRef = React.useRef<ListFieldInfoMap | null>(null);
  const initialFormSnapshotRef = React.useRef<string>('');

  const isVisibleInHost = React.useCallback((el: Element | null): boolean => {
    let cur: Element | null = el;
    while (cur && cur !== bodyHostRef.current) {
      if (cur instanceof HTMLElement) {
        const style = window.getComputedStyle(cur);
        if (style && style.display === 'none') return false;
      }
      cur = cur.parentElement;
    }
    return true;
  }, []);

  const getEvaluatedJobFieldMap = React.useCallback(async (): Promise<EvaluatedJobFieldMap> => {
    if (evaluatedJobFieldMapRef.current) return evaluatedJobFieldMapRef.current;
    if (!spHttpClient || !siteUrl) return {};

    const resp: SPHttpClientResponse = await spHttpClient.get(
      `${siteUrl}/_api/web/lists/getbytitle('Evaluated Job')/fields?$select=Title,InternalName,EntityPropertyName&$top=5000`,
      SPHttpClient.configurations.v1
    );

    if (!resp.ok) {
      console.warn('[EvaluationScoreForm] Failed to load Evaluated Job fields schema');
      evaluatedJobFieldMapRef.current = {};
      return {};
    }

    const json: any = await resp.json();
    const values: any[] = Array.isArray(json?.value) ? json.value : [];
    const map: EvaluatedJobFieldMap = {};

    values.forEach((f) => {
      const titleRaw = String(f?.Title || '').trim();
      const title = normalizeSchemaTitleKey(titleRaw);
      if (!title) return;
      const internal = String(f?.InternalName || '').trim();
      let entity = String(f?.EntityPropertyName || internal || '').trim();
      if (internal && entity === internal && internal.indexOf('_') === 0) {
        entity = `OData_${internal}`;
      }
      if (!entity) return;
      map[title] = entity;
      if (internal) {
        const internalKey = normalizeSchemaTitleKey(internal);
        if (!map[internalKey]) map[internalKey] = entity;
      }

      // Fallback mapping for environments where answer field Titles aren't their template names.
      const bcMatch = internal.match(/^_x0042_C(\d+)$/i);
      if (bcMatch) {
        const friendly = normalizeSchemaTitleKey(`BC${bcMatch[1]}`);
        if (!map[friendly]) map[friendly] = entity;
      }
      const answerMatch = internal.match(/^A(\d+)$/i) || internal.match(/^_x0041_(\d+)$/i);
      if (answerMatch) {
        const friendly = normalizeSchemaTitleKey(`A${answerMatch[1]}`);
        if (!map[friendly]) map[friendly] = entity;
      }
      const tcMatch = internal.match(/^_x0054_C(\d+)$/i);
      if (tcMatch) {
        const friendly = normalizeSchemaTitleKey(`TC${tcMatch[1]}`);
        if (!map[friendly]) map[friendly] = entity;
      }
    });

    evaluatedJobFieldMapRef.current = map;
    return map;
  }, [spHttpClient, siteUrl]);

  const getApplicationFlowFieldMap = React.useCallback(async (): Promise<ListFieldInfoMap> => {
    if (applicationFlowFieldMapRef.current) return applicationFlowFieldMapRef.current;
    if (!spHttpClient || !siteUrl) return {};

    const resp: SPHttpClientResponse = await spHttpClient.get(
      `${siteUrl}/_api/web/lists/getbytitle('Application Flow')/fields?$select=Title,InternalName,EntityPropertyName,TypeAsString&$top=5000`,
      SPHttpClient.configurations.v1
    );

    if (!resp.ok) {
      console.warn('[EvaluationScoreForm] Failed to load Application Flow fields schema');
      applicationFlowFieldMapRef.current = {};
      return {};
    }

    const json: any = await resp.json();
    const values: any[] = Array.isArray(json?.value) ? json.value : [];
    const map: ListFieldInfoMap = {};

    values.forEach((f) => {
      const titleRaw = String(f?.Title || '').trim();
      const title = normalizeSchemaTitleKey(titleRaw);
      if (!title) return;
      const internal = String(f?.InternalName || '').trim();
      let entity = String(f?.EntityPropertyName || internal || '').trim();
      if (internal && entity === internal && internal.indexOf('_') === 0) {
        entity = `OData_${internal}`;
      }
      const type = String(f?.TypeAsString || '').trim().toLowerCase();
      if (!entity) return;
      map[title] = { entity, type };
    });

    applicationFlowFieldMapRef.current = map;
    return map;
  }, [spHttpClient, siteUrl]);

  const getEmployeeJobFieldMap = React.useCallback(async (): Promise<ListFieldInfoMap> => {
    if (employeeJobFieldMapRef.current) return employeeJobFieldMapRef.current;
    if (!spHttpClient || !siteUrl) return {};

    const resp: SPHttpClientResponse = await spHttpClient.get(
      `${siteUrl}/_api/web/lists/getbytitle('Employee Job')/fields?$select=Title,InternalName,EntityPropertyName,TypeAsString&$top=5000`,
      SPHttpClient.configurations.v1
    );

    if (!resp.ok) {
      console.warn('[EvaluationScoreForm] Failed to load Employee Job fields schema');
      employeeJobFieldMapRef.current = {};
      return {};
    }

    const json: any = await resp.json();
    const values: any[] = Array.isArray(json?.value) ? json.value : [];
    const map: ListFieldInfoMap = {};

    values.forEach((f) => {
      const titleRaw = String(f?.Title || '').trim();
      const title = normalizeSchemaTitleKey(titleRaw);
      if (!title) return;
      const internal = String(f?.InternalName || '').trim();
      let entity = String(f?.EntityPropertyName || internal || '').trim();
      if (internal && entity === internal && internal.indexOf('_') === 0) {
        entity = `OData_${internal}`;
      }
      const type = String(f?.TypeAsString || '').trim().toLowerCase();
      if (!entity) return;
      map[title] = { entity, type };
    });

    employeeJobFieldMapRef.current = map;
    return map;
  }, [spHttpClient, siteUrl]);

  const toEvaluatedJobEntityPropertyName = React.useCallback((key: string, map: EvaluatedJobFieldMap): string => {
    const k = String(key || '').trim();
    const normalized = normalizeSchemaTitleKey(k);
    if (normalized && map[normalized]) return map[normalized];
    return k;
  }, []);

  const hydrateFriendlyAnswerFields = React.useCallback((data: Record<string, any>, map: EvaluatedJobFieldMap): void => {
    const hydrate = (friendly: string): void => {
      const currentValue = data[friendly];
      if (currentValue !== undefined && currentValue !== null && String(currentValue).trim() !== '') return;
      const entity = map[normalizeSchemaTitleKey(friendly)];
      if (!entity) return;
      if (data[entity] !== undefined) {
        data[friendly] = data[entity];
        return;
      }
      const internalKey = Object.keys(data).find((key) => map[normalizeSchemaTitleKey(key)] === entity);
      if (internalKey) data[friendly] = data[internalKey];
    };

    for (let i = 1; i <= 12; i += 1) {
      hydrate(`A${i}`);
      hydrate(`BC${i}`);
    }

    for (let i = 1; i <= 4; i += 1) {
      hydrate(`TC${i}`);
    }
  }, []);

  const computeTotalScore = React.useCallback((): number => {
    const host = bodyHostRef.current;
    if (!host) return 0;
    const fields = host.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>('input[name^="BC"], select[name^="BC"], textarea[name^="BC"]');
    let total = 0;
    const counted = new Set<string>();
    
    fields.forEach((f) => {
      // Skip hidden inputs that are just backing the button groups - they're handled separately
      if (f instanceof HTMLInputElement && f.type === 'hidden') {
        // For hidden inputs, check if parent container is visible
        const container = f.parentElement;
        if (!container || !isVisibleInHost(container)) return;
      } else {
        if (!isVisibleInHost(f)) return;
      }
      
      // In editable mode, disabled fields are usually hidden sections and should not be counted.
      // In read-only mode, visible fields are disabled too, so we still count them.
      if ((f as any).disabled && !isReadOnly) return;
      const name = String((f as any).name || '');
      if (!/^BC\d+$/.test(name)) return;
      
      // Skip if we've already counted this field name (handles duplicates across sections)
      if (counted.has(name)) return;
      
      const raw = (f as any).value;
      const n = parseFloat(String(raw));
      if (!isNaN(n)) {
        total += n;
        counted.add(name);
      }
    });
    return total;
  }, [isReadOnly, isVisibleInHost]);

  const updateScoreSummaryUi = React.useCallback((): void => {
    const host = bodyHostRef.current;
    if (!host) return;
    const total = computeTotalScore();
    const max = SCORE_LIMITS[formTypeKey] || SCORE_LIMITS[formType] || 0;
    const label = max ? `${total}/${max}` : String(total);
    const holders = host.querySelectorAll<HTMLElement>('[data-score-summary]');
    holders.forEach((el) => {
      el.textContent = label;
    });
  }, [computeTotalScore, formType, formTypeKey]);

  const loadFormData = React.useCallback(async (): Promise<void> => {
    if (!recordId || !spHttpClient || !siteUrl) return;

    setLoading(true);
    setError('');

    try {
      const fieldMap = await getEvaluatedJobFieldMap();
      const expand = ['JobTitle', 'EmployeeID'];
      const select = [
        '*',
        'JobTitle/Id',
        'JobTitle/Title',
        'EmployeeID/Id',
        'EmployeeID/Title',
        'EmployeeID/EmployeeID',
        'EmployeeID/EmployeeName'
      ];

      const response: SPHttpClientResponse = await spHttpClient.get(
        `${siteUrl}/_api/web/lists/getbytitle('Evaluated Job')/items(${recordId})?$select=${encodeURIComponent(select.join(','))}&$expand=${encodeURIComponent(expand.join(','))}`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`Failed to load form data: ${response.statusText}`);
      }

      const data: IEvaluatedJobItem = await response.json();

      hydrateFriendlyAnswerFields(data as any, fieldMap);

      const jobTitleVal = (data as any)?.JobTitle?.Title ?? (data as any)?.JobTitle?.JobTitle ?? (data as any)?.JobTitle;
      const employeeIdVal = (data as any)?.EmployeeID?.EmployeeID ?? (data as any)?.EmployeeID?.Title ?? (data as any)?.EmployeeID;
      const employeeNameVal = (data as any)?.EmployeeID?.EmployeeName ?? (data as any)?.EmployeeID?.Title;

      // Some environments have Vacancies.Title empty and the real job title is stored in a nested lookup (e.g. Vacancies.JobTitle).
      // If we didn't get a usable title from the initial expand, do a small secondary request to Vacancies.
      const resolvedJobTitleVal = await (async (): Promise<any> => {
        const base = jobTitleVal;
        if (base !== null && base !== undefined && String(base).trim() !== '') return base;

        const vacancyLookupId = Number((data as any)?.JobTitle?.Id);
        if (!Number.isFinite(vacancyLookupId) || vacancyLookupId <= 0) return base;

        try {
          // Try to expand a nested lookup called JobTitle on the Vacancies item (common naming in this solution).
          // If the field doesn't exist or isn't a lookup, SharePoint will throw and we'll just fall back.
          const vacResp: SPHttpClientResponse = await spHttpClient.get(
            `${siteUrl}/_api/web/lists/getbytitle('Vacancies')/items(${vacancyLookupId})?$select=Id,Title,JobTitle/Title&$expand=JobTitle`,
            SPHttpClient.configurations.v1
          );
          if (!vacResp.ok) return base;
          const vac: any = await vacResp.json();
          const nestedTitle = String(vac?.JobTitle?.Title || '').trim();
          if (nestedTitle) return nestedTitle;
          const title = String(vac?.Title || '').trim();
          if (title) return title;
          return base;
        } catch {
          return base;
        }
      })();

      (data as any).JobTitle = resolvedJobTitleVal ?? (data as any).JobTitle;
      (data as any).__VacancyId = getVacancyId(data);
      (data as any).EmployeeId = employeeIdVal ?? (data as any).EmployeeId;
      (data as any).EmployeeName = employeeNameVal ?? (data as any).EmployeeName;

      setFormData(data);
      const rawType = String(data.FormType || '').trim();
      setFormType(rawType);
      setFormTypeKey(normalizeFormTypeKey(rawType));
    } catch (err: any) {
      setError(err?.message || 'Failed to load form data');
      console.error('[EvaluationScoreForm] Load error:', err);
    } finally {
      setLoading(false);
    }
  }, [recordId, spHttpClient, siteUrl, getEvaluatedJobFieldMap, hydrateFriendlyAnswerFields]);

  React.useEffect(() => {
    void loadFormData();
  }, [loadFormData]);

  React.useEffect(() => {
    try {
      const raw = sessionStorage.getItem(SUBMIT_SUCCESS_STORAGE_KEY);
      if (!raw) return;
      const parsed = (() => {
        try {
          return JSON.parse(raw) as SubmitSuccessPayload;
        } catch {
          return { message: String(raw || '').trim() } as SubmitSuccessPayload;
        }
      })();

      const msg = String(parsed?.message || '').trim();
      if (msg) {
        setSuccessDialogMessage(msg);
        const jid = Number(parsed?.jobId);
        setSuccessDialogJobId(Number.isFinite(jid) && jid > 0 ? jid : null);
        setShowSuccessDialog(true);
      }
      sessionStorage.removeItem(SUBMIT_SUCCESS_STORAGE_KEY);
    } catch {
      // ignore
    }
  }, []);

  const getBackUrl = React.useCallback((jobId: number | null): string => {
    const base = String(siteUrl || '').replace(/\/$/, '');
    const url = `${base}/SitePages/EvaluationDetails.aspx`;
    if (jobId === null || jobId === undefined) return url;
    return `${url}?JobID=${encodeURIComponent(String(jobId))}`;
  }, [siteUrl]);

  const closeSuccessDialog = React.useCallback((): void => {
    setShowSuccessDialog(false);
  }, []);

  const goBackToEvaluationDetails = React.useCallback((): void => {
    const target = getBackUrl(successDialogJobId);
    window.location.href = target;
  }, [getBackUrl, successDialogJobId]);

  const saveFormData = React.useCallback(async (formValues: Record<string, string>, totalScore: number): Promise<void> => {
    if (!recordId || !spHttpClient || !siteUrl || isReadOnly) return;

    setLoading(true);
    setError('');
    setSuccessDialogMessage('');

    try {
      const fieldMap = await getEvaluatedJobFieldMap();
      const updateData: Record<string, any> = {};
      const missing: string[] = [];

      Object.keys(formValues).forEach((key) => {
        const trimmed = String(key || '').trim();
        const entityName = toEvaluatedJobEntityPropertyName(trimmed, fieldMap);
        if (isAnswerKey(trimmed) && entityName === trimmed) {
          missing.push(trimmed);
          return;
        }
        updateData[entityName] = formValues[key];
      });

      // On submit, mark as submitted.
      const isSubmittedEntity = toEvaluatedJobEntityPropertyName('IsSubmitted', fieldMap);
      updateData[isSubmittedEntity] = true;

      // Keep each evaluator's score on their own record; the details page computes the application average.
      const scoreEntity = toEvaluatedJobEntityPropertyName('Score', fieldMap);
      updateData[scoreEntity] = totalScore;

      if (missing.length) {
        console.warn(`[EvaluationScoreForm] Skipping unmapped fields: ${missing.join(', ')}`);
      }

      const response: SPHttpClientResponse = await spHttpClient.post(
        `${siteUrl}/_api/web/lists/getbytitle('Evaluated Job')/items(${recordId})`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': '',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify(updateData)
        }
      );

      if (!response.ok) {
        throw new Error(`Failed to save form data: ${response.statusText}`);
      }

      // Update related Employee Job status (best-effort).
      try {
        const map = await getEmployeeJobFieldMap();
        const normalize = (t: string): string => normalizeSchemaTitleKey(t);

        const statusInfo = map[normalize('EvaluatorStatus')] || map[normalize('Evaluator Status')];
        const employeeInfo = map[normalize('EmployeeID')] || map[normalize('Employee Id')] || map[normalize('Employee')];
        const jobInfo = map[normalize('JobID')] || map[normalize('Job Id')] || map[normalize('Job')] || map[normalize('JobTitle')] || map[normalize('Vacancy')];

        const jobLookupIdRaw = (formData as any)?.__VacancyId ?? getVacancyId(formData);
        const jobLookupId = Number(jobLookupIdRaw);
        const empTextRaw = (formData as any)?.EmployeeId ?? (formData as any)?.EmployeeID?.EmployeeID ?? (formData as any)?.EmployeeID?.Title ?? (formData as any)?.EmployeeID;
        const empText = String(empTextRaw ?? '').trim();

        const hasKeys = Number.isFinite(Number(jobLookupId)) && Number(jobLookupId) > 0 && empText !== '';
        if (!statusInfo || !hasKeys) {
          throw new Error('Missing required mapping or keys');
        }

        if (!employeeInfo || !jobInfo) {
          throw new Error('Missing Employee Job employee/job field mapping');
        }
        if (jobInfo.type.indexOf('lookup') < 0) {
          throw new Error('Employee Job JobID field is not a lookup; cannot safely filter by job lookup id');
        }

        // EmployeeID is a text field in this environment.
        const jobFilterField = `${jobInfo.entity}Id`;
        const employeeFilterField = employeeInfo.entity;
        const escapedEmp = empText.replace(/'/g, "''");

        const tryFilters: string[] = [
          `${jobFilterField} eq ${Number(jobLookupId)} and ${employeeFilterField} eq '${escapedEmp}'`
        ];

        const findEmployeeJobItem = async (): Promise<{ Id: number } | null> => {
          for (const filter of tryFilters) {
            try {
              const url = `${siteUrl}/_api/web/lists/getbytitle('Employee Job')/items?$select=Id&$filter=${encodeURIComponent(filter)}&$top=1`;
              const resp: SPHttpClientResponse = await spHttpClient.get(url, SPHttpClient.configurations.v1);
              if (!resp.ok) continue;
              const json: any = await resp.json();
              const items: any[] = Array.isArray(json?.value) ? json.value : [];
              const id = Number(items?.[0]?.Id);
              if (Number.isFinite(id) && id > 0) return { Id: id };
            } catch {
              // try next filter
            }
          }
          return null;
        };

        const target = await findEmployeeJobItem();
        if (!target) {
          throw new Error('Employee Job item not found');
        }

        const payload: Record<string, any> = {};
        payload[statusInfo.entity] = 'Completed';
        if (jobInfo && jobInfo.type.indexOf('lookup') >= 0) payload[`${jobInfo.entity}Id`] = Number(jobLookupId);

        const updResp: SPHttpClientResponse = await spHttpClient.post(
          `${siteUrl}/_api/web/lists/getbytitle('Employee Job')/items(${target.Id})`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-Type': 'application/json;odata=nometadata',
              'odata-version': '',
              'IF-MATCH': '*',
              'X-HTTP-Method': 'MERGE'
            },
            body: JSON.stringify(payload)
          }
        );

        if (!updResp.ok) {
          throw new Error(`Employee Job status update failed: ${updResp.statusText}`);
        }
      } catch (e: any) {
        console.warn('[EvaluationScoreForm] Failed to update Employee Job status', e?.message || e);
      }

      // Log completion to Application Flow.
      try {
        const flowMap = await getApplicationFlowFieldMap();
        const nowIso = new Date().toISOString();
        const normalize = (t: string): string => normalizeSchemaTitleKey(t);

        const statusInfo = flowMap[normalize('Status')];
        const remarksInfo = flowMap[normalize('Remarks')];
        const employeeInfo = flowMap[normalize('EmployeeID')];
        const jobInfo = flowMap[normalize('JobID')];
        const updatedOnInfo = flowMap[normalize('UpdatedOn')];
        const submittedByInfo = flowMap[normalize('SubmittedBy')] || flowMap[normalize('Evaluator')];

        const payload: Record<string, any> = {};
        if (statusInfo) payload[statusInfo.entity] = 'Completed';
        if (remarksInfo) {
          const currentUser = props.userDisplayName || 'Unknown User';
          payload[remarksInfo.entity] = `${currentUser} has completed the evaluation form`;
        }
        if (updatedOnInfo) payload[updatedOnInfo.entity] = nowIso;
        if (submittedByInfo) {
          payload[submittedByInfo.entity] = props.userDisplayName || 'Unknown User';
        }

        const empLookupId = (formData as any)?.EmployeeID?.Id ?? (formData as any)?.EmployeeIDId ?? (formData as any)?.EmployeeIDID ?? null;
        const jobLookupId = (formData as any)?.__VacancyId ?? getVacancyId(formData);

        if (employeeInfo) {
          if (employeeInfo.type.indexOf('lookup') >= 0 && empLookupId !== null && empLookupId !== undefined && empLookupId !== '') {
            payload[`${employeeInfo.entity}Id`] = Number(empLookupId);
          } else {
            const v = (formData as any)?.EmployeeId ?? empLookupId;
            payload[employeeInfo.entity] = v === null || v === undefined ? '' : String(v);
          }
        }

        if (jobInfo) {
          if (jobInfo.type.indexOf('lookup') >= 0 && Number.isFinite(jobLookupId) && jobLookupId > 0) {
            payload[`${jobInfo.entity}Id`] = jobLookupId;
          } else {
            const jt = (formData as any)?.JobTitle;
            const jobText = (() => {
              if (Number.isFinite(jobLookupId) && jobLookupId > 0) return String(jobLookupId);
              if (jt === null || jt === undefined) return '';
              if (typeof jt === 'object') {
                const anyJt: any = jt;
                const id = Number(anyJt?.Id ?? anyJt?.ID ?? null);
                if (Number.isFinite(id) && id > 0) return String(id);
                const title = anyJt?.Title;
                if (title !== null && title !== undefined && String(title).trim() !== '') return String(title);
                return '';
              }
              return String(jt);
            })();
            payload[jobInfo.entity] = jobText;
          }
        }

        await spHttpClient.post(
          `${siteUrl}/_api/web/lists/getbytitle('Application Flow')/items`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata',
              'Content-Type': 'application/json;odata=nometadata',
              'odata-version': ''
            },
            body: JSON.stringify(payload)
          }
        );
      } catch (e: any) {
        console.warn('[EvaluationScoreForm] Failed to log completion to Application Flow', e?.message || e);
      }

      const message = 'Form saved successfully!';
      const resolvedJobId = (formData as any)?.__VacancyId ?? getVacancyId(formData);

      if (!formId && evalId) {
        try {
          const payload: SubmitSuccessPayload = {
            message,
            jobId: resolvedJobId === null ? undefined : resolvedJobId
          };
          sessionStorage.setItem(SUBMIT_SUCCESS_STORAGE_KEY, JSON.stringify(payload));
        } catch {
          // ignore
        }

        // Do not show the popup before redirect; it will be displayed after reload (FormID mode).
        setLocalSubmitted(true);
        const url = new URL(window.location.href);
        url.searchParams.delete('EvalID');
        url.searchParams.delete('EvalId');
        url.searchParams.delete('FormID');
        url.searchParams.delete('FormId');
        url.searchParams.set('FormID', String(recordId));
        window.location.replace(url.toString());
        return;
      }

      // In FormID mode (or when there's no redirect), show the popup immediately.
      setSuccessDialogMessage(message);
      setSuccessDialogJobId(resolvedJobId);
      setShowSuccessDialog(true);
      setLocalSubmitted(true);

      await loadFormData();
    } catch (err: any) {
      setError(err?.message || 'Failed to save form data');
      console.error('[EvaluationScoreForm] Save error:', err);
    } finally {
      setLoading(false);
    }
  }, [recordId, spHttpClient, siteUrl, isReadOnly, loadFormData, formId, evalId, getEvaluatedJobFieldMap, getApplicationFlowFieldMap, getEmployeeJobFieldMap, toEvaluatedJobEntityPropertyName, formData]);

  React.useEffect(() => {
    const host = bodyHostRef.current;
    if (!host || !formData) return;

    const applyFormTypeFilter = (): void => {
      const key = formTypeKey || normalizeFormTypeKey(formType);
      if (!key) return;
      const typeClass = `question-type-${key.toLowerCase()}`;
      const all = host.querySelectorAll<HTMLElement>('[class*="question-type-"]');
      all.forEach((el: HTMLElement) => {
        const classList = (el.getAttribute('class') || '').split(/\s+/).filter(Boolean);
        const hasAnyType = classList.some((c: string) => c.indexOf('question-type-') === 0);
        if (!hasAnyType) return;
        const visible = classList.indexOf(typeClass) >= 0;
        el.style.display = visible ? '' : 'none';

        const fields = el.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>('input, select, textarea');
        fields.forEach((f) => {
          if (!visible) {
            f.setAttribute('disabled', 'true');
          } else {
            f.removeAttribute('disabled');
          }
        });
      });
    };

    const populateFormFields = (): void => {
      const form = host.querySelector<HTMLFormElement>('form');
      if (!form) return;

      const toDisplayText = (val: any): string => {
        if (val === undefined || val === null) return '';
        if (typeof val === 'object') {
          const anyVal: any = val;
          if (anyVal.Title !== undefined && anyVal.Title !== null) return String(anyVal.Title);
          if (anyVal.EmployeeName !== undefined && anyVal.EmployeeName !== null) return String(anyVal.EmployeeName);
          if (anyVal.JobTitle !== undefined && anyVal.JobTitle !== null) return String(anyVal.JobTitle);
          if (anyVal.Name !== undefined && anyVal.Name !== null) return String(anyVal.Name);
          if (anyVal.Id !== undefined && anyVal.Id !== null) return String(anyVal.Id);
          return '';
        }
        return String(val);
      };

      Object.keys(formData).forEach((key) => {
        if (key === 'Id' || key === 'FormType') return;
        
        // Use querySelectorAll to populate ALL occurrences of fields with the same name
        // (e.g., BC1 appears in Managerial, Professional, and Physician sections)
        const fields = form.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(
          `[name="${key}"]`
        );
        
        fields.forEach((field) => {
          if (field.type === 'checkbox') {
            (field as HTMLInputElement).checked = Boolean(formData[key]);
          } else if (field.type === 'radio') {
            if ((field as HTMLInputElement).value === String(formData[key])) {
              (field as HTMLInputElement).checked = true;
            }
          } else {
            const raw = (formData as any)[key];
            const hasValue = raw !== undefined && raw !== null && String(raw).trim() !== '';
            if (hasValue) {
              field.value = String(raw);
            } else if (isReadOnlyMode) {
              // In FormID (read-only) mode, keep old behavior: show blank if no saved value.
              field.value = '';
            }
          }
        });

        const spanEl = host.querySelector<HTMLElement>(`#${CSS.escape(String(key))}`);
        if (spanEl && spanEl.tagName.toLowerCase() === 'span') {
          const keyLower = String(key || '').toLowerCase();
          const rawVal = (formData as any)[key];
          // Some templates bind to JobTitleId (numeric) instead of JobTitle (text/lookup).
          // For display, always prefer the readable JobTitle.
          const displayVal = (keyLower === 'jobtitleid' || keyLower === 'jobtitleidid')
            ? ((formData as any)?.JobTitle ?? rawVal)
            : rawVal;
          spanEl.textContent = toDisplayText(displayVal);
        }
      });
    };

    const populateBindings = (): void => {
      const root = rootRef.current;
      if (!root) return;

      const toDisplayText = (val: any): string => {
        if (val === undefined || val === null) return '';
        if (typeof val === 'object') {
          const anyVal: any = val;
          if (anyVal.Title !== undefined && anyVal.Title !== null) return String(anyVal.Title);
          if (anyVal.EmployeeName !== undefined && anyVal.EmployeeName !== null) return String(anyVal.EmployeeName);
          if (anyVal.JobTitle !== undefined && anyVal.JobTitle !== null) return String(anyVal.JobTitle);
          if (anyVal.Name !== undefined && anyVal.Name !== null) return String(anyVal.Name);
          if (anyVal.Id !== undefined && anyVal.Id !== null) return String(anyVal.Id);
          return '';
        }
        return String(val);
      };

      const bindEls = root.querySelectorAll<HTMLElement>('[data-bind]');
      bindEls.forEach((el) => {
        const key = String(el.getAttribute('data-bind') || '').trim();
        if (!key) return;
        const keyLower = String(key || '').toLowerCase();
        const rawVal = (formData as any)[key];
        
        // Handle special cases for display
        let v = rawVal;
        
        // Some templates bind to JobTitleId (numeric) instead of JobTitle (text/lookup).
        // For display, always prefer the readable JobTitle.
        if (keyLower === 'jobtitleid' || keyLower === 'jobtitleidid') {
          v = (formData as any)?.JobTitle ?? rawVal;
        }
        
        // Handle EvaluationDate formatting
        if (keyLower === 'evaluationdate' && v) {
          try {
            const date = new Date(v);
            if (!isNaN(date.getTime())) {
              v = date.toLocaleDateString();
            }
          } catch {
            // Keep original value if parsing fails
          }
        }
        
        const text = toDisplayText(v);
        el.textContent = text.trim() === '' ? '-' : text;
      });
    };

    const applyFieldAvailability = (): void => {
      const map = evaluatedJobFieldMapRef.current || {};
      const hasBc11 = Boolean(map[normalizeSchemaTitleKey('BC11')]);
      if (!hasBc11) {
        const bc11Controls = host.querySelectorAll<HTMLSelectElement | HTMLInputElement | HTMLTextAreaElement>('[name="BC11"]');
        bc11Controls.forEach((el) => {
          el.setAttribute('disabled', 'true');
          el.removeAttribute('required');
          const tr = el.closest('tr') as HTMLElement | null;
          if (tr) tr.style.display = 'none';
        });
      }
    };

    const applyReadOnly = (): void => {
      const form = host.querySelector<HTMLFormElement>('form');
      if (!form) return;
      const fields = form.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>('input, select, textarea');
      fields.forEach((f) => {
        if (isReadOnly) {
          f.setAttribute('disabled', 'true');
        }
      });

      if (isReadOnlyMode) {
        const submitters = form.querySelectorAll<HTMLElement>('button[type="submit"], input[type="submit"], [data-submit], [data-action="submit"], [data-dynamic-crud-submit], [data-dynamic-crud-action="submit"]');
        submitters.forEach((el) => {
          (el as any).disabled = true;
          (el as any).style.display = 'none';
        });
      }
    };

    const syncScoreButtonSelection = (): void => {
      const groups = host.querySelectorAll<HTMLElement>('.score-button-group[data-score-field]');
      groups.forEach((group) => {
        const fieldName = String(group.getAttribute('data-score-field') || '').trim();
        if (!fieldName) return;
        const hiddenInput = group.parentElement?.querySelector<HTMLInputElement>(
          `input[name="${CSS.escape(fieldName)}"]`
        );
        if (!hiddenInput) return;
        const savedValue = String(hiddenInput.value || '');
        group.querySelectorAll<HTMLButtonElement>('.score-btn').forEach((button) => {
          const selected = String(button.getAttribute('data-value') || '') === savedValue && savedValue !== '';
          button.classList.toggle('selected', selected);
          button.setAttribute('aria-pressed', String(selected));
        });
      });
    };

    applyFormTypeFilter();
    applyFieldAvailability();
    populateFormFields();
    populateBindings();
    applyReadOnly();
    syncScoreButtonSelection();
    const form = host.querySelector<HTMLFormElement>('form');
    if (form) {
      initialFormSnapshotRef.current = createFormSnapshot(form);
      setHasUnsavedChanges(false);
    }
    updateScoreSummaryUi();

    const handleScoreButtonClick = (event: Event): void => {
      const target = event.target;
      if (!(target instanceof Element)) return;
      const button = target.closest<HTMLButtonElement>('.score-button-group .score-btn');
      if (!button || !host.contains(button) || button.disabled || isReadOnly) return;
      const group = button.closest<HTMLElement>('.score-button-group[data-score-field]');
      const fieldName = String(group?.getAttribute('data-score-field') || '').trim();
      const hiddenInput = group?.parentElement?.querySelector<HTMLInputElement>(
        `input[name="${CSS.escape(fieldName)}"]`
      );
      if (!group || !fieldName || !hiddenInput) return;

      const value = String(button.getAttribute('data-value') || '');
      group.querySelectorAll<HTMLButtonElement>('.score-btn').forEach((option) => {
        const selected = option === button;
        option.classList.toggle('selected', selected);
        option.setAttribute('aria-pressed', String(selected));
      });
      hiddenInput.value = value;
      hiddenInput.dispatchEvent(new Event('input', { bubbles: true }));
      hiddenInput.dispatchEvent(new Event('change', { bubbles: true }));
    };
    host.addEventListener('click', handleScoreButtonClick);

    const scoreButtonObserver = new MutationObserver(syncScoreButtonSelection);
    scoreButtonObserver.observe(host, { childList: true, subtree: true });

    return () => {
      host.removeEventListener('click', handleScoreButtonClick);
      scoreButtonObserver.disconnect();
    };
  }, [bodyHtml, isReadOnly, isReadOnlyMode, formData, formType, formTypeKey, updateScoreSummaryUi]);

  React.useEffect(() => {
    const host = bodyHostRef.current;
    if (!host) return;
    const handler = (): void => {
      updateScoreSummaryUi();
      const form = host.querySelector<HTMLFormElement>('form');
      if (!form || !initialFormSnapshotRef.current) return;
      setHasUnsavedChanges(createFormSnapshot(form) !== initialFormSnapshotRef.current);
    };
    host.addEventListener('change', handler, true);
    host.addEventListener('input', handler, true);
    return () => {
      host.removeEventListener('change', handler, true);
      host.removeEventListener('input', handler, true);
    };
  }, [updateScoreSummaryUi]);

  React.useEffect(() => {
    const host = bodyHostRef.current;
    if (!host) return;
    const submitters = host.querySelectorAll<HTMLElement>(
      'button[type="submit"], input[type="submit"], [data-submit], [data-action="submit"], [data-dynamic-crud-submit], [data-dynamic-crud-action="submit"]'
    );
    submitters.forEach((element) => {
      (element as HTMLButtonElement).disabled = isReadOnly || loading || !hasUnsavedChanges;
    });
  }, [bodyHtml, hasUnsavedChanges, isReadOnly, loading]);

  React.useEffect(() => {
    const host = bodyHostRef.current;
    if (!host) return;
    const form = host.querySelector<HTMLFormElement>('form');
    if (!form) return;

    const onSubmit = (e: Event): void => {
      e.preventDefault();
      if (isReadOnly || !hasUnsavedChanges) return;

      const valid = form.checkValidity();
      if (!valid) {
        form.reportValidity();
        return;
      }

      const hiddenSpanBacked = form.querySelectorAll<HTMLInputElement>('input[type="hidden"][data-span-id]');
      hiddenSpanBacked.forEach((input) => {
        const spanId = String(input.getAttribute('data-span-id') || '').trim();
        if (!spanId) return;
        const span = form.querySelector<HTMLElement>(`#${CSS.escape(spanId)}`);
        if (!span) return;
        input.value = String(span.textContent || '').trim();
      });

      const fd = new FormData(form);
      const submitted: Record<string, string> = {};
      let totalScore = 0;

      fd.forEach((value, key) => {
        submitted[key] = String(value);
        const numValue = parseFloat(String(value));
        if (!isNaN(numValue) && (key.match(/^BC\d+$/) || key.match(/^A\d+$/))) {
          totalScore += numValue;
        }
      });

      const maxScore = SCORE_LIMITS[formType] || 100;
      const maxScoreKeyed = SCORE_LIMITS[formTypeKey] || maxScore;
      if (totalScore > maxScoreKeyed) {
        alert(`Total score (${totalScore}) exceeds the maximum allowed score for ${formTypeKey || formType} (${maxScoreKeyed})`);
        return;
      }

      void saveFormData(submitted, totalScore);
    };

    form.addEventListener('submit', onSubmit);
    return () => {
      form.removeEventListener('submit', onSubmit);
    };
  }, [hasUnsavedChanges, isReadOnly, formType, saveFormData]);

  React.useEffect(() => {
    const root = rootRef.current;
    if (!root) return;
    const cssText = String(customCss || '').trim();
    if (!cssText) {
      const styleEl = styleTagRef.current;
      if (styleEl && styleEl.parentElement) styleEl.parentElement.removeChild(styleEl);
      styleTagRef.current = null;
      return;
    }

    const styleEl = styleTagRef.current || document.createElement('style');
    styleEl.type = 'text/css';
    styleEl.textContent = cssText;
    if (!styleTagRef.current) {
      root.appendChild(styleEl);
      styleTagRef.current = styleEl;
    }
  }, [customCss]);

  React.useEffect(() => {
    const root = rootRef.current;
    const jsText = String(customJs || '').trim();
    if (!root || !jsText) return;
    try {
      const fn = new Function('root', 'params', 'recordId', 'isReadOnly', 'formType', 'formData', jsText) as (...args: any[]) => any;
      fn(root, params, recordId, isReadOnly, formType, formData);
    } catch (e: any) {
      console.error('[EvaluationScoreForm] customJs error', e?.message);
    }
  }, [customJs, isReadOnly, params, recordId, formType, formData]);

  React.useEffect(() => {
    const root = rootRef.current;
    if (!root) return;

    const host = bodyHostRef.current;
    if (!host) return;

    const controls = host.querySelectorAll<HTMLElement>('select, input, textarea');
    controls.forEach((el) => {
      el.classList.add('evalscoreform__control');

      const tag = el.tagName.toLowerCase();
      if (tag === 'select') {
        el.classList.add('evalscoreform__select');
        el.classList.add('form-control');
      } else if (tag === 'textarea') {
        el.classList.add('evalscoreform__textarea');
        el.classList.add('form-control');
      } else if (tag === 'input') {
        const t = String((el as HTMLInputElement).type || '').toLowerCase();
        if (t !== 'checkbox' && t !== 'radio' && t !== 'range' && t !== 'file') {
          el.classList.add('evalscoreform__input');
          el.classList.add('form-control');
        }
      }
    });
  }, [bodyHtml, formData, isReadOnly]);

  const hasHeaderTemplate = Boolean(headerHtml && String(headerHtml).trim());
  const templateBody = String(bodyHtml || '').trim();
  const hasBodyTemplate = Boolean(templateBody);
  const hasFooterTemplate = Boolean(footerHtml && String(footerHtml).trim());

  return (
    <section ref={rootRef} className={`${styles.evaluationScoreForm} ${hasTeamsContext ? styles.teams : ''} evalscoreform`}>
      <Stack tokens={{ childrenGap: 12 }}>
        {showSuccessDialog ? ReactDOM.createPortal(
          <div
            className="evalscoreform__success-overlay"
            style={{
              position: 'fixed',
              inset: 0,
              background: 'rgba(0,0,0,0.4)',
              zIndex: 10000,
              display: 'flex',
              justifyContent: 'center',
              alignItems: 'center',
              padding: 16
            }}
            role="dialog"
            aria-modal="true"
          >
            <div
              className="evalscoreform__success-dialog"
              style={{
                width: 560,
                maxWidth: '95vw',
                background: '#fff',
                borderRadius: 20,
                overflow: 'hidden'
              }}
            >
              <div className="evalscoreform__success-dialog-close-row" style={{ display: 'flex', justifyContent: 'flex-end', padding: '12px 12px 0 12px' }}>
                <button
                  type="button"
                  onClick={closeSuccessDialog}
                  className="evalscoreform__success-dialog-close"
                  style={{
                    background: 'rgba(229, 235, 240, 1)',
                    borderRadius: '999px',
                    height: 28,
                    width: 28,
                    border: 'none',
                    cursor: 'pointer',
                    color: 'rgba(0, 47, 112, 1)',
                    fontSize: 18,
                    lineHeight: '28px'
                  }}
                  aria-label="Close"
                >
                  ×
                </button>
              </div>

              <div className="evalscoreform__success-dialog-body" style={{ textAlign: 'center', padding: '12px 24px 24px 24px' }}>
                <svg width="86" height="86" viewBox="0 0 86 86" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <g opacity="0.3">
                    <rect x="10.2857" y="10.2859" width="64.8571" height="64.8571" rx="32.4286" stroke="#32AFFC" strokeWidth="2" />
                  </g>
                  <g opacity="0.1">
                    <rect x="1" y="1" width="83.4286" height="83.4286" rx="41.7143" stroke="#32AFFC" strokeWidth="2" />
                  </g>
                  <path
                    d="M32.9643 42.7143L39.4643 49.2143L52.4643 36.2143M64.3809 42.7143C64.3809 54.6804 54.6804 64.3809 42.7143 64.3809C30.7481 64.3809 21.0476 54.6804 21.0476 42.7143C21.0476 30.7481 30.7481 21.0476 42.7143 21.0476C54.6804 21.0476 64.3809 30.7481 64.3809 42.7143Z"
                    stroke="#32AFFC" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"
                  />
                </svg>

                <div className="evalscoreform__success-title" style={{ marginTop: 8, fontSize: 22, fontWeight: 700, color: '#002F70' }}>
                  successfully Sent
                </div>
                <p className="evalscoreform__success-message" style={{ margin: '6px 0 0 0', fontSize: 16, color: '#1A4775', fontWeight: 400 }}>
                  {successDialogMessage}
                </p>

                <div className="evalscoreform__success-actions" style={{ marginTop: 18, display: 'flex', gap: 10, justifyContent: 'center', flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    onClick={goBackToEvaluationDetails}
                    className="evalscoreform__success-action evalscoreform__success-action--back"
                    style={{
                      height: 34,
                      padding: '0 14px',
                      borderRadius: 999,
                      border: '1px solid #002F70',
                      background: '#fff',
                      cursor: 'pointer',
                      color: '#002F70',
                      fontSize: 13,
                      fontWeight: 600
                    }}
                  >
                    Back
                  </button>

                  <button
                    type="button"
                    onClick={closeSuccessDialog}
                    className="evalscoreform__success-action evalscoreform__success-action--done"
                    style={{
                      height: 34,
                      padding: '0 18px',
                      borderRadius: 999,
                      border: '1px solid #002F70',
                      background: '#fff',
                      cursor: 'pointer',
                      color: '#002F70',
                      fontSize: 13,
                      fontWeight: 600
                    }}
                  >
                    Done
                  </button>
                </div>
              </div>
            </div>
          </div>,
          document.body
        ) : null}

        {error ? (
          <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>
            {error}
          </MessageBar>
        ) : null}

        {loading ? (
          <Spinner size={SpinnerSize.large} label="Loading form data..." />
        ) : null}

        {!loading && !recordId ? (
          <MessageBar messageBarType={MessageBarType.warning}>
            No FormID or EvalID provided in URL parameters.
          </MessageBar>
        ) : null}

        {hasHeaderTemplate ? (
          <div className="evalscoreform__header" ref={headerHostRef} dangerouslySetInnerHTML={{ __html: String(headerHtml) }} />
        ) : null}

        {hasBodyTemplate ? (
          <div className="evalscoreform__body" ref={bodyHostRef} dangerouslySetInnerHTML={{ __html: String(templateBody) }} />
        ) : (
          <Text>No form body HTML configured.</Text>
        )}

        {hasFooterTemplate ? (
          <div className="evalscoreform__footer" ref={footerHostRef} dangerouslySetInnerHTML={{ __html: String(footerHtml) }} />
        ) : null}

      </Stack>
    </section>
  );
};

export default EvaluationScoreForm;
