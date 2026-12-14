import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { SPFI } from '@pnp/sp';
import { getSP } from '../pnpjsConfig';
import { resolveApplicantNameId } from './ApplicantIdentity';

export interface IApplicantActionModalsHandle {
  openUpdateStatus: (employeeJobItemId: number) => void;
  openHistory: (employeeJobItemId: number) => void;
}

export interface IApplicantActionModalsProps {
  context: any;
  siteRoot?: string;
  itemsList: string | undefined;
  isArabic: boolean;
  selectedTabId: number | null;
  items: any[];
  allItems: any[];
  formatDateTimeUniversal: (raw: string) => { full: string };
  getEmployeeIdFromObj: (it: any) => any;
  getJobIdFromUrl: () => number | null;
  reloadItems: (tabId?: number) => Promise<void>;
}

type HistoryRow = { Id: number; UpdatedOn?: any; Status?: string; Remarks?: string; Comments?: string };

interface IApplicantActionModalsState {
  updateStatusOpen: boolean;
  updateStatusEmployeeJobId: number | null;
  updateStatusLoading: boolean;
  updateStatusSaving: boolean;
  updateStatusError: string | null;
  updateStatusChoices: string[];
  updateStatusSelected: string;
  updateStatusDropdownOpen: boolean;
  updateStatusAdminComments: string;
  updateStatusFieldInternalName: string | null;
  updateStatusAdminCommentsInternalName: string | null;

  historyOpen: boolean;
  historyEmployeeJobId: number | null;
  historyLoading: boolean;
  historyError: string | null;
  historyRows: HistoryRow[];
}

class ApplicantActionModalsInner extends React.Component<IApplicantActionModalsProps, IApplicantActionModalsState> {
  public state: IApplicantActionModalsState = {
    updateStatusOpen: false,
    updateStatusEmployeeJobId: null,
    updateStatusLoading: false,
    updateStatusSaving: false,
    updateStatusError: null,
    updateStatusChoices: [],
    updateStatusSelected: '',
    updateStatusDropdownOpen: false,
    updateStatusAdminComments: '',
    updateStatusFieldInternalName: null,
    updateStatusAdminCommentsInternalName: null,

    historyOpen: false,
    historyEmployeeJobId: null,
    historyLoading: false,
    historyError: null,
    historyRows: [],
  };

  public openUpdateStatus = async (employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        updateStatusOpen: true,
        updateStatusEmployeeJobId: employeeJobItemId,
        updateStatusLoading: true,
        updateStatusSaving: false,
        updateStatusError: null,
        updateStatusChoices: [],
        updateStatusSelected: '',
        updateStatusDropdownOpen: false,
        updateStatusAdminComments: '',
        updateStatusFieldInternalName: null,
        updateStatusAdminCommentsInternalName: null,
      },
      async () => {
        try {
          const itemsList = this.props.itemsList;
          if (!itemsList) {
            this.setState({ updateStatusError: 'Employee Job list is not configured', updateStatusLoading: false });
            return;
          }

          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const list = targetSP.web.lists.getByTitle(itemsList);

          const statusFieldTitle = 'Status';
          const adminCommentsFieldTitle = 'AdminComments';

          let statusFieldInternalName: string | null = null;
          let adminCommentsInternalName: string | null = null;
          let choices: string[] = [];

          try {
            const fi: any = await list.fields
              .getByInternalNameOrTitle(statusFieldTitle)
              .select('InternalName', 'Choices')();
            statusFieldInternalName = String(fi?.InternalName || '').trim() || statusFieldTitle;
            choices = (fi?.Choices || []) as string[];
          } catch {
          }

          try {
            const fi2: any = await list.fields
              .getByInternalNameOrTitle(adminCommentsFieldTitle)
              .select('InternalName')();
            adminCommentsInternalName = String(fi2?.InternalName || '').trim() || adminCommentsFieldTitle;
          } catch {
          }

          let currentStatus = '';
          let currentAdminComments = '';
          try {
            const item: any = await list.items.getById(employeeJobItemId).select('*')();
            const statusKey = statusFieldInternalName || statusFieldTitle;
            const commentsKey = adminCommentsInternalName || adminCommentsFieldTitle;
            currentStatus = String(item?.[statusKey] || '').trim();
            currentAdminComments = String(item?.[commentsKey] || '').trim();
          } catch {
          }

          const normalizedChoices = Array.isArray(choices) ? choices : [];
          const effectiveChoices = (
            currentStatus && !normalizedChoices.some((c) => String(c).trim() === currentStatus)
              ? [currentStatus, ...normalizedChoices]
              : normalizedChoices
          );

          const selected = currentStatus || (effectiveChoices.length > 0 ? String(effectiveChoices[0]) : '');

          this.setState({
            updateStatusChoices: effectiveChoices,
            updateStatusSelected: selected,
            updateStatusAdminComments: currentAdminComments,
            updateStatusFieldInternalName: statusFieldInternalName,
            updateStatusAdminCommentsInternalName: adminCommentsInternalName,
            updateStatusLoading: false,
          });
        } catch (e: any) {
          this.setState({ updateStatusError: String(e?.message || e), updateStatusLoading: false });
        }
      }
    );
  };

  public closeUpdateStatus = (): void => {
    this.setState({
      updateStatusOpen: false,
      updateStatusEmployeeJobId: null,
      updateStatusLoading: false,
      updateStatusSaving: false,
      updateStatusError: null,
      updateStatusChoices: [],
      updateStatusSelected: '',
      updateStatusDropdownOpen: false,
      updateStatusAdminComments: '',
    });
  };

  public submitUpdateStatus = async (): Promise<void> => {
    const employeeJobItemId = this.state.updateStatusEmployeeJobId;
    const itemsList = this.props.itemsList;
    if (!employeeJobItemId || !itemsList) return;

    const selectedStatus = String(this.state.updateStatusSelected || '').trim();
    const adminComments = String(this.state.updateStatusAdminComments || '').trim();
    if (!selectedStatus) {
      this.setState({ updateStatusError: this.props.isArabic ? 'يرجى اختيار الحالة' : 'Please select a status' });
      return;
    }
    if (!adminComments) {
      this.setState({ updateStatusError: this.props.isArabic ? 'يرجى إدخال التعليقات' : 'Please enter comments' });
      return;
    }

    this.setState({ updateStatusSaving: true, updateStatusError: null });

    try {
      const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
      const list = targetSP.web.lists.getByTitle(itemsList);

      const statusInternal = this.state.updateStatusFieldInternalName || 'Status';
      const adminCommentsInternal = this.state.updateStatusAdminCommentsInternalName || 'AdminComments';

      const updatePayload: any = {
        [statusInternal]: selectedStatus,
        [adminCommentsInternal]: adminComments,
      };

      await list.items.getById(employeeJobItemId).update(updatePayload);

      const jobIdText = (() => {
        const jobId = this.props.getJobIdFromUrl();
        return jobId !== null ? String(jobId) : null;
      })();

      if (jobIdText) {
        const now = new Date();
        const flowList = targetSP.web.lists.getByTitle('Application Flow');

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
          }
          return value;
        };

        let employeeIdForFlow: any = employeeJobItemId;
        try {
          const fromState = (this.props.allItems || this.props.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
          const extracted = this.props.getEmployeeIdFromObj(fromState);
          if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
            employeeIdForFlow = extracted;
          } else {
            const raw = await list.items.getById(employeeJobItemId).select('*')();
            const ex2 = this.props.getEmployeeIdFromObj(raw);
            if (ex2 !== null && ex2 !== undefined && String(ex2).trim() !== '') {
              employeeIdForFlow = ex2;
            }
          }
        } catch {
        }

        const flowEmployeeId = await coerceFlowFieldValue('EmployeeID', employeeIdForFlow);

        await flowList.items.add({
          Status: selectedStatus,
          UpdatedOn: now,
          Remarks: `The HR evaluator has changed the status to ${selectedStatus}`,
          Comments: adminComments,
          JobID: jobIdText,
          EmployeeID: flowEmployeeId,
        });
      }

      // ✅ LOG CAREER NOTIFICATION for status change
      try {
        // Get job title and applicant user ID from the Employee Job item
        const employeeJobItem = await list.items.getById(employeeJobItemId).select('*')();

        const applicantNameId = await resolveApplicantNameId(targetSP, itemsList, employeeJobItem);
        if (!applicantNameId) {
          // console.warn('[ApplicantActionModals] Could not resolve applicant userID.NameID', { employeeJobItemId });
        }
        const jobIdForNotif = Number(employeeJobItem?.JobIDId || employeeJobItem?.JobIdId || 0);

        const resolveApplicantEmail = (it: any): string => {
          const isProbablyMetadataUrl = (s: string): boolean => {
            const v = String(s || '').toLowerCase();
            return v.includes('/_api/$metadata') || v.includes('$metadata#') || v.includes('sp.listdata') || v.includes('@element');
          };

          const isEmail = (s: string): boolean => {
            const v = String(s || '').trim();
            if (!v) return false;
            if (isProbablyMetadataUrl(v)) return false;
            return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
          };

          try {
            const candidates = [
              it?.Email,
              it?.email,
              it?.UserEmail,
              it?.Useremail,
              it?.ApplicantEmail,
              it?.Applicantemail,
              it?.EmployeeEmail,
              it?.Employeeemail,
              it?.E_mail,
              it?.E_Mail,
              it?.EMail,
              it?.Eamil,
              it?.EmployeeID,
              it?.EmployeeId
            ];
            for (const v of candidates) {
              const s = String(v ?? '').trim();
              if (isEmail(s)) return s;
            }
            const values = Object.values(it || {});
            for (const v of values) {
              const s = String(v ?? '').trim();
              if (isEmail(s)) return s;
            }
          } catch {
          }
          return '';
        };
        const applicantEmail = resolveApplicantEmail(employeeJobItem);

        // Employee Job "Title" is often applicant name; fetch Vacancy title using the Job lookup id.
        let jobTitle = '';
        if (jobIdForNotif > 0) {
          try {
            const vacancy = await targetSP.web.lists.getByTitle('Vacancies').items.getById(jobIdForNotif).select('Title')();
            jobTitle = String((vacancy as any)?.Title || '').trim();
          } catch {
            // ignore; fallback below
          }
        }
        if (!jobTitle) {
          jobTitle = String(employeeJobItem?.Title || '').trim();
        }

        const userIdForNotif = applicantNameId || null;
        
        if (!jobTitle) {
          console.warn('[ApplicantActionModals] Skip notification: missing jobTitle', { employeeJobItemId });
        } else if (!applicantEmail && !userIdForNotif) {
          console.warn('[ApplicantActionModals] Skip notification: applicant NameID and email are missing', {
            employeeJobItemId,
            applicantEmail
          });
        } else {
          const buildNotificationMessage = (statusRaw: string, title: string): string => {
            const statusText = String(statusRaw || '').trim();
            const lower = statusText.toLowerCase();
            if (!statusText) return '';

            // Keep a few nice, user-friendly messages for common cases
            if (lower.includes('under review') || lower === 'reviewing') {
              return `Your application for the position of ${title} is currently under review.`;
            }
            if (lower.includes('under evaluation') || lower === 'evaluation' || lower.includes('evaluation')) {
              return `Your application for the position of ${title} is currently under evaluation.`;
            }
            if (lower.includes('shortlist') && !lower.includes('not')) {
              return `Your application for the position of ${title} has been shortlisted for an interview.`;
            }
            if (lower.includes('not shortlist')) {
              return `Your application for the position of ${title} was not shortlisted.`;
            }
            if (lower === 'selected') {
              return `Congratulations! You have been selected for the position of ${title}`;
            }
            if (lower.includes('not selected')) {
              return `Your application for the position of ${title} was not selected.`;
            }
            if (lower === 'accepted') {
              return `You have accepted the offer for the position of ${title}`;
            }
            if (lower === 'declined') {
              return `You have declined the offer for the position of ${title}`;
            }

            // Generic fallback: always notify using the real status text
            return `Your application for the position of ${title} status has been updated to: ${statusText}.`;
          };

          const notificationMessage = buildNotificationMessage(selectedStatus, jobTitle);
          
          if (notificationMessage) {
            // Import and call notification helper
            const { DynamicModalService } = await import('./DynamicModalService');
            const modalService = new DynamicModalService({
              context: this.props.context,
              siteRoot: this.props.siteRoot,
              itemsList: itemsList,
              isArabic: this.props.isArabic
            } as any);
            
            await (modalService as any).logCareerNotification(
              jobTitle,
              jobIdForNotif > 0 ? jobIdForNotif : null,
              userIdForNotif,
              notificationMessage,
              applicantEmail
            );
          } else {
            console.log('[ApplicantActionModals] Notification not generated for this status (no mapping)', {
              selectedStatus,
              jobTitle,
              employeeJobItemId
            });
          }
        }
      } catch (notifErr) {
        console.error('[ApplicantActionModals] Failed to log career notification for status update', notifErr);
      }

      this.setState({ updateStatusSaving: false });
      this.closeUpdateStatus();
      await this.props.reloadItems(this.props.selectedTabId || undefined);
    } catch (e: any) {
      // eslint-disable-next-line no-console
      console.error('[ApplicantActionModals] submitUpdateStatus failed', e);
      this.setState({ updateStatusError: String(e?.message || e), updateStatusSaving: false });
    }
  };

  public openHistory = async (employeeJobItemId: number): Promise<void> => {
    this.setState(
      {
        historyOpen: true,
        historyEmployeeJobId: employeeJobItemId,
        historyLoading: true,
        historyError: null,
        historyRows: [],
      },
      async () => {
        try {
          const targetSP: SPFI = getSP(this.props.context, this.props.siteRoot);
          const escapeOData = (s: string): string => String(s || '').replace(/'/g, "''");
          const flowList = targetSP.web.lists.getByTitle('Application Flow');

          const baseQuery = flowList.items
            .select('Id', 'UpdatedOn', 'Status', 'Remarks', 'Comments', 'EmployeeID', 'JobID')
            .orderBy('UpdatedOn', false);

          let employeeIdForFlow: string | number = employeeJobItemId;
          try {
            const fromState = (this.props.allItems || this.props.items || []).find((x: any) => Number(x?.Id) === employeeJobItemId);
            const extracted = this.props.getEmployeeIdFromObj(fromState);
            if (extracted !== null && extracted !== undefined && String(extracted).trim() !== '') {
              employeeIdForFlow = extracted;
            } else {
              const itemsList = this.props.itemsList;
              if (itemsList) {
                const fetched = await targetSP.web.lists.getByTitle(itemsList).items.getById(employeeJobItemId).select('*')();
                const ex2 = this.props.getEmployeeIdFromObj(fetched);
                if (ex2 !== null && ex2 !== undefined && String(ex2).trim() !== '') {
                  employeeIdForFlow = ex2;
                }
              }
            }
          } catch {
          }

          let rows: any[] = [];
          try {
            rows = await baseQuery.filter(`EmployeeID eq ${employeeIdForFlow}`)();
          } catch {
            rows = await baseQuery.filter(`EmployeeID eq '${escapeOData(String(employeeIdForFlow))}'`)();
          }

          this.setState({ historyRows: rows || [], historyLoading: false });
        } catch (e: any) {
          this.setState({ historyError: String(e?.message || e), historyLoading: false });
        }
      }
    );
  };

  public closeHistory = (): void => {
    this.setState({ historyOpen: false, historyEmployeeJobId: null, historyLoading: false, historyError: null, historyRows: [] });
  };

  private renderUpdateStatusModal = (): React.ReactNode => {
    if (!this.state.updateStatusOpen || !this.state.updateStatusEmployeeJobId) return null;

    const { updateStatusLoading, updateStatusSaving, updateStatusError, updateStatusChoices, updateStatusSelected, updateStatusDropdownOpen, updateStatusAdminComments } = this.state;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-update-status-modal"
        style={{
          position: 'fixed',
          zIndex: 10090,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        onClick={(e) => {
          if (e.target === e.currentTarget) this.closeUpdateStatus();
        }}
      >
        <style>{`
          .dynamiccrud-update-status-modal .custom-dropdown {
            position: relative;
            width: 100%;
            margin-top: .35rem;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__button {
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-sizing: border-box;
            width: 100%;
            min-height: 48px;
            padding: .75rem 1rem;
            color: #002F70;
            background: #fff;
            border: 1px solid #8099B2;
            border-radius: 12px;
            font-family: Dubai, Arial, sans-serif;
            font-size: 16px;
            line-height: 20px;
            text-align: start;
            cursor: pointer;
            transition: border-color .2s ease, box-shadow .2s ease;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__button:focus-visible {
            border-color: #4d7094;
            box-shadow: 0 0 0 .2rem rgba(77, 112, 148, .2);
            outline: none;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__button:disabled {
            cursor: default;
            opacity: .65;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__value {
            min-width: 0;
            overflow: hidden;
            text-overflow: ellipsis;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__arrow {
            display: inline-flex;
            flex: 0 0 auto;
            margin-inline-start: 1rem;
            transition: transform .2s ease;
          }
          .dynamiccrud-update-status-modal .custom-dropdown--open .custom-dropdown__arrow {
            transform: rotate(180deg);
          }
          .dynamiccrud-update-status-modal .custom-dropdown__menu {
            position: absolute;
            z-index: 20;
            top: calc(100% + 4px);
            inset-inline: 0;
            box-sizing: border-box;
            width: 100%;
            overflow: hidden;
            background: #fff;
            border: 1px solid #8099B2;
            border-radius: 8px;
            box-shadow: 0 5px 14px rgba(0, 47, 112, .14);
          }
          .dynamiccrud-update-status-modal .custom-dropdown__list {
            max-height: 220px;
            margin: 0;
            padding: 4px 0;
            overflow-y: auto;
            list-style: none;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__item {
            padding: .65rem 1rem;
            color: #002F70;
            font-family: Dubai, Arial, sans-serif;
            font-size: 16px;
            line-height: 20px;
            cursor: pointer;
          }
          .dynamiccrud-update-status-modal .custom-dropdown__item:hover,
          .dynamiccrud-update-status-modal .custom-dropdown__item--selected {
            background: #eef6fc;
          }
        `}</style>
        <div
          className="dynamiccrud-modal__content"
          style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '640px', padding: '16px' }}
          onClick={(e) => {
            if (!(e.target as HTMLElement).closest('.custom-dropdown')) {
              this.setState({ updateStatusDropdownOpen: false });
            }
          }}
        >
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.props.isArabic ? 'تحديث الحالة' : 'Update Status'}</h3>
            <button type="button" onClick={this.closeUpdateStatus} disabled={updateStatusSaving}>X</button>
          </div>

          {updateStatusLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.props.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {updateStatusError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{updateStatusError}</div>}

          {!updateStatusLoading && (
            <div className="dynamiccrud-modal__body" style={{ marginTop: '12px', display: 'grid', gap: '12px' }}>
              <div className="dynamiccrud-modal__field">
                <label style={{ display: 'block', marginBottom: '6px', fontWeight: 600 }}>
                  {this.props.isArabic ? 'الحالة' : 'Status'}
                </label>
                <div
                  className={`custom-dropdown ${updateStatusDropdownOpen ? 'custom-dropdown--open' : ''}`}
                  dir={this.props.isArabic ? 'rtl' : 'ltr'}
                >
                  <button
                    type="button"
                    className="custom-dropdown__button"
                    onClick={() => this.setState((prevState) => ({ updateStatusDropdownOpen: !prevState.updateStatusDropdownOpen }))}
                    disabled={updateStatusSaving}
                    aria-expanded={updateStatusDropdownOpen}
                    aria-haspopup="listbox"
                  >
                    <span className="custom-dropdown__value">{updateStatusSelected}</span>
                    <span className="custom-dropdown__arrow" aria-hidden="true">
                      <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                    </span>
                  </button>
                  {updateStatusDropdownOpen && (
                    <div className="custom-dropdown__menu">
                      <ul className="custom-dropdown__list" role="listbox">
                        {(updateStatusChoices || []).map((choice) => {
                          const isSelected = updateStatusSelected === choice;
                          return (
                            <li
                              key={choice}
                              className={`custom-dropdown__item ${isSelected ? 'custom-dropdown__item--selected' : ''}`}
                              onClick={() => this.setState({ updateStatusSelected: choice, updateStatusDropdownOpen: false })}
                              role="option"
                              aria-selected={isSelected}
                            >
                              {choice}
                            </li>
                          );
                        })}
                      </ul>
                    </div>
                  )}
                </div>
              </div>

              <div className="dynamiccrud-modal__field">
                <label style={{ display: 'block', marginBottom: '6px', fontWeight: 600 }}>
                  {this.props.isArabic ? 'ملاحظات المسؤول' : 'Admin Comments'}
                </label>
                <textarea
                  value={updateStatusAdminComments}
                  onChange={(e) => this.setState({ updateStatusAdminComments: (e.target as HTMLTextAreaElement).value, updateStatusError: null })}
                  rows={4}
                  style={{ width: '100%', padding: '8px', border: '1px solid #CCD6E0', borderRadius: '6px', resize: 'vertical' }}
                  disabled={updateStatusSaving}
                />
              </div>

              <div className="dynamiccrud-modal__actions" style={{ display: 'flex', justifyContent: 'flex-end', gap: '10px', marginTop: '4px' }}>
                <button type="button" className="btn btn-secondary dynamiccrud-btn dynamiccrud-btn--cancel dynamiccrud-modal__btn dynamiccrud-modal__btn--cancel" onClick={this.closeUpdateStatus} disabled={updateStatusSaving}>
                  {this.props.isArabic ? 'إلغاء' : 'Cancel'}
                </button>
                <button type="button" className="btn btn-primary dynamiccrud-btn dynamiccrud-btn--submit dynamiccrud-modal__btn dynamiccrud-modal__btn--submit" onClick={() => void this.submitUpdateStatus()} disabled={updateStatusSaving}>
                  {updateStatusSaving ? (this.props.isArabic ? 'جاري الحفظ...' : 'Saving...') : (this.props.isArabic ? 'حفظ' : 'Save')}
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  private renderHistoryModal = (): React.ReactNode => {
    if (!this.state.historyOpen || !this.state.historyEmployeeJobId) return null;

    const { historyLoading, historyError, historyRows } = this.state;

    const body = (
      <div
        className="dynamiccrud-modal dynamiccrud-history-modal"
        style={{
          position: 'fixed',
          zIndex: 10085,
          top: 0,
          left: 0,
          right: 0,
          bottom: 0,
          background: 'rgba(0,0,0,0.55)',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          padding: '20px',
        }}
        onClick={(e) => {
          if (e.target === e.currentTarget) this.closeHistory();
        }}
      >
        <div className="dynamiccrud-modal__content" style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '1100px', maxHeight: '80vh', overflow: 'auto', padding: '16px' }}>
          <div className="dynamiccrud-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
            <h3 style={{ margin: 0 }}>{this.props.isArabic ? 'السجل' : 'History'}</h3>
            <button type="button" onClick={this.closeHistory}>X</button>
          </div>

          {historyLoading && <div className="dynamiccrud-modal__loading" style={{ padding: '12px 0' }}>{this.props.isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
          {historyError && <div className="dynamiccrud-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{historyError}</div>}

          {!historyLoading && !historyError && (
            <table style={{ width: '100%', borderCollapse: 'collapse', marginTop: '12px' }}>
              <thead>
                <tr>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.props.isArabic ? 'التاريخ' : 'Date'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.props.isArabic ? 'الحالة' : 'Status'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.props.isArabic ? 'ملاحظات' : 'Remarks'}</th>
                  <th style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{this.props.isArabic ? 'تعليقات' : 'Comments'}</th>
                </tr>
              </thead>
              <tbody>
                {(historyRows || []).length === 0 ? (
                  <tr>
                    <td colSpan={4} style={{ padding: '10px' }}>{this.props.isArabic ? 'لا توجد بيانات' : 'No rows found'}</td>
                  </tr>
                ) : (
                  (historyRows || []).map((r) => (
                    <tr key={r.Id}>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{r.UpdatedOn ? this.props.formatDateTimeUniversal(String(r.UpdatedOn)).full : ''}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(r.Status || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).Remarks || '')}</td>
                      <td style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String((r as any).Comments || '')}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>
    );

    return ReactDOM.createPortal(body, document.body);
  };

  public render(): React.ReactNode {
    return (
      <>
        {this.renderUpdateStatusModal()}
        {this.renderHistoryModal()}
      </>
    );
  }
}

export const ApplicantActionModals = React.forwardRef<IApplicantActionModalsHandle, IApplicantActionModalsProps>((props, ref) => {
  const innerRef = React.useRef<ApplicantActionModalsInner | null>(null);

  React.useImperativeHandle(ref, () => ({
    openUpdateStatus: (id: number) => void innerRef.current?.openUpdateStatus(id),
    openHistory: (id: number) => void innerRef.current?.openHistory(id),
  }), []);

  return <ApplicantActionModalsInner ref={innerRef as any} {...props} />;
});
