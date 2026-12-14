import * as React from 'react';
import * as ReactDOM from 'react-dom';

export interface IAvgScoreDetailsRow {
  Id: number;
  __rowKey?: string;
  EmployeeName?: string;
  EvaluatorName?: string;
  Department?: string;
  Score?: number;
  CanRevoke?: boolean;
  IsSubmitted?: boolean;
  __source?: 'EmployeeJob' | 'EvaluatedJob';
  __employeeJobItemId?: number;
  __jobId?: number;
  __employeeId?: string;
}

export interface IAverageScoreDetailsModalProps {
  isOpen: boolean;
  isArabic: boolean;
  loading: boolean;
  error: string | null;
  rows: IAvgScoreDetailsRow[];
  averageText: string;
  onClose: () => void;
  onRevoke: (evaluatedJobItemId: number) => void;
  onDetails: (evaluatedJobItemId: number) => void;
}

export default function AverageScoreDetailsModal(props: IAverageScoreDetailsModalProps): React.ReactElement | null {
  const { isOpen, isArabic, loading, error, rows, averageText, onClose, onRevoke, onDetails } = props;
  if (!isOpen) return null;

  const denominator = String(averageText || '0/60').split('/')[1] || '60';

  const body = (
    <div
      className="dynamiccrud-modal dynamiccrud-average-score-details-modal"
      style={{
        position: 'fixed',
        zIndex: 10086,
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
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className="dynamiccrud-modal__content dynamiccrud-average-score-details-modal__content"
        style={{ background: '#fff', borderRadius: '8px', width: '100%', maxWidth: '1100px', maxHeight: '80vh', overflow: 'auto', padding: '16px' }}
      >
        <div className="dynamiccrud-modal__header dynamiccrud-average-score-details-modal__header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '12px' }}>
          <h3 className="dynamiccrud-average-score-details-modal__title" style={{ margin: 0 }}>{isArabic ? 'تفاصيل التقييم' : 'Evaluation Details'}</h3>
          <button type="button" className="dynamiccrud-modal__close" role="button" aria-label="Close" onClick={onClose}>×</button>
        </div>

        {loading && <div className="dynamiccrud-modal__loading dynamiccrud-average-score-details-modal__loading" style={{ padding: '12px 0' }}>{isArabic ? 'جاري التحميل...' : 'Loading...'}</div>}
        {error && <div className="dynamiccrud-modal__error dynamiccrud-average-score-details-modal__error" style={{ padding: '12px 0', color: 'crimson' }}>{error}</div>}

        {!loading && !error && (
          <table className="dynamiccrud-average-score-details-modal__table" style={{ width: '100%', borderCollapse: 'collapse', marginTop: '12px' }}>
            <thead>
              <tr>
                <th className="dynamiccrud-average-score-details-modal__th dynamiccrud-average-score-details-modal__th--employee" style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{isArabic ? 'اسم الموظف' : 'Employee Name'}</th>
                <th className="dynamiccrud-average-score-details-modal__th dynamiccrud-average-score-details-modal__th--evaluator" style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{isArabic ? 'اسم المقيم' : 'Evaluator Name'}</th>
                <th className="dynamiccrud-average-score-details-modal__th dynamiccrud-average-score-details-modal__th--department" style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{isArabic ? 'القسم' : 'Department'}</th>
                <th className="dynamiccrud-average-score-details-modal__th dynamiccrud-average-score-details-modal__th--score" style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{isArabic ? 'الدرجة' : 'Score'}</th>
                <th className="dynamiccrud-average-score-details-modal__th dynamiccrud-average-score-details-modal__th--action" style={{ textAlign: 'left', borderBottom: '1px solid #ddd', padding: '8px' }}>{isArabic ? 'إجراء' : 'Action'}</th>
              </tr>
            </thead>
            <tbody>
              {(rows || []).length === 0 ? (
                <tr>
                  <td className="dynamiccrud-average-score-details-modal__empty" colSpan={5} style={{ padding: '10px' }}>{isArabic ? 'لا توجد بيانات' : 'No rows found'}</td>
                </tr>
              ) : (
                (rows || []).map((row, idx) => (
                  <tr className="dynamiccrud-average-score-details-modal__tr" key={row.__rowKey || `${row.Id}-${idx}`}>
                    <td className="dynamiccrud-average-score-details-modal__td dynamiccrud-average-score-details-modal__td--employee" style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(row.EmployeeName || '')}</td>
                    <td className="dynamiccrud-average-score-details-modal__td dynamiccrud-average-score-details-modal__td--evaluator" style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(row.EvaluatorName || '')}</td>
                    <td className="dynamiccrud-average-score-details-modal__td dynamiccrud-average-score-details-modal__td--department" style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>{String(row.Department || '')}</td>
                    <td className="dynamiccrud-average-score-details-modal__td dynamiccrud-average-score-details-modal__td--score" style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>
                      {(row.Score === null || row.Score === undefined) ? '' : `${String(row.Score)}/${denominator}`}
                    </td>
                    <td className="dynamiccrud-average-score-details-modal__td dynamiccrud-average-score-details-modal__td--action" style={{ borderBottom: '1px solid #f0f0f0', padding: '8px' }}>
                      <div className="dynamiccrud-modal__actions dynamiccrud-average-score-details-modal__actions" style={{ display: 'flex', gap: '8px', alignItems: 'center' }}>
                        {!!row.CanRevoke && (
                          <button
                            type="button"
                            className="btn btn-danger dynamiccrud-btn dynamiccrud-btn--revoke dynamiccrud-modal__btn dynamiccrud-modal__btn--revoke dynamiccrud-average-score-details-modal__btn dynamiccrud-average-score-details-modal__btn--revoke"
                            onClick={() => onRevoke(row.Id)}
                          >
                            {isArabic ? 'إلغاء' : 'Revoke'}
                          </button>
                        )}
                        <button
                          type="button"
                          className="btn btn-primary dynamiccrud-btn dynamiccrud-btn--details dynamiccrud-modal__btn dynamiccrud-modal__btn--details dynamiccrud-average-score-details-modal__btn dynamiccrud-average-score-details-modal__btn--details"
                          onClick={() => onDetails(row.Id)}
                        >
                          {isArabic ? 'التفاصيل' : 'Details'}
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        )}

        {!loading && !error && (
          <div className="dynamiccrud-modal__footer dynamiccrud-average-score-details-modal__footer" style={{ marginTop: '12px', paddingTop: '10px', borderTop: '1px solid #eee', textAlign: isArabic ? 'left' : 'right', fontWeight: 700 }}>
            <span className="dynamiccrud-average-score-details-modal__average">{(isArabic ? 'المتوسط: ' : 'Average: ') + String(averageText || '0/60')}</span>
          </div>
        )}
      </div>
    </div>
  );

  return ReactDOM.createPortal(body, document.body);
}
