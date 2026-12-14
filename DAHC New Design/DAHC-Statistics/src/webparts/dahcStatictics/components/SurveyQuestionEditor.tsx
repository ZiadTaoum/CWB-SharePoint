import * as React from 'react';
import * as ReactDOM from 'react-dom';
import {
  createEmptySurveyQuestion,
  ISurveyQuestion,
  surveyCurrencyFormats,
  surveyQuestionTypes
} from './SurveyQuestion';
import styles from './SurveyCreation.module.scss';

export interface ISurveyQuestionEditorProps {
  questions: ISurveyQuestion[];
  onChange: (questions: ISurveyQuestion[]) => void;
  readOnly?: boolean;
  existingQuestionsReadOnly?: boolean;
  allowReorder?: boolean;
  viewOnly?: boolean;
  readOnlyMessage?: string;
}

interface ISurveyQuestionEditorState {
  isOpen: boolean;
  editingIndex: number | undefined;
  draft: ISurveyQuestion;
  error: string;
}

export default class SurveyQuestionEditor extends React.Component<ISurveyQuestionEditorProps, ISurveyQuestionEditorState> {
  public state: ISurveyQuestionEditorState = {
    isOpen: false,
    editingIndex: undefined,
    draft: createEmptySurveyQuestion(),
    error: ''
  };

  private openNewQuestion = (): void => {
    this.setState({ isOpen: true, editingIndex: undefined, draft: createEmptySurveyQuestion(), error: '' });
  };

  private isExistingQuestion = (index: number): boolean => Boolean(this.props.questions[index]?.internalName);

  private editQuestion = (index: number): void => {
    if (!this.props.viewOnly && (
      this.props.readOnly ||
      (this.props.existingQuestionsReadOnly && this.isExistingQuestion(index))
    )) {
      return;
    }

    this.setState({
      isOpen: true,
      editingIndex: index,
      draft: { ...this.props.questions[index], choices: [...this.props.questions[index].choices] },
      error: ''
    });
  };

  private closeDialog = (): void => {
    this.setState({ isOpen: false, error: '' });
  };

  private updateDraft = (change: Partial<ISurveyQuestion>): void => {
    this.setState((prev) => ({ draft: { ...prev.draft, ...change }, error: '' }));
  };

  private saveQuestion = (): void => {
    const { draft, editingIndex } = this.state;
    if (editingIndex !== undefined && (
      this.props.readOnly ||
      (this.props.existingQuestionsReadOnly && this.isExistingQuestion(editingIndex))
    )) {
      return;
    }

    if (!draft.title.trim()) {
      this.setState({ error: 'Enter a question.' });
      return;
    }
    const maxLength = Number.isNaN(draft.maxLength) ? 255 : draft.maxLength;
    if (draft.type === 'text' && (!Number.isInteger(maxLength) || maxLength < 1 || maxLength > 255)) {
      this.setState({ error: 'Maximum number of characters must be a whole number between 1 and 255.' });
      return;
    }
    if (draft.type === 'text' && draft.defaultValue.length > maxLength) {
      this.setState({ error: `Default value must not exceed ${maxLength} characters.` });
      return;
    }
    if (draft.type === 'multiline' && (!Number.isInteger(draft.numberOfLines) || draft.numberOfLines < 1 || draft.numberOfLines > 1000)) {
      this.setState({ error: 'Number of lines for editing must be a whole number between 1 and 1000.' });
      return;
    }
    if (draft.type === 'choice' && draft.choices.filter((choice) => choice.trim()).length === 0) {
      this.setState({ error: 'Enter at least one answer choice.' });
      return;
    }
    if (draft.type === 'number' || draft.type === 'currency') {
      const minimum = draft.minimumValue.trim();
      const maximum = draft.maximumValue.trim();
      if ((minimum !== '' && !Number.isFinite(Number(minimum))) || (maximum !== '' && !Number.isFinite(Number(maximum)))) {
        this.setState({ error: 'Minimum and maximum values must be valid numbers or left blank.' });
        return;
      }
      if (minimum !== '' && maximum !== '' && Number(minimum) > Number(maximum)) {
        this.setState({ error: 'Minimum value cannot be greater than maximum value.' });
        return;
      }
      const defaultValue = draft.defaultValue.trim();
      if (defaultValue !== '') {
        const numericDefault = Number(defaultValue);
        if (!Number.isFinite(numericDefault)) {
          this.setState({ error: 'Default value must be a valid number or left blank.' });
          return;
        }
        if (minimum !== '' && numericDefault < Number(minimum)) {
          this.setState({ error: `Default value must be greater than or equal to ${minimum}.` });
          return;
        }
        if (maximum !== '' && numericDefault > Number(maximum)) {
          this.setState({ error: `Default value must be less than or equal to ${maximum}.` });
          return;
        }
      }
      if (!Number.isInteger(draft.decimalPlaces) || draft.decimalPlaces < -1 || draft.decimalPlaces > 5) {
        this.setState({ error: 'Select Automatic or between 0 and 5 decimal places.' });
        return;
      }
    }
    if (draft.type === 'currency' && (!Number.isInteger(draft.currencyLocaleId) || (draft.currencyLocaleId <= 0 && draft.currencyLocaleId !== -1 && draft.currencyLocaleId !== -2))) {
      this.setState({ error: 'Select a currency format.' });
      return;
    }
    if (draft.type === 'date') {
      if (draft.dateDefaultType === 'specific' && (!draft.defaultValue || !Number.isFinite(Date.parse(draft.defaultValue)))) {
        this.setState({ error: 'Enter a valid default date and time.' });
        return;
      }
      if (draft.dateDefaultType === 'calculated' && !draft.defaultFormula.trim().replace(/^=/, '').trim()) {
        this.setState({ error: 'Enter a calculated default value formula.' });
        return;
      }
    }
    if (draft.enforceUnique && (draft.type === 'multiline' || (draft.type === 'choice' && draft.choiceDisplay === 'checkboxes'))) {
      this.setState({ error: 'SharePoint cannot enforce unique values for multiple-value or multiple-line questions.' });
      return;
    }
    if (draft.columnFormatting.trim()) {
      try {
        JSON.parse(draft.columnFormatting);
      } catch {
        this.setState({ error: 'Column formatting must be valid JSON.' });
        return;
      }
    }

    const normalized = {
      ...draft,
      maxLength: draft.type === 'text' ? maxLength : draft.maxLength,
      title: draft.title.trim(),
      choices: draft.choices.map((choice) => choice.trim()).filter(Boolean)
    };
    const nextQuestions = [...this.props.questions];
    if (editingIndex === undefined) {
      nextQuestions.push(normalized);
    } else {
      nextQuestions[editingIndex] = normalized;
    }
    this.props.onChange(nextQuestions);
    this.closeDialog();
  };

  private moveQuestion = (index: number, offset: number): void => {
    if (this.props.readOnly || this.props.allowReorder === false) {
      return;
    }

    const targetIndex = index + offset;
    if (targetIndex < 0 || targetIndex >= this.props.questions.length) {
      return;
    }
    const questions = [...this.props.questions];
    const moved = questions[index];
    questions[index] = questions[targetIndex];
    questions[targetIndex] = moved;
    this.props.onChange(questions);
  };

  private removeQuestion = (index: number): void => {
    if (this.props.readOnly || (this.props.existingQuestionsReadOnly && this.isExistingQuestion(index))) {
      return;
    }

    this.props.onChange(this.props.questions.filter((_, questionIndex) => questionIndex !== index));
  };

  private renderQuestionSettings = (): React.ReactNode => {
    const { draft, editingIndex } = this.state;
    const hasChoices = draft.type === 'choice';
    const readOnly = Boolean(
      this.props.readOnly ||
      this.props.viewOnly ||
      (this.props.existingQuestionsReadOnly && editingIndex !== undefined && this.isExistingQuestion(editingIndex))
    );

    return (
      <>
        <label className={styles.questionField}>
          <span>Question</span>
          <textarea
            autoFocus={!readOnly}
            rows={3}
            value={draft.title}
            onChange={(event) => this.updateDraft({ title: event.target.value })}
            placeholder="Type your question here"
            disabled={readOnly}
          />
        </label>

        <fieldset className={styles.questionTypes}>
          <legend>The type of answer to this question is:</legend>
          {surveyQuestionTypes.map((type) => (
            <label key={type.value}>
              <input
                type="radio"
                className='survey-question-type'
                name="survey-question-type"
                value={type.value}
                checked={draft.type === type.value}
                disabled={readOnly}
                onChange={() => this.updateDraft({ type: type.value, defaultValue: '', dateDefaultType: 'none', defaultFormula: '', enforceUnique: false, required: false })}
              />
              {type.label}
            </label>
          ))}
        </fieldset>

        <fieldset className={styles.questionOptions}>
          <legend>Additional Question Settings</legend>
          {draft.type !== 'yesNo' && (
            <label className={styles.questionCheckbox}>
              <input type="checkbox" checked={draft.required} onChange={(event) => this.updateDraft({ required: event.target.checked })} disabled={readOnly} />
              Require a response to this question
            </label>
          )}

          {draft.type !== 'multiline' && draft.type !== 'yesNo' && (
            <label className={styles.questionCheckbox}>
              <input type="checkbox" checked={draft.enforceUnique} onChange={(event) => this.updateDraft({ enforceUnique: event.target.checked })} disabled={readOnly} />
              Enforce unique values
            </label>
          )}


          {draft.type === 'date' && (
            <>
              <fieldset className={styles.questionTypes}>
                <legend>Date and Time Format:</legend>
                <label>
                  <input type="radio" name="survey-question-date-format" checked={draft.dateFormat === 'dateOnly'} onChange={() => this.updateDraft({ dateFormat: 'dateOnly' })} disabled={readOnly} />
                  Date Only
                </label>
                <label>
                  <input type="radio" name="survey-question-date-format" checked={draft.dateFormat === 'dateTime'} onChange={() => this.updateDraft({ dateFormat: 'dateTime' })} disabled={readOnly} />
                  Date &amp; Time
                </label>
              </fieldset>
              <fieldset className={styles.questionTypes}>
                <legend>Display Format:</legend>
                <label>
                  <input type="radio" name="survey-question-date-display" checked={draft.dateDisplayFormat === 'standard'} onChange={() => this.updateDraft({ dateDisplayFormat: 'standard' })} disabled={readOnly} />
                  Standard
                </label>
                <label>
                  <input type="radio" name="survey-question-date-display" checked={draft.dateDisplayFormat === 'friendly'} onChange={() => this.updateDraft({ dateDisplayFormat: 'friendly' })} disabled={readOnly} />
                  Friendly
                </label>
              </fieldset>
              <fieldset className={styles.questionTypes}>
                <legend>Default value:</legend>
                <label>
                  <input type="radio" name="survey-question-date-default" checked={draft.dateDefaultType === 'none'} onChange={() => this.updateDraft({ dateDefaultType: 'none' })} disabled={readOnly} />
                  (None)
                </label>
                <label>
                  <input type="radio" name="survey-question-date-default" checked={draft.dateDefaultType === 'today'} onChange={() => this.updateDraft({ dateDefaultType: 'today' })} disabled={readOnly} />
                  Today&apos;s Date
                </label>
                <label>
                  <input type="radio" name="survey-question-date-default" checked={draft.dateDefaultType === 'specific'} onChange={() => this.updateDraft({ dateDefaultType: 'specific' })} disabled={readOnly} />
                  Specific date
                </label>
                <label className={styles.questionField}>
                  <span>Default date{draft.dateFormat === 'dateTime' ? ' and time' : ''}</span>
                  <input
                    type={draft.dateFormat === 'dateOnly' ? 'date' : 'datetime-local'}
                    value={draft.dateFormat === 'dateOnly' ? draft.defaultValue.slice(0, 10) : draft.defaultValue.length === 10 ? `${draft.defaultValue}T00:00` : draft.defaultValue.slice(0, 16)}
                    onChange={(event) => this.updateDraft({ defaultValue: event.target.value })}
                    disabled={readOnly || draft.dateDefaultType !== 'specific'}
                  />
                </label>
                <label>
                  <input type="radio" name="survey-question-date-default" checked={draft.dateDefaultType === 'calculated'} onChange={() => this.updateDraft({ dateDefaultType: 'calculated' })} disabled={readOnly} />
                  Calculated Value
                </label>
                <label className={styles.questionField}>
                  <span>Default value formula</span>
                  <input value={draft.defaultFormula} onChange={(event) => this.updateDraft({ defaultFormula: event.target.value })} disabled={readOnly || draft.dateDefaultType !== 'calculated'} />
                </label>
              </fieldset>
            </>
          )}

          {(draft.type === 'number' || draft.type === 'currency') && (
            <>
              <label className={styles.questionField}>
                <span>Minimum allowed value</span>
                <input
                  type="number"
                  step="any"
                  value={draft.minimumValue}
                  onChange={(event) => this.updateDraft({ minimumValue: event.target.value })}
                  disabled={readOnly}
                />
              </label>
              <label className={styles.questionField}>
                <span>Maximum allowed value</span>
                <input
                  type="number"
                  step="any"
                  value={draft.maximumValue}
                  onChange={(event) => this.updateDraft({ maximumValue: event.target.value })}
                  disabled={readOnly}
                />
              </label>
              <label className={styles.questionField}>
                <span>Number of decimal places</span>
                <select value={draft.decimalPlaces} onChange={(event) => this.updateDraft({ decimalPlaces: Number(event.target.value) })} disabled={readOnly}>
                  <option value={-1}>Automatic</option>
                  {[0, 1, 2, 3, 4, 5].map((places) => <option key={places} value={places}>{places}</option>)}
                </select>
              </label>
              {draft.type === 'number' && (
                <label className={styles.questionCheckbox}>
                  <input type="checkbox" checked={draft.showAsPercentage} onChange={(event) => this.updateDraft({ showAsPercentage: event.target.checked })} disabled={readOnly} />
                  Show as percentage (for example, 50%)
                </label>
              )}
              {draft.type === 'currency' && (
                <label className={styles.questionField}>
                  <span>Currency format</span>
                  <select value={draft.currencyLocaleId} onChange={(event) => this.updateDraft({ currencyLocaleId: Number(event.target.value) })} disabled={readOnly}>
                    {!surveyCurrencyFormats.some((format) => format.value === draft.currencyLocaleId) && (
                      <option value={draft.currencyLocaleId}>Existing currency format (locale {draft.currencyLocaleId})</option>
                    )}
                    {surveyCurrencyFormats.map((format) => <option key={format.value} value={format.value}>{format.label}</option>)}
                  </select>
                </label>
              )}
            </>
          )}

          {draft.type === 'text' && (
            <label className={styles.questionField}>
              <span>Maximum number of characters</span>
              <input
                type="number"
                min={1}
                max={255}
                step={1}
                value={Number.isFinite(draft.maxLength) ? draft.maxLength : ''}
                onChange={(event) => this.updateDraft({ maxLength: event.target.valueAsNumber })}
                disabled={readOnly}
              />
            </label>
          )}

          {draft.type === 'multiline' && (
            <label className={styles.questionField}>
              <span>Number of lines for editing</span>
              <input
                type="number"
                min={1}
                max={1000}
                step={1}
                value={Number.isFinite(draft.numberOfLines) ? draft.numberOfLines : ''}
                onChange={(event) => this.updateDraft({ numberOfLines: event.target.valueAsNumber })}
                disabled={readOnly}
              />
            </label>
          )}

          {draft.type === 'multiline' && (
            <fieldset className={styles.questionTypes}>
              <legend>Specify the type of text to allow:</legend>
              <label>
                <input
                  type="radio"
                  name="survey-question-text-format"
                  checked={!draft.richText}
                  onChange={() => this.updateDraft({ richText: false })}
                  disabled={readOnly}
                />
                Plain text
              </label>
              <label>
                <input
                  type="radio"
                  name="survey-question-text-format"
                  checked={draft.richText}
                  onChange={() => this.updateDraft({ richText: true })}
                  disabled={readOnly}
                />
                Enhanced rich text (Rich text with pictures, tables, and hyperlinks)
              </label>
            </fieldset>
          )}

          {hasChoices && (
            <>
              <label className={styles.questionField}>
                <span>Type each choice on a separate line</span>
                <textarea
                  rows={5}
                  value={draft.choices.join('\n')}
                  onChange={(event) => this.updateDraft({ choices: event.target.value.split(/\r?\n/) })}
                  disabled={readOnly}
                />
              </label>
              <label className={styles.questionField}>
                <span>Display choices using</span>
                <select value={draft.choiceDisplay} onChange={(event) => this.updateDraft({ choiceDisplay: event.target.value as ISurveyQuestion['choiceDisplay'] })} disabled={readOnly}>
                  <option value="dropdown">Drop-Down Menu</option>
                  <option value="radio">Radio Buttons</option>
                  <option value="checkboxes">Checkboxes (allow multiple selections)</option>
                </select>
              </label>
              {draft.type === 'choice' && (
                <label className={styles.questionCheckbox}>
                  <input type="checkbox" checked={draft.allowFillIn} onChange={(event) => this.updateDraft({ allowFillIn: event.target.checked })} disabled={readOnly} />
                  Allow &quot;Fill-in&quot; choices
                </label>
              )}
            </>
          )}

          {draft.type === 'yesNo' && (
            <label className={styles.questionField}>
              <span>Default value</span>
              <select value={draft.defaultValue} onChange={(event) => this.updateDraft({ defaultValue: event.target.value })} disabled={readOnly}>
                <option value="">No default</option>
                <option value="1">Yes</option>
                <option value="0">No</option>
              </select>
            </label>
          )}

          {draft.type !== 'yesNo' && draft.type !== 'date' && (
            <label className={styles.questionField}>
              <span>Default value</span>
              {hasChoices ? (
                <select value={draft.defaultValue} onChange={(event) => this.updateDraft({ defaultValue: event.target.value })} disabled={readOnly}>
                  <option value="">No default</option>
                  {draft.choices.filter((choice) => choice.trim()).map((choice) => <option key={choice} value={choice}>{choice}</option>)}
                </select>
              ) : (
                <input
                  type={draft.type === 'number' || draft.type === 'currency' ? 'number' : 'text'}
                  step={draft.type === 'number' || draft.type === 'currency' ? 'any' : undefined}
                  maxLength={draft.type === 'text' ? (Number.isNaN(draft.maxLength) ? 255 : draft.maxLength) : undefined}
                  min={draft.type === 'number' || draft.type === 'currency' ? draft.minimumValue || undefined : undefined}
                  max={draft.type === 'number' || draft.type === 'currency' ? draft.maximumValue || undefined : undefined}
                  value={draft.defaultValue}
                  onChange={(event) => this.updateDraft({ defaultValue: event.target.value })}
                  disabled={readOnly}
                />
              )}
            </label>
          )}

          <div className={styles.questionInfo}>
            Branching logic is configured in SharePoint Survey Settings after the questions are created.
          </div>

          <label className={styles.questionField}>
            <span>Column validation formula (optional)</span>
            <input value={draft.validationFormula} onChange={(event) => this.updateDraft({ validationFormula: event.target.value })} placeholder="For example: =LEN([Question1])&gt;0" disabled={readOnly} />
          </label>
          {draft.validationFormula && (
            <label className={styles.questionField}>
              <span>Validation message</span>
              <input value={draft.validationMessage} onChange={(event) => this.updateDraft({ validationMessage: event.target.value })} disabled={readOnly} />
            </label>
          )}

          <label className={styles.questionField}>
            <span>Column formatting (JSON, optional)</span>
            <textarea
              rows={4}
              value={draft.columnFormatting}
              onChange={(event) => this.updateDraft({ columnFormatting: event.target.value })}
              placeholder='{"$schema":"https://developer.microsoft.com/json-schemas/sp/v2/column-formatting.schema.json"}'
              disabled={readOnly}
            />
          </label>
        </fieldset>
      </>
    );
  };

  public render(): React.ReactElement {
    const { questions } = this.props;
    const { isOpen, editingIndex, error } = this.state;
    const dialogReadOnly = Boolean(
      this.props.viewOnly ||
      this.props.readOnly ||
      (this.props.existingQuestionsReadOnly && editingIndex !== undefined && this.isExistingQuestion(editingIndex))
    );
    return (
      <>
        <div className={styles.questionBuilder}>
          <div className={styles.questionBuilderHeader}>
            <div>
              <h3>Survey Questions</h3>
              <p>{this.props.viewOnly ? 'Review the questions respondents will answer.' : 'Add the questions that respondents will answer.'}</p>
            </div>
            {!this.props.viewOnly && !this.props.existingQuestionsReadOnly && <button type="button" className={styles.questionPrimaryButton} onClick={this.openNewQuestion} disabled={this.props.readOnly}>Add Question</button>}
          </div>
          {(this.props.readOnly || this.props.existingQuestionsReadOnly) && !this.props.viewOnly && (
            <div className={styles.questionInfo}>
              {this.props.readOnlyMessage || 'The SharePoint list has already been created. Questions are locked while creation resumes.'}
            </div>
          )}
          {questions.length === 0 ? (
            <div className={styles.emptyQuestions}>No questions have been added yet.</div>
          ) : (
            <div className={styles.questionTableWrap}>
              <table className={styles.questionTable}>
                <thead>
                  <tr>
                    <th className="questionOrderingColumn">#</th>
                    <th className="questionTitleColumn">Question</th>
                    <th className="questionTypeColumn">Type</th>
                    <th className="questionRequiredColumn">Required</th>
                    <th className="questionActionsColumn">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {questions.map((question, index) => (
                    <tr key={`${index}-${question.title}`}>
                      <td className="questionOrderingColumn">{index + 1}</td>
                      <td className="questionTitleColumn">{question.title}</td>
                      <td className="questionTypeColumn">{surveyQuestionTypes.filter((type) => type.value === question.type)[0].label}</td>
                      <td className="questionRequiredColumn">{question.required ? 'Yes' : 'No'}</td>
                      <td className={styles.questionActions}>
                        {this.props.viewOnly ? (
                          <button className='question_servey_view' type="button" onClick={() => this.editQuestion(index)}>View</button>
                        ) : (
                          <>
                            <button type="button" onClick={() => this.moveQuestion(index, -1)} disabled={this.props.readOnly || this.props.allowReorder === false || index === 0} aria-label="Move question up">↑</button>
                            <button type="button" onClick={() => this.moveQuestion(index, 1)} disabled={this.props.readOnly || this.props.allowReorder === false || index === questions.length - 1} aria-label="Move question down">↓</button>
                            <button type="button" className='question_servey_edit' onClick={() => this.editQuestion(index)} disabled={this.props.readOnly || (this.props.existingQuestionsReadOnly && Boolean(question.internalName))}>Edit</button>
                            <button type="button" className='question_servey_remove' onClick={() => this.removeQuestion(index)} disabled={this.props.readOnly || (this.props.existingQuestionsReadOnly && Boolean(question.internalName))}>Remove</button>
                          </>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

        </div>
        {isOpen && ReactDOM.createPortal(
          <div className={styles.questionModalOverlay} role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) this.closeDialog(); }}>
            <section className={styles.questionModal} role="dialog" aria-modal="true" aria-labelledby="questionModalTitle">
              <header className={styles.questionModalHeader}>
                <h2 id="questionModalTitle">{this.props.viewOnly ? 'View Question' : editingIndex === undefined ? 'Add Question' : 'Edit Question'}</h2>
                <button type="button" onClick={this.closeDialog} aria-label="Close">×</button>
              </header>
              <div className={styles.questionModalBody}>
                {this.renderQuestionSettings()}
                {error && <div className={styles.questionError} role="alert">{error}</div>}
              </div>
              <footer className={styles.questionModalFooter}>
                {dialogReadOnly
                  ? <button type="button" onClick={this.closeDialog}>Close</button>
                  : <>
                    <button type="button" onClick={this.closeDialog}>Cancel</button>
                    <button type="button" className={styles.questionPrimaryButton} onClick={this.saveQuestion}>Save Question</button>
                  </>}
              </footer>
            </section>
          </div>,
          document.body
        )}
      </>
    );
  }
}
