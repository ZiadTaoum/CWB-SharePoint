import * as React from 'react';
import styles from './DahcSurvey.module.scss';
import { IDahcSurveyProps } from './IDahcSurveyProps';
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";

interface ISurveyResultsState {
  questions: ISurveyQuestion[];
  loading: boolean;
  error: string | null;
  surveyTitle: string;
}

// Update ISurveyQuestion for type safety
// (If you can, do this in your IDahcSurveyProps.ts file instead)
type SurveyResultType = { [key: string]: number } | string[];

export interface ISurveyQuestion {
  id: string;
  title: string;
  choices: string[];
  results: SurveyResultType;
  type: string;
}

export default class DahcSurvey extends React.Component<IDahcSurveyProps, ISurveyResultsState> {
  private sp: SPFI;

  constructor(props: IDahcSurveyProps) {
    super(props);
    this.state = {
      questions: [],
      loading: true,
      error: null,
      surveyTitle: ''
    };
    this.sp = props.sp;
  }

  public componentDidMount(): void {
    if (this.props.surveyListName) {
      this.fetchSurveyData();
    } else {
      this.setState({ loading: false, error: "Please configure a survey list name in the web part properties." });
    }
  }

  public componentDidUpdate(prevProps: IDahcSurveyProps): void {
    if (prevProps.surveyListName !== this.props.surveyListName && this.props.surveyListName) {
      this.setState({ loading: true, error: null });
      this.fetchSurveyData();
    }
  }

  // Fetches questions and responses, supports Choice, MultiChoice, Rating, and Text fields
  private async fetchSurveyData(): Promise<void> {
    try {
      const surveyList = await this.sp.web.lists.getByTitle(this.props.surveyListName)();
      const allFields = await this.sp.web.lists.getByTitle(this.props.surveyListName).fields();
      const allItems = await this.sp.web.lists.getByTitle(this.props.surveyListName).items();

      // Filter relevant fields
      const questionFields = allFields.filter(field =>
        field.TypeAsString === "Choice" ||
        field.TypeAsString === "MultiChoice" ||
        field.TypeAsString === "Rating" ||
        field.TypeAsString === "Text" ||
        field.TypeAsString === "Note"
      );

      const questions: ISurveyQuestion[] = questionFields.map(field => {
        let results: SurveyResultType = {};
        if (field.TypeAsString === "Choice" || field.TypeAsString === "MultiChoice") {
          results = {};
          (field.Choices || []).forEach((choice: string) => { (results as { [key: string]: number })[choice] = 0; });
        } else if (field.TypeAsString === "Rating") {
          results = {};
        } else if (field.TypeAsString === "Text" || field.TypeAsString === "Note") {
          results = [];
        }
        return {
          id: field.InternalName,
          title: field.Title,
          choices: field.Choices || [],
          results,
          type: field.TypeAsString
        };
      });

      // Tally responses
      allItems.forEach((item: Record<string, any>) => {
        questions.forEach(question => {
          const response = item[question.id];
          if (question.type === "Choice") {
            if (response) (question.results as { [key: string]: number })[response] = ((question.results as { [key: string]: number })[response] || 0) + 1;
          } else if (question.type === "MultiChoice") {
            if (Array.isArray(response)) {
              response.forEach((choice: string) => {
                (question.results as { [key: string]: number })[choice] = ((question.results as { [key: string]: number })[choice] || 0) + 1;
              });
            }
          } else if (question.type === "Rating") {
            if (response !== undefined && response !== null && response !== "") {
              (question.results as { [key: string]: number })[response] = ((question.results as { [key: string]: number })[response] || 0) + 1;
            }
          } else if (question.type === "Text" || question.type === "Note") {
            if (response && typeof response === "string" && response.trim() !== "") {
              (question.results as string[]).push(response.trim());
            }
          }
        });
      });

      this.setState({
        questions,
        loading: false,
        error: null,
        surveyTitle: surveyList.Title
      });
    } catch (error: any) {
      console.error("Error fetching survey data:", error);
      this.setState({
        loading: false,
        error: `Error loading survey data: ${error.message || "Unknown error"}`,
      });
    }
  }

  // Utility for percentage calculation
  private calculatePercentage(count: number, total: number): number {
    if (total === 0) return 0;
    return Math.round((count / total) * 100);
  }

  // Utility for average and median
  private calculateStats(values: number[]): { avg: number; median: number } {
    if (values.length === 0) return { avg: 0, median: 0 };
    const avg = values.reduce((sum, v) => sum + v, 0) / values.length;
    const sorted = [...values].sort((a, b) => a - b);
    const median =
      sorted.length % 2 === 1
        ? sorted[Math.floor(sorted.length / 2)]
        : (sorted[sorted.length / 2 - 1] + sorted[sorted.length / 2]) / 2;
    return { avg, median };
  }

  // Renders results for each question type
  private renderQuestionResults(question: ISurveyQuestion): JSX.Element {
    if (question.type === "Choice" || question.type === "MultiChoice") {
      const resultsObj = question.results as { [key: string]: number };
      const totalResponses = Object.values(resultsObj).reduce((sum: number, count: number) => sum + count, 0);
      return (
        <div className={styles.questionBlock} key={question.id}>
          <h3>{question.title}</h3>
          {question.choices.map(choice => {
            const count = resultsObj[choice] || 0;
            const percentage = this.calculatePercentage(count, totalResponses);
            return (
              <div className={styles.choiceRow} key={choice}>
                <span className={styles.choiceLabel}>{choice}</span>
                <span className={styles.choiceBar}>
                  <span className={styles.barFill} style={{ width: `${percentage}%` }} />
                </span>
                <span className={styles.choicePercent}>{percentage}% ({count})</span>
              </div>
            );
          })}
          <div className={styles.totalResponses}>Total responses: {totalResponses}</div>
        </div>
      );
    }

    if (question.type === "Rating") {
      const resultsObj = question.results as { [key: string]: number };
      // Gather all rating values
      const values: number[] = [];
      Object.entries(resultsObj).forEach(([rating, count]) => {
        const value = parseInt(rating, 10);
        if (!isNaN(value)) {
          for (let i = 0; i < count; i++) {
            values.push(value);
          }
        }
      });
      const { avg, median } = this.calculateStats(values);
      const totalResponses = values.length;
      return (
        <div className={styles.questionBlock} key={question.id}>
          <h3>{question.title}</h3>
          <div>Average: {avg.toFixed(2)}</div>
          <div>Median: {median.toFixed(2)}</div>
          <div>Responses: {totalResponses}</div>
          <div className={styles.ratingBreakdown}>
            {Object.entries(resultsObj).map(([rating, count]) => (
              <div key={rating} className={styles.ratingRow}>
                <span className={styles.ratingLabel}>{rating}</span>
                <span className={styles.ratingCount}>{count}</span>
              </div>
            ))}
          </div>
        </div>
      );
    }

    if (question.type === "Text" || question.type === "Note") {
      const responses: string[] = question.results as string[];
      return (
        <div className={styles.questionBlock} key={question.id}>
          <h3>{question.title}</h3>
          <ul className={styles.textResponses}>
            {responses.length === 0 && <li>No responses yet.</li>}
            {responses.map((response, idx) => (
              <li key={idx}>
                <strong>Response #{responses.length - idx}:</strong> {response}
              </li>
            ))}
          </ul>
          <div className={styles.totalResponses}>Total responses: {responses.length}</div>
        </div>
      );
    }

    // Fallback for unknown types
    return (
      <div className={styles.questionBlock} key={question.id}>
        <h3>{question.title}</h3>
        <div>Unsupported question type.</div>
      </div>
    );
  }

  public render(): React.ReactElement {
    const { loading, error, questions, surveyTitle } = this.state;
    const { isDarkTheme, webpartTitle } = this.props;

    if (loading) {
      return <div className={styles.loading}>Loading survey results...</div>;
    }
    if (error) {
      return <div className={styles.error}>{error}</div>;
    }

    const displayTitle = webpartTitle || `${surveyTitle} Results`;

    return (
      <div className={`${styles.dahcSurvey} ${isDarkTheme ? styles.darkTheme : ''}`}>
        <h2 className={styles.surveyTitle}>{displayTitle}</h2>
        <p className={styles.surveyIntro}>
          Take a moment to share your thoughts and help us improve your experience.
          Your feedback drives change and shapes a better workplace for everyone.
        </p>
        <div className={styles.questionsList}>
          {questions.map(question => this.renderQuestionResults(question))}
        </div>
      </div>
    );
  }
}
