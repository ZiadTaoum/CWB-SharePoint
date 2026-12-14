import * as React from 'react';
import * as ReactDOM from 'react-dom';
import ReactQuill from 'react-quill';
// eslint-disable-next-line @typescript-eslint/no-var-requires
require('react-quill/dist/quill.snow.css');

import styles from './Survey.module.scss';
import {
  MessageBar,
  MessageBarType,
  // Spinner, 
  PrimaryButton,
  // DefaultButton,
  TextField,
  Checkbox,
  // SpinButton,
  // BasePeoplePicker,
  NormalPeoplePicker,
  IPersonaProps
} from '@fluentui/react';
import { SPHttpClient } from '@microsoft/sp-http';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import { awardSurveyStarPoints } from './services/StarPointsService';
// Import recharts as any to avoid TypeScript errors
import * as Recharts from 'recharts';
const { PieChart, Pie, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } = Recharts as any;

/** SharePoint image uploads kept in-file to avoid a missing service dependency. */
class ImageUploadService {
  constructor(private client: SPHttpClient, private webUrl: string) {}

  private encodeLiteral(value: string): string {
    return encodeURIComponent(value.replace(/'/g, "''")).replace(/'/g, '%27');
  }

  public async uploadImageByListTitle(blob: Blob, fileName: string, title: string): Promise<string> {
    const response = await this.client.get(
      `${this.webUrl}/_api/web/lists/getByTitle('${this.encodeLiteral(title)}')/RootFolder?$select=ServerRelativeUrl`,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata', 'odata-version': '' } }
    );
    if (!response.ok) {
      throw new Error(`${response.status} ${response.statusText} - ${await response.text()}`);
    }
    const data = await response.json();
    const folderPath = data.ServerRelativeUrl || data.d?.ServerRelativeUrl;
    if (!folderPath) throw new Error('Library root folder was not returned by SharePoint');
    return this.uploadImage(blob, fileName, folderPath);
  }

  public async uploadImage(blob: Blob, fileName: string, folderPath: string): Promise<string> {
    const response = await this.client.post(
      `${this.webUrl}/_api/web/GetFolderByServerRelativePath(decodedUrl='${this.encodeLiteral(folderPath)}')/Files/AddUsingPath(decodedUrl='${this.encodeLiteral(fileName)}',overwrite=true)`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/octet-stream',
          'odata-version': ''
        },
        body: blob
      }
    );
    if (!response.ok) {
      throw new Error(`${response.status} ${response.statusText} - ${await response.text()}`);
    }
    const data = await response.json();
    const url = data.ServerRelativeUrl || data.d?.ServerRelativeUrl;
    if (!url) throw new Error('Uploaded image URL was not returned by SharePoint');
    return url;
  }
}

interface IRatingSubQuestion {
  id: string;
  text: string;
}


interface IQuestion {
  id: string;
  question: string;
  type: string; // Changed to string to support more field types
  choices?: string[];
  choiceDisplayFormat?: number;
  lookupList?: string;
  lookupField?: string;
  internalName?: string;
  required?: boolean;
  subQuestions?: IRatingSubQuestion[]; // Add this for matrix questions
  allowMultiple?: boolean;
  entityPropertyName?: string; // Add this for person fields
  ratingOptions?: {
    min: number;
    max: number;
    labels: {
      low: string;
      mid: string;
      high: string;
      na?: string;
    };
  };

  min?: number;      // Add this
  max?: number;      // Add this
  fillInChoice?: boolean;
  includeTime?: boolean;
  maxLength?: number;
  numberOfLines?: number;
}

interface ISurveyState {
  questions: IQuestion[];
  loading: boolean;
  error: string | null;
  responses: { [key: string]: any }; // Changed to any to support different response types
  submitted: boolean;
  submitting: boolean;
  currentPage: number;
  totalPages: number;
  lookupData: { [key: string]: any[] }; // For storing lookup options
  langMode: 'en' | 'both';
  errors: { [key: string]: string | null }; // ADDED

  showResults: boolean; // whether to show results instead of form
  surveyResults: any[]; // store fetched results

  allowMultipleResponses: boolean; // ADDED - whether survey allows multiple responses per user
  dropdownOpen: { [key: string]: boolean }; // Track which dropdowns are open by question ID
  enableRichText?: string;
  richTextFields?: string[];
  
}

export interface ISurveyProps {
  description: string;
  context: any;
  questionsPerPage?: number;
  selectedList?: string;
  languageMode?: 'en' | 'both'; // Add this property
}

export default class Survey extends React.Component<ISurveyProps, ISurveyState> {
  private rootRef = React.createRef<HTMLDivElement>();
  private activeRichTextRoots: Map<string, HTMLElement> = new Map();
  private defaultResponses: { [key: string]: any } = {};

  public static defaultProps: Partial<ISurveyProps> = {
    questionsPerPage: 5
  };

  private dropdownRefs: { [key: string]: React.RefObject<HTMLDivElement> } = {};

  constructor(props: ISurveyProps) {
    super(props);
    this.state = {
      questions: [],
      loading: true,
      error: null,
      responses: {},
      submitted: false,
      submitting: false,
      currentPage: 1,
      totalPages: 1,
      langMode: 'en', // default to English only
      lookupData: {},
      errors: {}, // INITIALIZED

      showResults: false,
      surveyResults: [],

      allowMultipleResponses: false, // INITIALIZED
      dropdownOpen: {}, // Track dropdown open state
    };
  }



  public async componentDidMount(): Promise<void> {
    document.addEventListener('click', this._handleClickOutside);
    // console.log("🚀 componentDidMount Running");
    try {
      const hasSubmitted = await this.checkUserSubmission();

      if (hasSubmitted) {
        await this.loadSurveyQuestions(); // ← MUST be called
        await this.fetchSurveyResults();
      } else {
        await this.loadSurveyQuestions();
      }


      this.setState({ loading: false });
    } catch (err) {
      // console.error("Error in componentDidMount:", err);
      this.setState({
        loading: false,
        error: "Failed to initialize survey. Please try again later."
      });
    }
  }



  public async componentDidUpdate(prevProps: ISurveyProps): Promise<void> {
    this.syncRichTextEditors();
    this.syncDateCalendars();
    if (prevProps.selectedList !== this.props.selectedList ||
      prevProps.questionsPerPage !== this.props.questionsPerPage) {
      this.setState({
        loading: true,
        error: null
      }, async () => {
        const hasSubmitted = await this.checkUserSubmission();

        if (hasSubmitted) {
          await this.loadSurveyQuestions(); // Needed for chart context
          await this.fetchSurveyResults();
        } else {
          await this.loadSurveyQuestions();
        }

        this.setState({ loading: false });
      });
    }
  }



  /**
   * Resolve the current user's email, falling back to UserPrincipalName when the
   * email is empty (mirrors QuickLinks/MyRewards handling for users with no email).
   * 1) Try pageContext.user.email
   * 2) Fall back to /_api/web/currentuser (Email, then UserPrincipalName)
   */
  private async resolveUserEmail(): Promise<string> {
    const contextEmail = (this.props.context.pageContext.user.email || '').trim();
    if (contextEmail) {
      return contextEmail;
    }

    try {
      const res = await this.props.context.spHttpClient.get(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/currentuser`,
        SPHttpClient.configurations.v1
      );
      if (!res.ok) {
        // console.warn('[Survey] currentuser fetch failed:', res.status, res.statusText);
        return '';
      }
      const data = await res.json();
      return (data?.Email || data?.UserPrincipalName || '').trim();
    } catch (err) {
      // console.warn('[Survey] Failed to resolve current user email:', err);
      return '';
    }
  }

  private async checkUserSubmission(): Promise<boolean> {
    // console.log("🔍 checkUserSubmission called");

    if (!this.props.selectedList) {
      // console.error("❌ No selected list provided.");
      this.setState({
        loading: false,
        error: "Please select a survey list in the web part properties."
      });
      return false;
    }

    try {
      // Get current user
      const userRes = await this.props.context.spHttpClient.get(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/currentuser`,
        SPHttpClient.configurations.v1
      );
      if (!userRes.ok) throw new Error("Failed to fetch current user");

      const user = await userRes.json();
      const loginName = user.LoginName;

      // Fetch items from the list and expand Author
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(
        this.props.selectedList
      )}')/items?$select=Id,Author/Name&$expand=Author&$top=100`;

      // console.log("🛰️ Submission check URL:", url);

      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) throw new Error("Failed to fetch user submissions");

      const data = await response.json();

      const hasSubmitted = data.value.some((item: any) => item.Author?.Name === loginName);

      this.setState({ showResults: hasSubmitted, loading: false });
      return hasSubmitted;
    } catch (err) {
      // console.error("❌ Error in checkUserSubmission:", err);
      this.setState({
        loading: false,
        error: "Failed to check previous submissions. Please try again later."
      });
      return false;
    }
  }















  private async fetchSurveyResults(): Promise<void> {
    if (!this.props.selectedList) {
      return;
    }

    try {
      // Get all survey responses
      const responsesUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.props.selectedList)}')/items?$top=5000`;

      const responsesResponse = await this.props.context.spHttpClient.get(
        responsesUrl,
        SPHttpClient.configurations.v1
      );

      if (!responsesResponse.ok) {
        throw new Error(`HTTP error ${responsesResponse.status}`);
      }

      const responsesData = await responsesResponse.json();

      // Process and structure the responses data as needed
      // This will depend on how your survey data is structured
      this.setState({
        surveyResults: responsesData.value || [],
        loading: false
      });
    } catch (error) {
      // console.error('Error fetching survey results:', error);
      this.setState({
        error: 'Failed to load survey results. Please try again later.',
        loading: false
      });
    }
  }



  private renderSurveyResults(): React.ReactNode {
    const { questions, surveyResults } = this.state;

    if (surveyResults.length === 0) {
      return (
        <div className={styles.survey}>
          <h2>{this.props.selectedList}</h2>
          <MessageBar>No survey responses found.</MessageBar>
        </div>
      );
    }

    return (
      <div className={styles.resultsContainer}>
        {/* <h2>{this.props.selectedList} — Results</h2> */}

        {/* Show "Back to Survey" only when survey allows multiple responses per user */}
        {this.state.allowMultipleResponses && (
          <PrimaryButton
            text="Back to Survey"
            onClick={() => this.setState({ showResults: false })}
            style={{ marginBottom: 12 }}
          />
        )}

        {questions.map(question => {
          if (question.type === 'page_separator') return null;

          return (
            <div key={question.id} className={styles.resultChart}>
              <h3>{this.renderText(question.question)}</h3>
              {this.renderQuestionChart(question, surveyResults)}
            </div>
          );
        })}
      </div>
    );
  }

  private renderQuestionChart(question: IQuestion, results: any[]): React.ReactNode {
    // Skip if no internal name (can't match to results)
    if (!question.internalName) {
      return <div>No data available</div>;
    }

    try {
      switch (question.type) {
        case 'datetime':
          return this.renderDateChart(question, results);
        case 'choice':
        case 'multichoice':
          return this.renderChoiceChart(question, results);
        case 'yesno':
          return this.renderYesNoChart(question, results);
        case 'rating':
          return this.renderRatingChart(question, results);
        case 'number':
        case 'currency':
          return this.renderNumberChart(question, results);
        case 'singlelinetext':
        case 'multilinetext':
        case 'richtext':
          return this.renderTextChart(question, results);
        default:
          return <div>Chart not available for this question type</div>;
      }
    } catch (error) {
      // console.error(`Error rendering chart for ${question.question}:`, error);
      return <div>Error rendering chart</div>;
    }
  }

  private renderDateChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const dateResponses = results
      .map(result => fieldName ? new Date(result[fieldName]) : null)
      .filter((date): date is Date => date !== null && !isNaN((date as Date).getTime()));

    if (dateResponses.length === 0) {
      return <div>No date responses available</div>;
    }

    // Sort dates chronologically
    dateResponses.sort((a, b) => a.getTime() - b.getTime());

    const timeDistribution = this.analyzeDateDistribution(dateResponses);

    return (
      <div style={{ width: '100%', height: 300 }}>
        <ResponsiveContainer>
          <BarChart data={timeDistribution}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey="period" />
            <YAxis />
            <Tooltip />
            <Legend />
            <Bar dataKey="count" fill="#8884d8" />
          </BarChart>
        </ResponsiveContainer>
      </div>
    );
  }

  private analyzeDateDistribution(dates: Date[]): { period: string; count: number }[] {
    const distribution: { [key: string]: number } = {};

    dates.forEach(date => {
      const period = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
      distribution[period] = (distribution[period] || 0) + 1;
    });

    return Object.entries(distribution)
      .map(([period, count]) => ({ period, count }))
      .sort((a, b) => a.period.localeCompare(b.period));
  }

  private renderTextChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const textResponses = results
      .map(result => fieldName ? String(result[fieldName] || '') : '')
      .map(text => question.type === 'richtext' ? this.htmlToText(text) : text)
      .filter((text: string) => text && text.trim().length > 0);

    if (textResponses.length === 0) {
      return <div>No text responses available</div>;
    }

    const lastResponses = [...textResponses].reverse().slice(0, 6);

    return (
      <div>
        <h4>Latest Responses</h4>
        <div className={styles.textResponsesContainer}>
          {lastResponses.map((response, index) => (
            <div key={index} className={styles.textResponse}>
              <p>{response}</p>
            </div>
          ))}
        </div>
      </div>
    );
  }

  private renderChoiceChart(question: IQuestion, results: any[]): React.ReactNode {
    const counts: { [key: string]: number } = {};
    const fieldName = question.internalName;

    results.forEach(result => {
      const value = fieldName ? result[fieldName] : undefined;
      const values: string[] = Array.isArray(value) ? value : value ? [value] : [];
      values.forEach(choice => {
        counts[choice] = (counts[choice] || 0) + 1;
      });
    });

    const data = Object.keys(counts).map(choice => ({
      name: choice,
      value: counts[choice]
    }));

    return (
      <div style={{ width: '100%', height: 300 }}>
        <ResponsiveContainer>
          <BarChart data={data}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey="name" />
            <YAxis />
            <Tooltip />
            <Legend />
            <Bar dataKey="value" fill="#8884d8" />
          </BarChart>
        </ResponsiveContainer>
      </div>
    );
  }

  private renderYesNoChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    let yesCount = 0;
    let noCount = 0;

    results.forEach(result => {
      if (fieldName && result[fieldName] === true) yesCount++;
      if (fieldName && result[fieldName] === false) noCount++;
    });

    const data = [
      { name: 'Yes', value: yesCount },
      { name: 'No', value: noCount }
    ];

    return (
      <div style={{ width: '100%', height: 300 }}>
        <ResponsiveContainer>
          <PieChart>
            <Pie data={data} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={80} fill="#8884d8" label />
            <Tooltip />
            <Legend />
          </PieChart>
        </ResponsiveContainer>
      </div>
    );
  }

  private renderRatingChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const subQuestions = question.subQuestions || [];
    const ratingOptions = question.ratingOptions || { min: 1, max: 5, labels: { low: 'Low', mid: 'Medium', high: 'High' } };

    const ratingData: { [key: string]: { [rating: string]: number } } = {};

    subQuestions.forEach(subQ => {
      ratingData[subQ.text] = {};
      for (let i = ratingOptions.min; i <= ratingOptions.max; i++) {
        ratingData[subQ.text][i] = 0;
      }
    });

    results.forEach(result => {
      const ratingValues = fieldName ? result[fieldName] : undefined;
      if (ratingValues && Array.isArray(ratingValues)) {
        ratingValues.forEach((rating: any) => {
          if (rating.Question && rating.Answer !== undefined) {
            const questionText = rating.Question;
            const answer = rating.Answer;
            if (ratingData[questionText] && answer > 0) { // skip N/A
              ratingData[questionText][answer] = (ratingData[questionText][answer] || 0) + 1;
            }
          }
        });
      }
    });

    const chartData = Object.keys(ratingData).map(questionText => {
      const dataPoint: any = { name: questionText };
      for (let i = ratingOptions.min; i <= ratingOptions.max; i++) {
        dataPoint[`rating${i}`] = ratingData[questionText][i] || 0;
      }
      return dataPoint;
    });

    return (
      <div style={{ width: '100%', height: 400 }}>
        <ResponsiveContainer>
          <BarChart data={chartData} layout="vertical">
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis type="number" />
            <YAxis dataKey="name" type="category" />
            <Tooltip />
            <Legend />
            {Array.from({ length: ratingOptions.max - ratingOptions.min + 1 }, (_, i) => {
              const rating = i + ratingOptions.min;
              return <Bar key={`rating${rating}`} dataKey={`rating${rating}`} name={`Rating ${rating}`} fill={`hsl(${220 + (i * 30)}, 70%, 60%)`} />;
            })}
          </BarChart>
        </ResponsiveContainer>
      </div>
    );
  }

  private renderNumberChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const values = results
      .map(result => fieldName ? result[fieldName] : undefined)
      .filter(value => value !== null && value !== undefined)
      .map(value => parseFloat(value));

    if (values.length === 0) {
      return <div>No data available</div>;
    }

    // Create histogram-like bins
    const min = Math.min(...values);
    const max = Math.max(...values);
    const binCount = 5; // Number of bins
    const binSize = (max - min) / binCount;

    const bins: { [key: string]: number } = {};

    for (let i = 0; i < binCount; i++) {
      const binStart = min + (i * binSize);
      const binEnd = binStart + binSize;
      const binLabel = `${binStart.toFixed(1)}-${binEnd.toFixed(1)}`;
      bins[binLabel] = 0;
    }

    values.forEach(value => {
      for (let i = 0; i < binCount; i++) {
        const binStart = min + (i * binSize);
        const binEnd = binStart + binSize;
        const binLabel = `${binStart.toFixed(1)}-${binEnd.toFixed(1)}`;

        if (value >= binStart && (value < binEnd || (i === binCount - 1 && value <= binEnd))) {
          bins[binLabel]++;
          break;
        }
      }
    });

    const data = Object.keys(bins).map(bin => ({
      name: bin,
      value: bins[bin]
    }));

    // Calculate statistics
    const sum = values.reduce((a, b) => a + b, 0);
    const avg = sum / values.length;
    const median = [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];

    return (
      <div>
        <div style={{ width: '100%', height: 300 }}>
          <ResponsiveContainer>
            <BarChart data={data}>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="name" />
              <YAxis />
              <Tooltip />
              <Legend />
              <Bar dataKey="value" fill="#8884d8" />
            </BarChart>
          </ResponsiveContainer>
        </div>
        <div className={styles.statisticsSummary}>
          <p>Average: {avg.toFixed(2)}</p>
          <p>Median: {median.toFixed(2)}</p>
          <p>Responses: {values.length}</p>
        </div>
      </div>
    );
  }

  private splitLanguages(text: string): { en: string; ar: string } {
    const [en, ar] = text.split('##');
    return { en: en?.trim() || '', ar: ar?.trim() || '' };
  }

  private renderText(text: string): React.ReactNode {
    if (!text.includes('##')) {
      // No separator found, return the original text
      return text;
    }

    const { en, ar } = this.splitLanguages(text);

    if (this.props.languageMode === 'both') {
      return `${en} / ${ar}`;
    }

    return en;
  }




  private async loadSurveyQuestions(): Promise<void> {
    if (!this.props.selectedList) {
      this.setState({
        error: "Please select a survey list in the web part properties.",
        loading: false
      });
      return;
    }

    try {
      this.setState({ loading: true, error: null });

      const listUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.props.selectedList ?? '')}')`;

      const listResponse = await this.props.context.spHttpClient.get(
        // Request AllowMultipleResponses in the select so we can know whether to show "Back to Survey"
        `${listUrl}?$select=BaseTemplate,Id,AllowMultipleResponses`,
        SPHttpClient.configurations.v1
      );

      if (!listResponse.ok) {
        this.setState({
          error: `The list '${this.props.selectedList}' doesn't exist or you don't have permission to access it.`,
          loading: false
        });
        return;
      }

      const listData = await listResponse.json();
      const isSurveyList = listData.BaseTemplate === 102;
      // Determine if the survey allows multiple responses per user
      const allowMultipleResponses = !!listData.AllowMultipleResponses;

      const fieldsResponse = await this.props.context.spHttpClient.get(
        `${listUrl}/fields`,
        SPHttpClient.configurations.v1
      );

      const fieldsData = await fieldsResponse.json();
      const excludedTypes = ['Computed', 'Attachments', 'ContentTypeId', 'Guid'];
      const questionFields = fieldsData.value.filter((field: any) => {
        if (field.Hidden ||
          excludedTypes.indexOf(field.TypeAsString) !== -1 ||
          field.InternalName.startsWith('_') ||
          field.InternalName === 'Title' ||
          field.InternalName === 'ContentType') {
          return false;
        }
        return isSurveyList
          ? (!field.ReadOnlyField || field.TypeAsString === 'PageSeparator')
          : field.FromBaseType === false;
      });

      // The list's /fields order doesn't follow "Change the order of questions"; the content type does.
      const fieldOrder = await this.getFieldOrder(listUrl);
      if (fieldOrder.length > 0) {
        const rank = (field: any): number => {
          const index = fieldOrder.indexOf(field.InternalName);
          return index === -1 ? fieldOrder.length : index;
        };
        questionFields.sort((a: any, b: any) => rank(a) - rank(b));
      }

      const questions: IQuestion[] = [];
      const lookupPromises: Promise<void>[] = [];
      const lookupData: { [key: string]: any[] } = {};
      const defaults: { [key: string]: any } = {};

      // SharePoint reports unset Number/Currency bounds as +/-1.79E+308.
      const toBound = (raw: any): number | undefined => {
        const n = parseFloat(raw);
        return isFinite(n) && Math.abs(n) < 1e308 ? n : undefined;
      };

      for (const field of questionFields) {
        const question: IQuestion = {
          id: field.Id,
          question: field.Title,
          type: 'text',
          internalName: field.InternalName,
          required: field.Required,
          entityPropertyName: field.EntityPropertyName
        };

        switch (field.TypeAsString) {
          case 'GridChoice':
            question.type = 'rating';
            question.subQuestions = (field.Choices || []).map((choice: string, index: number) => ({
              id: `subq_${index}`,
              text: choice
            }));
            question.ratingOptions = {
              min: field.GridStartNumber || 1,
              max: field.GridEndNumber || 5,
              labels: {
                low: field.GridTextRangeLow || 'Low',
                mid: field.GridTextRangeAverage || 'Medium',
                high: field.GridTextRangeHigh || 'High',
                na: field.GridNAOptionText || 'N/A'
              }
            };
            break;

          case 'Choice':
          case 'MultiChoice':
            question.type = field.TypeAsString === 'MultiChoice' ? 'multichoice' : 'choice';
            question.choices = field.Choices || [];
            question.choiceDisplayFormat = field.EditFormat;
            question.fillInChoice = !!field.FillInChoice;
            break;

          case 'Number':
          case 'Currency':
            question.type = field.TypeAsString === 'Currency' ? 'currency' : 'number';
            question.min = toBound(field.MinimumValue);
            question.max = toBound(field.MaximumValue);
            break;

          case 'DateTime':
            question.type = 'datetime';
            question.includeTime = field.DisplayFormat === 1;
            break;

          case 'Text':
            question.type = 'singlelinetext';
            question.maxLength = field.MaxLength || undefined;
            break;

          case 'Note':
            question.type = field.RichText ? 'richtext' : 'multilinetext';
            question.numberOfLines = field.NumberOfLines || undefined;
            break;

          case 'Boolean':
            question.type = 'yesno';
            break;

          case 'Lookup':
          case 'LookupMulti': {
            question.type = field.TypeAsString === 'LookupMulti' || field.AllowMultipleValues ? 'lookupmulti' : 'lookup';
            question.lookupList = String(field.LookupList || '').replace(/[{}]/g, '');
            question.lookupField = field.LookupField || 'Title';
            if (question.lookupList) {
              lookupPromises.push(
                this.fetchLookupItems(question.lookupList, question.lookupField || 'Title')
                  .then(items => { lookupData[field.Id] = items; })
              );
            }
            break;
          }

          case 'User':
          case 'UserMulti':
            question.type = 'person';
            question.allowMultiple = field.TypeAsString === 'UserMulti' || !!field.AllowMultipleValues;
            break;

          case 'URL':
            question.type = 'url';
            break;

          case 'TaxonomyFieldType':
          case 'TaxonomyFieldTypeMulti':
            question.type = 'managed_metadata';
            break;

          case 'PageSeparator':
            question.type = 'page_separator';
            break;

          case 'External':
          case 'BusinessData':
            question.type = 'external';
            break;

          default:
            if (field.Title && field.Title.toLowerCase().includes('page separator')) {
              question.type = 'page_separator';
            }
        }

        const defaultValue = this.getDefaultResponse(field, question);
        if (defaultValue !== undefined) defaults[question.id] = defaultValue;

        questions.push(question);
      }

      // Wait for lookups
      if (lookupPromises.length > 0) {
        await Promise.all(lookupPromises);
      }

      const questionsPerPage = this.props.questionsPerPage || 5;
      const nonSeparatorQuestions = questions.filter(q => q.type !== 'page_separator');
      const totalPages = Math.max(1, Math.ceil(nonSeparatorQuestions.length / questionsPerPage));

      this.defaultResponses = defaults;

      // Defaults must be in the first form render: date inputs are uncontrolled and read defaultValue once.
      this.setState(prev => ({
        questions,
        loading: false,
        totalPages,
        currentPage: 1,
        lookupData,
        allowMultipleResponses, // persist flag in state
        richTextFields: questions.filter(q => q.type === 'richtext').map(q => q.id),
        responses: {
          ...defaults,
          ...prev.responses
        }
      }));


    } catch (error) {
      // console.error('Error fetching survey questions:', error);
      this.setState({
        error: 'Failed to load survey questions. Check console for details.',
        loading: false
      });
    }
    this.setState({ loading: false });

  }

  private async getFieldOrder(listUrl: string): Promise<string[]> {
    try {
      const ctResponse = await this.props.context.spHttpClient.get(
        `${listUrl}/contenttypes?$select=StringId`,
        SPHttpClient.configurations.v1
      );
      if (!ctResponse.ok) return [];
      const contentTypeId = (await ctResponse.json()).value?.[0]?.StringId;
      if (!contentTypeId) return [];

      const linksResponse = await this.props.context.spHttpClient.get(
        `${listUrl}/contenttypes('${contentTypeId}')/fieldlinks?$select=Name`,
        SPHttpClient.configurations.v1
      );
      if (!linksResponse.ok) return [];
      return ((await linksResponse.json()).value || []).map((link: any) => link.Name);
    } catch {
      return [];
    }
  }

  private async fetchLookupItems(listId: string, fieldName: string): Promise<any[]> {
    try {
      const response = await this.props.context.spHttpClient.get(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items?$select=Id,${encodeURIComponent(fieldName)}&$top=5000`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) return [];
      return (await response.json()).value || [];
    } catch {
      return [];
    }
  }

  /** People picker keys are claims, so they must be resolved to site user IDs before saving. */
  private async resolveUserIds(people: IPersonaProps[]): Promise<number[]> {
    const ids: number[] = [];
    for (const person of people) {
      const logonName = String(person.id || '');
      if (!logonName) continue;
      const response = await this.props.context.spHttpClient.post(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/ensureuser`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            Accept: 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: JSON.stringify({ logonName })
        }
      );
      if (!response.ok) throw new Error(`Could not resolve user "${person.text || logonName}".`);
      const data = await response.json();
      if (data.Id) ids.push(data.Id);
    }
    return ids;
  }

  private htmlToText(html: string): string {
    return (new DOMParser().parseFromString(html || '', 'text/html').body.textContent || '').trim();
  }

  private isRichTextEmpty(html: string): boolean {
    return !/<img\b/i.test(html || '') && this.htmlToText(html) === '';
  }

  /** Maps a SharePoint field DefaultValue to the response shape used by renderInput. */
  private getDefaultResponse(field: any, question: IQuestion): any {
    const raw = field.DefaultValue;
    if (question.type === 'yesno') return raw === '1' || String(raw).toLowerCase() === 'true';
    if (raw === null || raw === undefined || raw === '') return undefined;

    switch (question.type) {
      case 'singlelinetext':
        return question.maxLength === undefined ? String(raw) : String(raw).slice(0, question.maxLength);
      case 'multilinetext':
      case 'richtext':
      case 'choice':
        return String(raw);
      case 'number':
      case 'currency': {
        const rawValue = String(raw);
        const numericValue = Number(rawValue);
        if (!isFinite(numericValue) ||
          (question.min !== undefined && question.max !== undefined && question.min > question.max)) {
          return rawValue;
        }

        const boundedValue = Math.max(
          question.min === undefined ? -Infinity : question.min,
          Math.min(question.max === undefined ? Infinity : question.max, numericValue)
        );
        return String(boundedValue);
      }
      case 'multichoice': {
        const choices = question.choices || [];
        const selectedIndexes: number[] = [];
        return String(raw).split(';#').filter(Boolean).map(choice => {
          const index = choices.findIndex((option, optionIndex) =>
            option === choice && selectedIndexes.indexOf(optionIndex) === -1);
          if (index === -1) return choice;
          selectedIndexes.push(index);
          return index;
        });
      }
      case 'datetime': {
        if (/^\[today\]$/i.test(String(raw).trim())) {
          const today = new Date();
          today.setHours(0, 0, 0, 0);
          return today;
        }
        const date = new Date(raw);
        return isNaN(date.getTime()) ? undefined : date;
      }
      default:
        return undefined;
    }
  }

  private formatDateInputValue(date: Date, includeTime: boolean): string {
    const pad = (n: number): string => n.toString().padStart(2, '0');
    const day = `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
    return includeTime ? `${day}T${pad(date.getHours())}:${pad(date.getMinutes())}` : day;
  }

  private syncDateCalendars(): void {
    const root = this.rootRef.current;
    if (!root || this.state.showResults) return;

    // The custom calendar sets input.value and fires native events, which React's onChange ignores.
    root.querySelectorAll<HTMLInputElement>('input[data-survey-date]').forEach(input => {
      if (input.dataset.surveyBound) return;
      input.dataset.surveyBound = 'true';
      input.addEventListener('change', () => {
        const raw = input.value;
        const date = raw ? new Date(raw.includes('T') ? raw : `${raw}T00:00:00`) : undefined;
        this.handleChange(input.name, date && !isNaN(date.getTime()) ? date : undefined);
      });
    });

    this.initializeDateCalendars(root);
  }

  private syncRichTextEditors(): void {
    const root = this.rootRef.current;
    const fields = this.state.richTextFields || [];
    if (!root || fields.length === 0 || this.state.showResults) return;
    this.ensureRichTextStyles();
    void this.initializeRichText(root, fields);
  }

  private handleChange = (questionId: string, value: any) => {
    this.setState(prevState => ({
      responses: {
        ...prevState.responses,
        [questionId]: value
      },
      dropdownOpen: {
        ...prevState.dropdownOpen,
        [questionId]: false // Close dropdown when value is selected
      }
    }), () => {
      const question = this.state.questions.find(q => q.id === questionId);
      if (question) {
        const error = this.getQuestionError(question, value);
        if (error) this.setFieldError(questionId, error);
        else this.clearFieldError(questionId);
      }
    });
  };

  private _toggleDropdown = (questionId: string): void => {
    if (this.state.submitting) return;

    this.setState(prevState => {
      const newDropdownOpen: { [key: string]: boolean } = {};
      // Close all other dropdowns
      Object.keys(prevState.dropdownOpen).forEach(id => {
        newDropdownOpen[id] = false;
      });
      // Toggle the clicked dropdown
      newDropdownOpen[questionId] = !prevState.dropdownOpen[questionId];
      return { dropdownOpen: newDropdownOpen };
    });
  };

  private _handleClickOutside = (event: MouseEvent): void => {
    let clickedOutside = true;
    Object.keys(this.dropdownRefs).forEach(questionId => {
      const ref = this.dropdownRefs[questionId];
      if (ref.current && ref.current.contains(event.target as Node)) {
        clickedOutside = false;
      }
    });

    if (clickedOutside) {
      this.setState(prevState => {
        const newDropdownOpen: { [key: string]: boolean } = {};
        Object.keys(prevState.dropdownOpen).forEach(id => {
          newDropdownOpen[id] = false;
        });
        return { dropdownOpen: newDropdownOpen };
      });
    }
  };

  private _getOrCreateRef = (questionId: string): React.RefObject<HTMLDivElement> => {
    if (!this.dropdownRefs[questionId]) {
      this.dropdownRefs[questionId] = React.createRef();
    }
    return this.dropdownRefs[questionId];
  };



  private handleSubmit = async () => {

    try {
      if (this.state.submitting || !this.validateQuestions(this.state.questions)) return;

      this.setState({ submitting: true, error: null });

      const digestResponse = await this.props.context.spHttpClient.post(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/contextinfo`,
        SPHttpClient.configurations.v1,
        {}
      );

      const digestData = await digestResponse.json();
      const requestDigest = digestData.FormDigestValue;

      const { responses, questions } = this.state;

      const itemData: any = {};
      let hasValidationError = false;
      let validationErrorMessage = '';
      let validationErrorQuestionId = '';

      // Validate required fields and min/max constraints
      for (const q of questions) {
        validationErrorQuestionId = q.id;

        // Skip page separators and types that can't be written as plain values through REST
        if (q.type === 'page_separator' || q.type === 'managed_metadata' || q.type === 'external') continue;

        // Check required fields
        if (q.required && (responses[q.id] === undefined || responses[q.id] === null || responses[q.id] === '' ||
          (Array.isArray(responses[q.id]) && responses[q.id].length === 0))) {
          hasValidationError = true;
          validationErrorMessage = `Required question "${q.question}" was not answered.`;
          break;
        }

        // Validate min/max for number fields
        if (q.type === 'number' && responses[q.id] !== undefined && responses[q.id] !== null) {
          const numValue = parseFloat(responses[q.id]);

          if (!isNaN(numValue)) {
            // Check min constraint
            if (q.min !== undefined && numValue < q.min) {
              hasValidationError = true;
              validationErrorMessage = `For question "${q.question}", value must be at least ${q.min}.`;
              break;
            }

            // Check max constraint
            if (q.max !== undefined && numValue > q.max) {
              hasValidationError = true;
              validationErrorMessage = `For question "${q.question}", value must be at most ${q.max}.`;
              break;
            }
          }
        }

        // Validate min/max for currency fields
        if (q.type === 'currency' && responses[q.id] !== undefined && responses[q.id] !== null) {
          const numValue = parseFloat(responses[q.id]);

          if (!isNaN(numValue)) {
            if (q.min !== undefined && numValue < q.min) {
              hasValidationError = true;
              validationErrorMessage = `For question "${q.question}", value must be at least $${q.min.toFixed(2)}.`;
              break;
            }
            if (q.max !== undefined && numValue > q.max) {
              hasValidationError = true;
              validationErrorMessage = `For question "${q.question}", value must be at most $${q.max.toFixed(2)}.`;
              break;
            }
          }
        }

        // Process and format field data for SharePoint
        if (q.internalName && responses[q.id] !== undefined && responses[q.id] !== null) {

          if (q.type === 'rating') {
            const answers = responses[q.id];
            const subQuestions = q.subQuestions || [];

            if (answers && subQuestions.length > 0) {
              itemData[q.internalName] = subQuestions.map(subQ => {
                const rawAnswer = answers[subQ.id];

                // No selection made
                if (!rawAnswer) {
                  return {
                    Question: subQ.text
                  };
                }

                // Handle N/A option
                if (rawAnswer.startsWith('1:') || rawAnswer === 'ctl11') {
                  return {
                    Question: subQ.text,
                    Answer: 0 // 0 represents N/A in SharePoint
                  };
                }

                // Handle rating values
                let ratingValue;

                if (rawAnswer.startsWith('0:')) {
                  ratingValue = parseInt(rawAnswer.split(':')[1], 10);
                } else if (rawAnswer.startsWith('ctl')) {
                  const match = rawAnswer.match(/ctl(\d+)/);
                  ratingValue = match ? parseInt(match[1], 10) : 1;
                } else {
                  ratingValue = parseInt(rawAnswer, 10);
                  if (isNaN(ratingValue)) ratingValue = 1;
                }

                return {
                  Question: subQ.text,
                  Answer: ratingValue
                };
              });
            }
          }

          else if (q.type === 'multichoice' && Array.isArray(responses[q.id])) {
            itemData[q.internalName] = responses[q.id].map((choice: number | string) =>
              typeof choice === 'number' ? (q.choices || [])[choice] : choice);
          }
          else if (q.type === 'person' && Array.isArray(responses[q.id])) {
            const userIds = await this.resolveUserIds(responses[q.id]);

            if (userIds.length > 0) {
              itemData[`${q.internalName}Id`] = q.allowMultiple ? userIds : userIds[0];
            } else if (q.required) {
              hasValidationError = true;
              validationErrorMessage = `Please select at least one person for "${q.question}"`;
              break;
            }
          }
          else if (q.type === 'datetime' && typeof responses[q.id] === 'object') {
            itemData[q.internalName] = responses[q.id].toISOString();
          }
          else if (q.type === 'lookup' && typeof responses[q.id] === 'object') {
            itemData[`${q.internalName}Id`] = responses[q.id].key;
          }
          else if (q.type === 'lookupmulti' && Array.isArray(responses[q.id])) {
            itemData[`${q.internalName}Id`] = responses[q.id];
          }
          else if (q.type === 'url') {
            const url = String(responses[q.id]?.Url || '').trim();
            if (url) {
              itemData[q.internalName] = { Url: url, Description: String(responses[q.id].Description || '').trim() || url };
            }
          }
          else if (q.type === 'richtext') {
            const html = String(responses[q.id]);
            if (!this.isRichTextEmpty(html)) {
              itemData[q.internalName] = html;
            }
          }
          else if (q.type === 'number' || q.type === 'currency') {
            if (responses[q.id] !== '') itemData[q.internalName] = Number(responses[q.id]);
          }
          else if (q.type === 'yesno') {
            itemData[q.internalName] = (responses[q.id] === true || responses[q.id] === false)
              ? responses[q.id]
              : null;
          }
          else {
            itemData[q.internalName] = responses[q.id];
          }

        }
      }


      if (hasValidationError) {
        this.setState({
          errors: { ...this.state.errors, [validationErrorQuestionId]: validationErrorMessage },
          currentPage: Math.floor(questions.filter(q => q.type !== 'page_separator').findIndex(q => q.id === validationErrorQuestionId) / (this.props.questionsPerPage || 5)) + 1,
          submitting: false
        });
        return;
      }

      if (Object.keys(itemData).length === 0) {
        this.setState({
          error: 'Please answer at least one question before submitting.',
          submitting: false
        });
        return;
      }



      // Debug what we're sending to SharePoint
      // console.log('Final data to be submitted:', JSON.stringify(itemData, null, 2));
      // console.log("All responses:", responses);

      const response = await this.props.context.spHttpClient.post(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(this.props.selectedList ?? '')}')/items`,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'odata-version': '',
            'X-RequestDigest': requestDigest,
            'IF-MATCH': '*'
          },
          body: JSON.stringify(itemData)
        }
      );

      // Check the response status
      // console.log('Response status:', response.status);

      if (response.ok) {
        // Get the survey response ID from the response
        const responseData = await response.json();
        const surveyResponseId = responseData.Id;

        // Get the user's email, falling back to UserPrincipalName for users with no email
        const userEmail = await this.resolveUserEmail();

        // Create SP instance for StarPoints service
        const sp = spfi(this.props.context.pageContext.web.absoluteUrl).using(SPFx(this.props.context));

        // Award star points for completing the survey
        try {
          // Get survey title from props or state
          const surveyTitle = this.props.selectedList || "Unknown Survey";

          await awardSurveyStarPoints(
            sp,
            userEmail,
            surveyResponseId,
            surveyTitle
          );

          // Star points success log - keep active
          // console.log(`Star points awarded to ${userEmail} for survey "${surveyTitle}"`);
        } catch (err) {
          // Star points error log - keep active
          // console.error("Failed to award survey star points:", err);
        }

        this.setState({
          submitted: true,
          submitting: false,
          responses: { ...this.defaultResponses }
        });

        // Instead of redirecting, load and show results inline.
        // ORIGINAL: window.location.href = `/sites/ZiadFirstSite/SitePages/Results.aspx?list=${encodeURIComponent(this.props.selectedList ?? '')}`;
        await this.fetchSurveyResults();
        this.setState({ showResults: true });

      } else {
        let errorMessage = 'Failed to submit survey.';
        try {
          const errorData = await response.json();
          // console.error('Full error response:', errorData);
          errorMessage = errorData.error?.message?.value || errorData.odata?.error?.message?.value || errorMessage;
          // console.error('Error submitting survey:', errorData);
        } catch (e) {
          // console.error('Error parsing error response:', e);
        }

        this.setState({
          error: errorMessage,
          submitting: false
        });
      }
    } catch (error) {

      // console.error('Error during survey submission:', error);
      this.setState({
        error: error instanceof Error ? error.message : 'An error occurred while submitting the survey.',
        submitting: false
      });
    }

  };



  private getQuestionError(question: IQuestion, value: any): string | null {
    if (question.type === 'page_separator' || question.type === 'managed_metadata' || question.type === 'external') return null;
    const empty = value === undefined || value === null ||
      (typeof value === 'string' && value.trim() === '') ||
      (Array.isArray(value) && value.length === 0) ||
      (question.type === 'richtext' && this.isRichTextEmpty(String(value))) ||
      (question.type === 'url' && !String(value?.Url || '').trim());
    if (empty) return question.required ? 'This field is required.' : null;
    if (question.type === 'url' && !/^https?:\/\/\S+$/i.test(String(value.Url).trim())) {
      return 'Please enter a valid URL starting with http:// or https://.';
    }
    if (question.type === 'rating' && question.required &&
      question.subQuestions?.some(subQuestion => !value[subQuestion.id])) {
      return 'Please answer each row.';
    }
    if (question.type === 'number' || question.type === 'currency') {
      const numericValue = Number(value);
      if (!isFinite(numericValue)) return 'Please enter a valid number.';
      const format = (bound: number): string => question.type === 'currency' ? '$' + bound.toFixed(2) : String(bound);
      if (question.min !== undefined && numericValue < question.min) return 'Value must be at least ' + format(question.min) + '.';
      if (question.max !== undefined && numericValue > question.max) return 'Value must be at most ' + format(question.max) + '.';
    }
    return null;
  }

  private validateQuestions(questions: IQuestion[]): boolean {
    const errors = { ...this.state.errors };
    const invalidQuestions = questions.filter(question => {
      const error = this.getQuestionError(question, this.state.responses[question.id]);
      if (error) errors[question.id] = error;
      else delete errors[question.id];
      return !!error;
    });
    const fields = this.state.questions.filter(question => question.type !== 'page_separator');
    const currentPage = invalidQuestions.length > 0
      ? Math.floor(fields.findIndex(question => question.id === invalidQuestions[0].id) / (this.props.questionsPerPage || 5)) + 1
      : this.state.currentPage;
    this.setState({ errors, currentPage });
    return invalidQuestions.length === 0;
  }

  // Smooth scroll to the top of the page.
  // SharePoint modern pages scroll inside contentScrollRegion (not window).
  //
  // Why the height lock: when the next page has fewer items (e.g. the last page) the
  // document gets shorter during re-render, which clamps the scroll position. So before
  // the page changes we pin the listing's current height (min-height), animate to the
  // top, and release the pin as soon as we're there (scrollPageToTop always ends at 0,
  // so releasing can never leave the user in the middle of the page).
  private scrollLockToken = 0;

  private lockListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = `${root.offsetHeight}px`;
  };

  private releaseListingHeight = (): void => {
    const root = this.rootRef.current;
    if (root) root.style.minHeight = '';
  };

  private getScrollRegion = (): HTMLElement | null =>
    document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;

  // Sets a scroll position instantly, even if the page has CSS `scroll-behavior: smooth`
  // (which would otherwise turn every per-frame write into its own animation).
  private setScrollTopInstant = (el: HTMLElement | null, top: number): void => {
    if (el) {
      el.scrollTo({ top, behavior: 'instant' as ScrollBehavior });
    } else {
      window.scrollTo({ top, left: 0, behavior: 'instant' as ScrollBehavior });
    }
  };

  // Smooth scroll to top, driven by our own requestAnimationFrame loop instead of the
  // browser's `behavior: 'smooth'`.
  private scrollPageToTop = (): void => {
    const token = ++this.scrollLockToken;
    const region = this.getScrollRegion();
    const startedAt = Date.now();
    const MAX_MS = 1500;           // safety: never run longer than this
    let lastTs = startedAt;
    let userAborted = false;

    const onUserInput = () => { userAborted = true; };
    window.addEventListener('touchstart', onUserInput, { passive: true });
    window.addEventListener('wheel', onUserInput, { passive: true });

    const finish = (snapToTop: boolean) => {
      window.removeEventListener('touchstart', onUserInput);
      window.removeEventListener('wheel', onUserInput);
      if (snapToTop) {
        this.setScrollTopInstant(region, 0);
        this.setScrollTopInstant(null, 0);
      }
      if (token === this.scrollLockToken) this.releaseListingHeight();
    };

    const step = () => {
      if (token !== this.scrollLockToken) { finish(false); return; }
      if (userAborted) { finish(false); return; }

      const now = Date.now();
      const dt = Math.min(64, now - lastTs);
      lastTs = now;

      const regionTop = region ? region.scrollTop : 0;
      const windowTop = window.pageYOffset || document.documentElement.scrollTop || 0;

      if (regionTop <= 1 && windowTop <= 1) { finish(true); return; }
      if (now - startedAt > MAX_MS) { finish(true); return; }

      const k = 1 - Math.exp(-dt / 90);
      const ease = (pos: number) => Math.max(0, pos - Math.max(pos * k, Math.min(pos, 2)));

      if (region && regionTop > 1) this.setScrollTopInstant(region, ease(regionTop));
      if (windowTop > 1) this.setScrollTopInstant(null, ease(windowTop));

      window.requestAnimationFrame(step);
    };

    window.requestAnimationFrame(step);
  };

  // Mobile pager: viewport <= 767px (Bootstrap "md" breakpoint).
  private isMobilePager = (): boolean => {
    const w = typeof window !== 'undefined' ? window.innerWidth : 1024;
    return w <= 767;
  };

  private nextPage = () => {
    if (this.state.submitting || !this.validateQuestions(this.getCurrentPageQuestions())) return;
    const scrollToTop = this.isMobilePager();
    if (scrollToTop) this.lockListingHeight();
    this.setState(prevState => ({
      currentPage: Math.min(prevState.currentPage + 1, prevState.totalPages)
    }), () => {
      if (scrollToTop) this.scrollPageToTop();
    });
  };

  private prevPage = () => {
    const scrollToTop = this.isMobilePager();
    if (scrollToTop) this.lockListingHeight();
    this.setState(prevState => ({
      currentPage: Math.max(prevState.currentPage - 1, 1)
    }), () => {
      if (scrollToTop) this.scrollPageToTop();
    });
  };

  private getCurrentPageQuestions(): IQuestion[] {
    const { questions, currentPage } = this.state;
    const questionsPerPage = this.props.questionsPerPage || 5;

    // Filter out page separators for pagination
    const nonSeparatorQuestions = questions.filter(q => q.type !== 'page_separator');

    const startIndex = (currentPage - 1) * questionsPerPage;
    const endIndex = Math.min(startIndex + questionsPerPage, nonSeparatorQuestions.length);

    // Convert start/end indexes from non-separator questions to actual questions array indexes
    const actualStartIndex = this.getActualQuestionIndex(startIndex);
    const actualEndIndex = this.getActualQuestionIndex(endIndex - 1) + 1;

    return questions.slice(actualStartIndex, actualEndIndex);
  }

  // Helper method to map non-separator index to actual index
  private getActualQuestionIndex(nonSeparatorIndex: number): number {
    const { questions } = this.state;
    let actualIndex = 0;
    let nonSeparatorCount = 0;

    for (let i = 0; i < questions.length; i++) {
      if (questions[i].type !== 'page_separator') {
        if (nonSeparatorCount === nonSeparatorIndex) {
          actualIndex = i;
          break;
        }
        nonSeparatorCount++;
      }
    }

    return actualIndex;
  }
  // private handleShowResults = async (): Promise<void> => {
  //   this.setState({ loading: true, error: null });
  //   try {
  //     // Always load questions (needed for chart structure)
  //     await this.loadSurveyQuestions();
  //     await this.fetchSurveyResults();
  //     this.setState({ showResults: true, loading: false });
  //   } catch (error) {
  //     this.setState({ 
  //       error: 'Failed to load results. Please try again later.',
  //       loading: false
  //     });
  //   }
  // };

  public componentWillUnmount(): void {
    document.removeEventListener('click', this._handleClickOutside);
    this.activeRichTextRoots.forEach(mount => ReactDOM.unmountComponentAtNode(mount));
    this.activeRichTextRoots.clear();
  }

  public render(): React.ReactNode {
    // console.log('Current state in render:', this.state);

    const { loading, error, currentPage, totalPages, questions, showResults  /** submitted, **/ } = this.state;
    const { selectedList } = this.props;

    const renderPaginationArrow = (direction: 'left' | 'right') => (
      <svg
        width="12"
        height="12"
        viewBox="0 0 12 12"
        fill="none"
        xmlns="http://www.w3.org/2000/svg"
        className={`pagination-button__icon pagination-button__icon--${direction}`}
        aria-hidden="true"
      >
        <path
          d="M4.04762 1.5L3.5 2.052L7.41667 6L3.5 9.948L4.04762 10.5L8.2381 6.276L8.5 6L8.2381 5.724L4.04762 1.5Z"
          fill="currentColor"
          transform={direction === 'left' ? 'matrix(-1 0 0 1 12 0)' : undefined}
        />
      </svg>
    );

    if (loading) return <div>Loading...</div>;

    if (error) {
      return (
        <div className={styles.survey}>
          <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>
          <PrimaryButton
            text="Retry"
            onClick={() => {
              this.setState({ loading: true, error: null });
              void this.componentDidMount();
            }}
            style={{ marginTop: 20, display: 'block', margin: '20px auto' }}
          />
        </div>
      );
    }

    if (!selectedList) {
      return (
        <div className={styles.survey}>
          <MessageBar messageBarType={MessageBarType.warning}>
            Please configure the survey by selecting a list in the web part properties.
          </MessageBar>
        </div>
      );
    }

    // Show results view (now renders inline charts)
    if (showResults) {
      return this.renderSurveyResults();
    }


    // Show survey form view
    const isArabic = typeof window !== 'undefined'
      ? (/\/arabic(\/|$)/i.test(window.location.pathname) || document.documentElement.dir === 'rtl' || (!!document.documentElement.lang && document.documentElement.lang.toLowerCase().startsWith('ar')))
      : false;
    const currentQuestions = this.getCurrentPageQuestions();
    const isFirstPage = currentPage === 1;
    const isLastPage = currentPage === totalPages;
    const needsPagination = totalPages > 1;
    const nonSeparatorQuestions = questions.filter(q => q.type !== 'page_separator');
    const isSurveyValid = nonSeparatorQuestions.length > 0 &&
      nonSeparatorQuestions.every(question => !this.getQuestionError(question, this.state.responses[question.id]));

    return (
      <div ref={this.rootRef} className={styles.survey}>
        {/* <h2>{selectedList}</h2> */}

        {/* Show Results button */}
        {/* <DefaultButton
          text="Show Results"
          onClick={this.handleShowResults}
          style={{ marginBottom: 20 }}
        /> */}

        {currentQuestions.length === 0 ? (
          <MessageBar messageBarType={MessageBarType.warning}>
            No survey questions found in the selected list.
          </MessageBar>
        ) : (
          <form className={styles.formContainer}>
            {currentQuestions.map((q, index) => {
              if (q.type === 'page_separator') {
                return <div key={q.id} className={styles.pageSeparator}><hr /></div>;
              }

              const questionIndex = nonSeparatorQuestions.findIndex(nq => nq.id === q.id);
              const questionNumber = questionIndex + 1;

              return (
                <div key={q.id} className={styles.question}>
                  <label>
                    <strong>
                      {questionNumber}. {this.renderText(q.question)}
                      {q.required && <span className={styles.required}> *</span>}
                    </strong>
                  </label>
                  <div
                    className={this.state.errors[q.id] ? 'field-has-error' : undefined}
                    role="group"
                    aria-label={q.question}
                    aria-invalid={!!this.state.errors[q.id]}
                    aria-describedby={this.state.errors[q.id] ? 'survey-error-' + q.id : undefined}
                  >
                    {this.renderInput(q, this.state.responses[q.id])}
                  </div>
                  {this.state.errors[q.id] && (
                    <div id={'survey-error-' + q.id} className="dynamic-error" role="alert">
                      {this.state.errors[q.id]}
                    </div>
                  )}
                </div>
              );
            })}

            <div className={`${styles.paginationControls} custom-pagination`}>
              {needsPagination && !isFirstPage && (
                <button
                  type="button"
                  className="contact-submit-btn"
                  onClick={this.prevPage}
                  disabled={this.state.submitting}
                >
                  {renderPaginationArrow('left')}
                  <span className="pagination-button__label">{isArabic ? 'السابق' : 'Previous'}</span>
                </button>
              )}

              {needsPagination && this.isMobilePager() && (
                <div
                  className="d-flex align-items-center justify-content-center"
                  style={{ color: '#002F70', fontWeight: 700, fontSize: '16px', whiteSpace: 'nowrap', flex: '1 1 auto' }}
                >
                  {isArabic ? `صفحة ${currentPage} من ${totalPages}` : `Page ${currentPage} of ${totalPages}`}
                </div>
              )}

              {isLastPage ? (
                <button
                  type="button"
                  className={`contact-submit-btn${isSurveyValid ? '' : ' disabled'}`}
                  onClick={this.handleSubmit}
                  disabled={this.state.submitting}
                >
                  <span>{this.state.submitting ? (isArabic ? 'جارٍ الإرسال…' : 'Submitting\u2026') : (isArabic ? 'إرسال' : 'Submit')}</span>
                </button>
              ) : (
                needsPagination && (
                  <button
                    type="button"
                    className="contact-submit-btn"
                    onClick={this.nextPage}
                    disabled={this.state.submitting}
                  >
                    <span className="pagination-button__label">{isArabic ? 'التالي' : 'Next'}</span>
                    {renderPaginationArrow('right')}
                  </button>
                )
              )}
            </div>

            {needsPagination && !this.isMobilePager() && (
              <div className={styles.pageIndicator}>
                {isArabic ? `صفحة ${currentPage} من ${totalPages}` : `Page ${currentPage} of ${totalPages}`}
              </div>
            )}
          </form>
        )}
      </div>
    );
  }


  private setFieldError = (questionId: string, errorMessage: string) => {
    this.setState(prevState => ({
      errors: {
        ...prevState.errors,
        [questionId]: errorMessage
      }
    }));
  };

  private clearFieldError = (questionId: string) => {
    this.setState(prevState => {
      const errors = { ...prevState.errors };
      delete errors[questionId];
      return { errors };
    });
  };


  private renderInput(question: IQuestion, value: any): React.ReactNode {
    // console.log(`Rendering "${question.question}" with min=${question.min}, max=${question.max}, value=${value}`);

    // console.log(`Rendering input for ${question.question}:`, value);

    switch (question.type) {
      case 'singlelinetext':
        return (
          <TextField
            value={value || ''}
            onChange={(_, newValue) => this.handleChange(question.id, newValue)}
            className={styles.textInput}
            placeholder="Enter your answer"
            maxLength={question.maxLength}
            aria-required={question.required}
          />
        );

      case 'multilinetext':
        return (
          <TextField
            value={value || ''}
            onChange={(_, newValue) => this.handleChange(question.id, newValue)}
            className={styles.textInput}
            placeholder="Enter your answer"
            multiline
            rows={question.numberOfLines || 4}
            aria-required={question.required}
          />
        );

      case 'choice': {
        const choices = question.choices || [];
        const selectedChoice = value || '';
        const isOpen = this.state.dropdownOpen[question.id] || false;
        const dropdownRef = this._getOrCreateRef(question.id);

        // Handle language splitting for choices
        const getChoiceText = (choice: string): string => {
          if (choice.includes('##')) {
            const { en, ar } = this.splitLanguages(choice);
            return this.props.languageMode === 'both' ? `${en} / ${ar}` : en;
          }
          return choice;
        };

        const isCustomChoice = !!selectedChoice && choices.indexOf(selectedChoice) === -1;
        const displayValue = selectedChoice && !isCustomChoice ? getChoiceText(selectedChoice) : '-- Choose an option --';
        const isPlaceholder = !selectedChoice || isCustomChoice;

        return (
          <div ref={dropdownRef} style={{ position: 'relative', width: '100%' }}>
            {question.choiceDisplayFormat === 1 ? (
              <div className={styles.choiceOptions} role="radiogroup" aria-label={question.question}>
                {choices.map((choice, index) => (
                  <label className={styles.choiceOption} key={index}>
                    <input
                      type="radio"
                      name={question.id}
                      value={choice}
                      checked={selectedChoice === choice}
                      onChange={() => this.handleChange(question.id, choice)}
                      disabled={this.state.submitting}
                      aria-required={question.required}
                    />
                    {getChoiceText(choice)}
                  </label>
                ))}
              </div>
            ) : (
              <div className={`custom-dropdown ${isOpen ? 'custom-dropdown--open' : ''} ${this.state.submitting ? 'custom-dropdown--disabled' : ''}`}>
                <button
                  type="button"
                  className="custom-dropdown__button"
                  onClick={() => this._toggleDropdown(question.id)}
                  disabled={this.state.submitting}
                  aria-expanded={isOpen}
                  aria-haspopup="listbox"
                >
                  <span className={`custom-dropdown__value ${isPlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                    {displayValue}
                  </span>
                  <span className="custom-dropdown__arrow">
                    <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                      <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                    </svg>
                  </span>
                </button>
                {isOpen && (
                  <div className="custom-dropdown__menu">
                    <ul className="custom-dropdown__list" role="listbox">
                      {choices.map((choice, index) => {
                        const choiceText = getChoiceText(choice);
                        const isSelected = selectedChoice === choice;
                        return (
                          <li
                            key={index}
                            className={`custom-dropdown__item ${isSelected ? 'custom-dropdown__item--selected' : ''}`}
                            onClick={() => this.handleChange(question.id, choice)}
                            role="option"
                            aria-selected={isSelected}
                          >
                            {choiceText}
                          </li>
                        );
                      })}
                    </ul>
                  </div>
                )}
              </div>
            )}
            {question.fillInChoice && (
              <TextField
                value={isCustomChoice ? selectedChoice : ''}
                onChange={(_, newValue) => this.handleChange(question.id, newValue || '')}
                className={styles.textInput}
                placeholder="Or specify your own value"
                disabled={this.state.submitting}
              />
            )}
          </div>
        );
      }

      // In the renderInput method, for the rating case:
      case 'rating': {
        const scaleColumns = (() => {
          const ratingOptions = question.ratingOptions;
          if (!ratingOptions) {
            return [];
          }

          const { min = 1, max = 5, labels } = ratingOptions;
          const columns: Array<{ key: string; label: string; value: number }> = [];

          if (labels?.low) {
            columns.push({ key: 'low', label: labels.low, value: min });
          }

          if (labels?.mid) {
            const midValue = min + Math.round((max - min) / 2);
            columns.push({ key: 'mid', label: labels.mid, value: midValue });
          }

          if (labels?.high) {
            columns.push({ key: 'high', label: labels.high, value: max });
          }

          // Fallback: if no labels provided, show every numeric step
          if (columns.length === 0) {
            return Array.from({ length: max - min + 1 }, (_, i) => ({
              key: `value-${i}`,
              label: `${min + i}`,
              value: min + i
            }));
          }

          return columns;
        })();

        return (
          <div className="rating-table-container">
            <table className="rating-table">
              <thead className="rating-table__head">
                <tr className="rating-table__header-row">
                  <th className="rating-table__heading rating-table__heading--question"></th>
                  {scaleColumns.map(column => (
                    <th className="rating-table__heading" key={column.key}>
                      {column.label}
                    </th>
                  ))}
                  {question.ratingOptions?.labels?.na && (
                    <th className="rating-table__heading rating-table__heading--na">
                      {question.ratingOptions?.labels?.na}
                    </th>
                  )}
                </tr>
              </thead>
              <tbody className="rating-table__body">
                {question.subQuestions?.map((subQ: IRatingSubQuestion) => (
                  <tr className="rating-table__row" key={subQ.id}>
                    <td className="rating-table__question">{this.renderText(subQ.text)}</td>
                    {scaleColumns.map(column => (
                      <td className="rating-table__cell" key={column.key}>
                        <label className="rating-table__option">
                          <input
                            className="rating-table__radio"
                            type="radio"
                            name={`${question.id}_${subQ.id}`}
                            value={`0:${column.value}`}
                            checked={value?.[subQ.id]?.startsWith(`0:${column.value}`)}
                            onChange={() => {
                              const newValues = { ...(value || {}) };
                              newValues[subQ.id] = `0:${column.value}`;
                              this.handleChange(question.id, newValues);
                            }}
                          />
                        </label>
                      </td>
                    ))}
                    {question.ratingOptions?.labels?.na && (
                      <td className="rating-table__cell rating-table__cell--na">
                        <label className="rating-table__option">
                          <input
                            className="rating-table__radio"
                            type="radio"
                            name={`${question.id}_${subQ.id}`}
                            value="1:na"
                            checked={value?.[subQ.id]?.startsWith('1:')}
                            onChange={() => {
                              const newValues = { ...(value || {}) };
                              newValues[subQ.id] = '1:na';
                              this.handleChange(question.id, newValues);
                            }}
                          />
                        </label>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      }

      case 'number': {
        const currentValue =
          value === undefined || value === null ? '' : value.toString();

        const handleNumberChange = (event: React.ChangeEvent<HTMLInputElement>) => {
          this.handleChange(question.id, event.target.value);
        };

        return (
          <div className="survey-number-input-wrapper">
            <input
              type="number"
              className="survey-number-input"
              value={currentValue}
              onChange={handleNumberChange}
              aria-required={question.required}
              placeholder="0"
              min={question.min}
              max={question.max}
            />
            {question.min !== undefined && question.max !== undefined && (
              <div className={styles.validationHint}>
                {/* Enter a value between {question.min} and {question.max} */}
              </div>
            )}
            {question.min !== undefined && question.max === undefined && (
              <div className={styles.validationHint}>
                Minimum value: {question.min}
              </div>
            )}
            {question.min === undefined && question.max !== undefined && (
              <div className={styles.validationHint}>
                Maximum value: {question.max}
              </div>
            )}
          </div>
        );
      }

      case 'currency':
        return (
          <div className={styles.currencyContainer}>
            {/* <span className={styles.currencySymbol}>$</span> */}
            <TextField
              value={value !== undefined ? value.toString() : ''}
              onChange={(_, newValue) => {
                if (newValue === '' || (newValue && /^\d+(\.\d{0,2})?$/.test(newValue))) {
                  this.handleChange(question.id, newValue);
                }
              }}
              className={styles.currencyInput}
              placeholder="0.00"
              required={question.required}
            />

            {question.min !== undefined && question.max !== undefined && (
              <div className={styles.validationHint}>
                {/* Enter a value between ${question.min.toFixed(2)} and ${question.max.toFixed(2)} */}
              </div>
            )}
            {question.min !== undefined && question.max === undefined && (
              <div className={styles.validationHint}>
                Minimum value: ${question.min.toFixed(2)}
              </div>
            )}
            {question.min === undefined && question.max !== undefined && (
              <div className={styles.validationHint}>
                Maximum value: ${question.max.toFixed(2)}
              </div>
            )}
          </div>
        );

      case 'datetime': {
        const currentDate = value instanceof Date ? value : undefined;
        // Uncontrolled on purpose: initializeDateCalendars wraps this input and writes its value.
        return (
          <div className="survey-datetime-input">
            <input
              type={question.includeTime ? 'datetime-local' : 'date'}
              name={question.id}
              data-survey-date="true"
              className={`survey-date-input ${styles.dateInput}`}
              defaultValue={currentDate ? this.formatDateInputValue(currentDate, !!question.includeTime) : ''}
              disabled={this.state.submitting}
              aria-required={question.required}
            />
          </div>
        );
      }

      case 'lookup': {
        const lookupItems = this.state.lookupData[question.id] || [];
        const selectedLookup = value;
        const lookupIsOpen = this.state.dropdownOpen[question.id] || false;
        const lookupRef = this._getOrCreateRef(question.id);

        const selectedLookupItem = lookupItems.find((item: { Id: number }) => item.Id === selectedLookup?.key);
        const lookupDisplayValue = selectedLookupItem
          ? selectedLookupItem[question.lookupField || 'Title']
          : '-- Select a value --';
        const lookupIsPlaceholder = !selectedLookupItem;

        return (
          <div ref={lookupRef} style={{ position: 'relative', width: '100%' }}>
            <div className={`custom-dropdown ${lookupIsOpen ? 'custom-dropdown--open' : ''} ${this.state.submitting ? 'custom-dropdown--disabled' : ''}`}>
              <button
                type="button"
                className="custom-dropdown__button"
                onClick={() => this._toggleDropdown(question.id)}
                disabled={this.state.submitting}
                aria-expanded={lookupIsOpen}
                aria-haspopup="listbox"
              >
                <span className={`custom-dropdown__value ${lookupIsPlaceholder ? 'custom-dropdown__value--placeholder' : ''}`}>
                  {lookupDisplayValue}
                </span>
                <span className="custom-dropdown__arrow">
                  <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                  </svg>
                </span>
              </button>
              {lookupIsOpen && (
                <div className="custom-dropdown__menu">
                  <ul className="custom-dropdown__list" role="listbox">
                    {lookupItems.map((item: { Id: number;[key: string]: unknown }, index: number) => {
                      const itemText = item[question.lookupField || 'Title'] as string;
                      const isSelected = selectedLookup?.key === item.Id;
                      return (
                        <li
                          key={index}
                          className={`custom-dropdown__item ${isSelected ? 'custom-dropdown__item--selected' : ''}`}
                          onClick={() => this.handleChange(question.id, { key: item.Id, text: itemText })}
                          role="option"
                          aria-selected={isSelected}
                        >
                          {itemText}
                        </li>
                      );
                    })}
                  </ul>
                </div>
              )}
            </div>
          </div>
        );
      }

      case 'yesno':
        return (
          <div className={styles.choiceOptions} role="radiogroup" aria-label={question.question}>
            {[true, false].map(option => (
              <label className={styles.choiceOption} key={String(option)}>
                <input
                  type="radio"
                  name={question.id}
                  value={String(option)}
                  checked={value === option}
                  onChange={() => this.handleChange(question.id, option)}
                  disabled={this.state.submitting}
                  aria-required={question.required}
                />
                {option ? 'Yes' : 'No'}
              </label>
            ))}
          </div>
        );

      case 'person':
        return (
          <NormalPeoplePicker
            onResolveSuggestions={this._onFilterChanged}
            selectedItems={value || []}
            onChange={(items) => this.handleChange(question.id, items)}
            className={styles.peoplePicker}
            resolveDelay={300}
            itemLimit={question.allowMultiple ? undefined : 1}
            disabled={this.state.submitting}
            aria-required={question.required}
            // ariaLabel={question.question}
            inputProps={{ placeholder: "Select person(s)..." }}
          />
        );
      case 'multichoice': {
        const choices = question.choices || [];
        const selected: Array<number | string> = Array.isArray(value) ? value : [];
        const fillInValue = selected.find(item => typeof item === 'string') as string || '';
        return (
          <div className="survey-multichoice">
            {choices.map((choice, index) => (
              <Checkbox
                key={`${question.id}-${index}`}
                label={String(this.renderText(choice))}
                checked={selected.indexOf(index) !== -1}
                disabled={this.state.submitting}
                className={styles.checkbox}
                onChange={(_, checked) => {
                  const others = selected.filter(item => item !== index);
                  this.handleChange(question.id, checked ? [...others, index] : others);
                }}
              />
            ))}
            {question.fillInChoice && (
              <TextField
                value={fillInValue}
                onChange={(_, newValue) => {
                  const kept = selected.filter(item => typeof item === 'number');
                  this.handleChange(question.id, newValue ? [...kept, newValue] : kept);
                }}
                className={styles.textInput}
                placeholder="Or specify your own value"
                disabled={this.state.submitting}
              />
            )}
          </div>
        );
      }

      case 'lookupmulti': {
        const lookupItems = this.state.lookupData[question.id] || [];
        const selectedIds: number[] = Array.isArray(value) ? value : [];
        return (
          <div className="survey-lookupmulti">
            {lookupItems.map((item: { Id: number;[key: string]: unknown }) => (
              <Checkbox
                key={item.Id}
                label={String(item[question.lookupField || 'Title'] ?? '')}
                checked={selectedIds.indexOf(item.Id) !== -1}
                disabled={this.state.submitting}
                className={styles.checkbox}
                onChange={(_, checked) => {
                  const others = selectedIds.filter(id => id !== item.Id);
                  this.handleChange(question.id, checked ? [...others, item.Id] : others);
                }}
              />
            ))}
          </div>
        );
      }

      case 'richtext':
        // initializeRichText replaces this textarea (matched by name) with the rich text editor.
        return (
          <div className="survey-richtext-field">
            <textarea
              name={question.id}
              id={question.id}
              className="form-control"
              rows={4}
              defaultValue={value || ''}
              placeholder="Enter your answer..."
              style={{ display: 'none' }}
            />
          </div>
        );

      case 'url': {
        const link = value || {};
        return (
          <div className="survey-url-input">
            <TextField
              value={link.Url || ''}
              onChange={(_, newValue) => this.handleChange(question.id, { ...link, Url: newValue || '' })}
              className={styles.textInput}
              placeholder="https://"
              disabled={this.state.submitting}
            />
            <TextField
              value={link.Description || ''}
              onChange={(_, newValue) => this.handleChange(question.id, { ...link, Description: newValue || '' })}
              className={styles.textInput}
              placeholder="Description (optional)"
              disabled={this.state.submitting}
            />
          </div>
        );
      }

      case 'managed_metadata':
        return (
          <TextField
            value={value || ''}
            className={styles.textInput}
            placeholder="Managed metadata"
            disabled={true}
            description="Managed metadata answers are not supported in this web part"
          />
        );

      case 'external':
        // Basic implementation for external data
        return (
          <TextField
            value={value || ''}
            onChange={(_, newValue) => this.handleChange(question.id, newValue)}
            className={styles.textInput}
            placeholder="Enter external data"
            required={question.required}
            disabled={true}
            description="External data field - functionality limited in this implementation"
          />
        );

      default:
        return (
          <TextField
            value={value || ''}
            onChange={(_, newValue) => this.handleChange(question.id, newValue)}
            className={styles.textInput}
            placeholder="Enter your answer"
            required={question.required}
          />
        );


    }


  }

  // Helper method for people picker
  private _onFilterChanged = async (filterText: string): Promise<IPersonaProps[]> => {
    if (!filterText || filterText.length < 2) return [];

    try {
      const response = await this.props.context.spHttpClient.post(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser`,
        SPHttpClient.configurations.v1,
        {
          headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
          body: JSON.stringify({
            queryParams: {
              AllowEmailAddresses: true,
              AllowMultipleEntities: false,
              AllUrlZones: false,
              MaximumEntitySuggestions: 50,
              PrincipalSource: 15,
              PrincipalType: 1,
              QueryString: filterText
            }
          })
        }
      );

      if (!response.ok) return [];

      const data = await response.json();
      interface IPeoplePickerUser {
        id: string;
        text: string;
        secondaryText: string;
        imageInitials: string;
        imageUrl: string;
      }

      interface IClientPeoplePickerUser {
        Key: string;
        DisplayText: string;
        Description: string;
        EntityData: {
          Email: string;
        };
      }

      const users: IClientPeoplePickerUser[] = JSON.parse(data.value || '[]');
      return users.map((user): IPeoplePickerUser => ({
        id: user.Key,
        text: user.DisplayText,
        secondaryText: user.Description,
        imageInitials: user.DisplayText.split(' ').map(n => n[0]).join(''),
        imageUrl: `/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(user.EntityData?.Email || '')}`
      }));
    } catch (error) {
      // console.error('People picker error:', error);
      return [];
    }
  };

  private async initializeRichText(container: HTMLElement, customRichTextFields?: string[]): Promise<void> {
    // Use passed fields, or config fields, or auto-detect
    let richTextFields = customRichTextFields || this.state.richTextFields || [];

    // Auto-detection logic (if enabled but no fields specified)
    if (richTextFields.length === 0) {
      richTextFields = Array.from(container.querySelectorAll('textarea[name]'))
        .map(ta => ta.getAttribute('name')!);
    }

    for (const fieldName of richTextFields) {
      const textarea = container.querySelector(`textarea[name="${fieldName}"]`) as HTMLTextAreaElement;
      const existingMount = this.activeRichTextRoots.get(fieldName);
      if (existingMount && !existingMount.isConnected) {
        ReactDOM.unmountComponentAtNode(existingMount);
        this.activeRichTextRoots.delete(fieldName);
      }
      if (!textarea || this.activeRichTextRoots.has(fieldName)) continue;

      // CRITICAL FIX: Remove 'required' from the textarea.
      // Browsers throw "An invalid form control is not focusable" if a hidden field is required.
      const wasRequired = textarea.required;
      if (wasRequired) textarea.required = false;

      // Hide the textarea
      textarea.style.display = 'none';

      // Create a mount point for the React component
      const mountPoint = document.createElement('div');
      mountPoint.id = `richtext-mount-${fieldName}`;
      mountPoint.className = 'dynamic-richtext-container';
      textarea.parentNode?.insertBefore(mountPoint, textarea.nextSibling);

      this.activeRichTextRoots.set(fieldName, mountPoint);

      // Create a ref for ReactQuill to access the Quill instance
      const quillRef = React.createRef<ReactQuill>();

      const syncTextareaFromQuill = (): void => {
        if (!quillRef.current) return;
        try {
          const quill = quillRef.current.getEditor();
          textarea.value = String(quill.root?.innerHTML || '');
          textarea.dispatchEvent(new Event('input', { bubbles: true }));
          textarea.dispatchEvent(new Event('change', { bubbles: true }));
        } catch {
          // Ignore sync errors; onChange still handles normal flow.
        }
      };

      // Image upload handler for ReactQuill - supports both file upload and image URL
      const imageHandler = async () => {
        // Create a modal for choosing between file upload and URL input
        const modalOverlay = document.createElement('div');
        modalOverlay.id = 'quill-image-option-modal';
        modalOverlay.style.cssText = 'position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 9999; display: flex; align-items: center; justify-content: center;';


        modalOverlay.innerHTML = `
          <div style="background: white; border-radius: 8px; padding: 24px; max-width: 400px; width: 90%; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
            <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">Add Image</h4>
            
            <div style="display: flex; flex-direction: column; gap: 12px;">
<button id="quill-image-upload-btn" style="
                padding: 12px 16px;
                background: #0078d4; 
                color: white; 
                border: none; 
                border-radius: 6px; 
                cursor: pointer; 
                font-size: 14px;
                display: flex;
                align-items: center;
                justify-content: center;
                gap: 8px;
              ">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                  <polyline points="17 8 12 3 7 8"/>
                  <line x1="12" y1="3" x2="12" y2="15"/>
                </svg>
                Upload from device
              </button>
              
              <div style="display: flex; align-items: center; gap: 8px; color: #999;">
                <hr style="flex: 1; border: none; border-top: 1px solid #ddd;">
                <span style="font-size: 12px;">OR</span>
                <hr style="flex: 1; border: none; border-top: 1px solid #ddd;">
              </div>
              
              <button id="quill-image-url-btn" style="
                padding: 12px 16px; 
                background: #107c10; 
                color: white; 
                border: none; 
                border-radius: 6px; 
                cursor: pointer; 
                font-size: 14px;
                display: flex;
                align-items: center;
                justify-content: center;
                gap: 8px;
              ">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                  <rect x="3" y="3" width="18" height="18" rx="2" ry="2"/>
                  <circle cx="8.5" cy="8.5" r="1.5"/>
                  <polyline points="21 15 16 10 5 21"/>
                </svg>
                Insert image from URL
              </button>
            </div>
            
            <button id="quill-image-cancel-btn" style="
              margin-top: 16px;
              width: 100%;
              padding: 10px;
              background: transparent;
              border: 1px solid #ddd;
              border-radius: 6px;
              cursor: pointer;
              color: #666;
              font-size: 14px;
            ">
             Cancel
            </button>
          </div>
        `;

        document.body.appendChild(modalOverlay);

        // Handle file upload button click
        const uploadBtn = modalOverlay.querySelector('#quill-image-upload-btn') as HTMLButtonElement;
        const urlBtn = modalOverlay.querySelector('#quill-image-url-btn') as HTMLButtonElement;
        const cancelBtn = modalOverlay.querySelector('#quill-image-cancel-btn') as HTMLButtonElement;

        const closeModal = () => {
          modalOverlay.remove();
        };

        cancelBtn.addEventListener('click', closeModal);
        modalOverlay.addEventListener('click', (e) => {
          if (e.target === modalOverlay) closeModal();
        });

        // File upload option
        uploadBtn.addEventListener('click', () => {
          closeModal();

          const input = document.createElement('input');
          input.setAttribute('type', 'file');
          input.setAttribute('accept', 'image/*');
          input.style.display = 'none';

          input.onchange = async () => {
            // Show loading indicator
            const loadingDiv = document.createElement('div');
            loadingDiv.id = 'quill-image-upload-loading';
            loadingDiv.innerHTML = `
              <div style="position: fixed; top: 50%; left: 50%; transform: translate(-50%, -50%);
                   background: rgba(0,0,0,0.7); color: white; padding: 20px; border-radius: 8px; z-index: 9999;
                   display: flex; align-items: center; gap: 10px;">
                <div style="width: 20px; height: 20px; border: 2px solid #fff; border-top-color: transparent;
                     border-radius: 50%; animation: spin 1s linear infinite;"></div>
                <span>Uploading image...</span>
              </div>
              <style>@keyframes spin { to { transform: rotate(360deg); } }</style>
            `;
            document.body.appendChild(loadingDiv);

            const file = input.files?.[0];
            if (!file) {
              loadingDiv.remove();
              console.error('[DynamicModalService] No file selected');
              return;
            }

            try {
              const processedFile = await this.compressImage(file, 400);

              // Continue with existing upload logic using 'processedFile'
              const finalFileName = file.name.replace(/\.[^/.]+$/, "") + ".jpg";

              const uploadedFileUrl = await this.uploadRichTextImage(
                processedFile,
                finalFileName
              );
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };

                // 3. Convert the result to a Full Path if it isn't already
                // If uploadedFileUrl is relative (/sites/...), prepending the origin makes it absolute
                const fullPathForEditor = uploadedFileUrl.startsWith('http')
                  ? uploadedFileUrl
                  : `${window.location.origin}${uploadedFileUrl}`;


                quill.insertEmbed(range.index, 'image', fullPathForEditor);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              loadingDiv.remove();
            } catch (error) {
              console.error('[DynamicModalService] Image upload failed:', error);
              loadingDiv.remove();
              alert('Image upload to SharePoint failed. The image was not inserted.');
            }
          };

          // Trigger file picker
          document.body.appendChild(input);
          input.click();
          // Clean up after a delay
          setTimeout(() => {
            if (input.parentElement) {
              input.parentElement.removeChild(input);
            }
          }, 1000);
        });

        // ... inside the initializeRichText loop ...

        // URL option
        urlBtn.addEventListener('click', () => {
          closeModal();

          // Create URL input modal
          const urlModalOverlay = document.createElement('div');
          urlModalOverlay.id = 'quill-image-url-modal';
          urlModalOverlay.style.cssText = 'position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.5); z-index: 9999; display: flex; align-items: center; justify-content: center;';

          urlModalOverlay.innerHTML = `
    <div style="background: white; border-radius: 8px; padding: 24px; max-width: 450px; width: 90%; box-shadow: 0 4px 20px rgba(0,0,0,0.3);">
      <h4 style="margin: 0 0 16px 0; color: #333; font-size: 18px;">Image URL</h4>
      
      <div style="margin-bottom: 16px;">
        <label style="display: block; margin-bottom: 6px; color: #555; font-size: 14px;">Enter image URL:</label>
        <input type="text" id="quill-image-url-input" placeholder="https://example.com/image.jpg" style="
          width: 100%;
          padding: 10px 12px;
          border: 1px solid #ccc;
          border-radius: 6px;
          font-size: 14px;
          box-sizing: border-box;
        "/>
      </div>
      
      <div style="display: flex; gap: 10px;">
        <button id="quill-url-cancel-btn" style="flex: 1; padding: 10px; background: transparent; border: 1px solid #ddd; border-radius: 6px; cursor: pointer; color: #666;">Cancel</button>
        <button id="quill-url-insert-btn" style="flex: 1; padding: 10px; background: #107c10; border: none; border-radius: 6px; cursor: pointer; color: white;">Insert</button>
      </div>
    </div>
  `;

          document.body.appendChild(urlModalOverlay);

          const urlInput = urlModalOverlay.querySelector('#quill-image-url-input') as HTMLInputElement;
          const urlCancelBtn = urlModalOverlay.querySelector('#quill-url-cancel-btn') as HTMLButtonElement;
          const urlInsertBtn = urlModalOverlay.querySelector('#quill-url-insert-btn') as HTMLButtonElement;

          const closeUrlModal = () => urlModalOverlay.remove();
          urlCancelBtn.addEventListener('click', closeUrlModal);

          // PRIMARY LOGIC: Fetch from URL -> Upload to SharePoint -> Insert into Quill
          urlInsertBtn.addEventListener('click', async () => {
            const imageUrl = urlInput.value.trim();
            if (!imageUrl) return;

            // 1. Loading Indicator
            const loadingDiv = document.createElement('div');
            loadingDiv.innerHTML = `
        <div style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.6); z-index: 10000; display: flex; align-items: center; justify-content: center; flex-direction: column; color: white;">
          <div style="width: 40px; height: 40px; border: 4px solid #f3f3f3; border-top: 4px solid #3498db; border-radius: 50%; animation: spin 1s linear infinite; margin-bottom: 10px;"></div>
          <span>Processing image...</span>
        </div>
        <style>@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }</style>
    `;
            document.body.appendChild(loadingDiv);

            try {
              // 2. Extract and Validate Extension
              const urlPath = imageUrl.split('?')[0]; // Remove query strings
              const originalName = urlPath.split('/').pop() || 'image.png';
              const extension = originalName.split('.').pop()?.toLowerCase();

              // BLOCK SVG
              if (extension === 'svg') {
                alert('SVG files are not allowed.');
                loadingDiv.remove();
                return;
              }

              // 3. Sanitize Filename (Remove spaces, +, and special chars)
              // This keeps only alphanumeric and dots
              const sanitizedBaseName = originalName
                .replace(`.${extension}`, '') // Remove extension temporarily
                .replace(/[^a-zA-Z0-9]/g, '_'); // Replace special chars with underscore

              const fileName = `announcement_${Date.now()}_${sanitizedBaseName}.${extension}`;

              // 4. Fetch the image
              const response = await fetch(imageUrl);
              if (!response.ok) throw new Error('CORS or Network restriction');
              const blob = await response.blob();

              const processedFile = await this.compressImage(blob as File, 400);
              const finalFileName = fileName.replace(/\.[^/.]+$/, ".jpg"); // Ensure extension matches JPEG compression
              // Continue with existing upload logic using 'processedFile'
              const uploadedFileUrl = await this.uploadRichTextImage(
                processedFile,
                finalFileName // Ensure extension matches JPEG compression
              );
              // 7. Insert into Editor
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };
                const fullPathForEditor = uploadedFileUrl.startsWith('http')
                  ? uploadedFileUrl
                  : `${window.location.origin}${uploadedFileUrl}`;

                quill.insertEmbed(range.index, 'image', fullPathForEditor);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              closeUrlModal();
            } catch (error) {
              console.error('[RichText] Processing failed. Falling back to direct URL.', error);

              // Fallback: Just insert the raw URL if upload/fetch fails
              if (quillRef.current) {
                const quill = quillRef.current.getEditor();
                const range = quill.getSelection() || { index: quill.getLength(), length: 0 };
                quill.insertEmbed(range.index, 'image', imageUrl);
                quill.setSelection(range.index + 1, 0);
                syncTextareaFromQuill();
              }
              closeUrlModal();
            } finally {
              if (loadingDiv.parentNode) loadingDiv.remove();
            }
          });
        });
      };

      const element = React.createElement(ReactQuill, {
        ref: quillRef,
        theme: 'snow',
        defaultValue: textarea.value || '',
        placeholder: textarea.placeholder || '',
        modules: {
          toolbar: {
            container: [
              [{ header: [1, 2, false] }],
              ['bold', 'italic', 'underline', 'strike'],
              [{ list: 'ordered' }, { list: 'bullet' }],
              ['link', 'image'],
              ['clean']
            ],
            handlers: { image: imageHandler }
          }
        },
        onChange: (value: string) => {
          textarea.value = value;
          this.handleChange(fieldName, value);
          // Trigger input event for validation/listeners
          textarea.dispatchEvent(new Event('input', { bubbles: true }));
          textarea.dispatchEvent(new Event('change', { bubbles: true }));
        }
      });

      ReactDOM.render(element, mountPoint);
    }
  }


   private async compressImage(file: File | Blob, maxSizeKB: number = 400): Promise<Blob> {
    const maxSizeBytes = maxSizeKB * 1024;

    // 1. If it's already small enough AND it's a web-friendly format, just return it.
    // We check type to ensure we don't accidentally pass through a TIFF or BMP 
    // that might not render well in all browsers.
    if (file.size <= maxSizeBytes && ['image/jpeg', 'image/png', 'image/webp'].includes(file.type)) {
      return file;
    }

    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = (event) => {
        const img = new Image();
        img.src = event.target?.result as string;
        img.onload = () => {
          const canvas = document.createElement('canvas');
          let { width, height } = img;

          // 2. Scale down if the image is massive (standardizing size helps compression)
          const maxDimension = 1920;
          if (width > maxDimension || height > maxDimension) {
            const ratio = Math.min(maxDimension / width, maxDimension / height);
            width *= ratio;
            height *= ratio;
          }

          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');

          // Fill white background (important for transparent PNGs converted to JPEG)
          if (ctx) {
            ctx.fillStyle = "#FFFFFF";
            ctx.fillRect(0, 0, width, height);
            ctx.drawImage(img, 0, 0, width, height);
          }

          // 3. Iterative compression
          let quality = 0.9;
          const attemptCompression = (q: number) => {
            // Exporting as image/jpeg is the "secret sauce" for high compression
            canvas.toBlob((blob) => {
              if (blob && (blob.size <= maxSizeBytes || q <= 0.2)) {
                resolve(blob);
              } else {
                attemptCompression(q - 0.1);
              }
            }, 'image/jpeg', q);
          };

          attemptCompression(quality);
        };
      };
      reader.onerror = (err) => reject(err);
    });
  }

  private async uploadRichTextImage(blob: Blob, fileName: string): Promise<string> {
    const ctx = this.props.context;
    if (!ctx || !ctx.spHttpClient || !ctx.pageContext?.web?.absoluteUrl || !ctx.pageContext?.web?.serverRelativeUrl) {
      throw new Error('SharePoint context is not available for rich-text image upload');
    }

    const imageService = new ImageUploadService(ctx.spHttpClient, ctx.pageContext.web.absoluteUrl);
    const webRel = String(ctx.pageContext.web.serverRelativeUrl || '').replace(/\/$/, '');
    const docLib = "";
    const listName = "test";

    const normalizePath = (p: string): string => {
      let out = String(p || '').trim();
      if (!out) return '';
      out = out.replace(/\/Forms\/AllItems\.aspx.*$/i, '').replace(/\/$/, '');
      if (!out) return '';
      if (!out.startsWith('/')) out = `/${out}`;
      return out.replace(/\/\/+/g, '/');
    };

    const toServerRelativeFromInput = (input: string): string[] => {
      let raw = String(input || '').trim();
      if (!raw) return [];

      if (/^https?:\/\//i.test(raw)) {
        try {
          raw = new URL(raw).pathname;
        } catch {
          return [];
        }
      }

      raw = raw.replace(/\/$/, '');
      if (!raw) return [];

      if (raw.startsWith('/')) {
        const abs = normalizePath(raw);
        return abs ? [abs] : [];
      }

      const byWeb = normalizePath(`${webRel}/${raw}`);
      const byLibrary = normalizePath(`${webRel}/Library/${raw}`);
      return [byWeb, byLibrary].filter(Boolean);
    };

    // --- Step 1: try via list title (resolves permissions through list object, avoids folder-level 403) ---
    const listTitleCandidates: string[] = [];
    // if (listName === 'vacancies' || listName === 'jobs') {
    //     listTitleCandidates.push('Job Description Attachments');
    //     listTitleCandidates.push('JobDescriptionAttachments');
    // }
    if (docLib && !listTitleCandidates.includes(docLib)) {
      listTitleCandidates.push(docLib);
    }
    listTitleCandidates.push('Announcements', 'Site Assets', 'SiteAssets', 'Shared Documents');

    try {
      await this.logLibraryPermissionDiagnostics(listTitleCandidates);
    } catch (diagError) {
      console.warn('[DynamicModalService] Permission diagnostics failed', diagError);
    }

    let lastError: any = null;
    const deniedPaths: string[] = [];

    // console.log('[DynamicModalService] uploadRichTextImage: attempting upload', {
    //   listTitleCandidates,
    //   webRel,
    //   listName,
    //   docLib: docLib || '(empty)'
    // });

    for (const title of listTitleCandidates) {
      try {
        const url = await imageService.uploadImageByListTitle(blob, fileName, title);
        if (url) {
          return url;
        }
      } catch (e) {
        const message = e instanceof Error ? e.message : String(e || '');
        const is403 = /\b403\b/.test(message) || /access denied/i.test(message);
        if (is403) {
          deniedPaths.push(`[title] ${title}`);
        }
        // Use console.error so it shows even when console is filtered to errors only
        console.error('[DynamicModalService] Rich-text image upload FAILED for list title', { title, is403, message });
        lastError = e;
      }
    }

    // --- Step 2: fallback to folder-path candidates ---
    const candidates: string[] = [];
    const appendCandidates = (input: string): void => {
      const resolved = toServerRelativeFromInput(input);
      for (const c of resolved) {
        if (c && !candidates.includes(c)) {
          candidates.push(c);
        }
      }
    };

    // if (listName === 'vacancies' || listName === 'jobs') {
    //     appendCandidates('JobDescriptionAttachments');
    // }
    if (docLib) {
      appendCandidates(docLib);
    }
    appendCandidates(`${webRel}/SiteAssets`);
    appendCandidates(`${webRel}/Shared Documents`);

    for (const path of candidates) {
      try {
        const url = await imageService.uploadImage(blob, fileName, path);
        if (url) return url;
      } catch (e) {
        lastError = e;
        const message = e instanceof Error ? e.message : String(e || '');
        if (/\b403\b/.test(message) || /access denied/i.test(message)) {
          deniedPaths.push(path);
        }
        console.error('[DynamicModalService] Rich-text image upload FAILED for folder path', { path, message });
      }
    }

    console.error('[DynamicModalService] All upload attempts failed', {
      deniedPaths,
      allListTitleCandidates: listTitleCandidates,
      allFolderCandidates: candidates,
      webRel,
      listName,
      hint: 'Grant Contribute permission on "Job Description Attachments" library to the current user/group'
    });

    throw lastError || new Error('Failed to upload rich-text image to any known library');
  }


  private async logLibraryPermissionDiagnostics(listTitleCandidates: string[]): Promise<void> {
    const ctx = this.props.context;
    if (!ctx || !ctx.spHttpClient || !ctx.pageContext?.web?.absoluteUrl) {
      return;
    }

    const baseApi = `${ctx.pageContext.web.absoluteUrl}/_api/web`;
    const jsonHeaders = { 'Accept': 'application/json;odata=nometadata' };

    const getJson = async (url: string): Promise<any> => {
      const res = await ctx.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: jsonHeaders });
      if (!res.ok) {
        const t = await res.text();
        throw new Error(`${res.status} ${res.statusText} - ${t}`);
      }
      return res.json();
    };

    const uniqueTitles = Array.from(new Set((listTitleCandidates || []).map((t) => String(t || '').trim()).filter(Boolean)));
    if (uniqueTitles.length === 0) return;

    const currentUser = await getJson(`${baseApi}/currentuser?$select=Id,Title,LoginName,Email&$expand=Groups($select=Id,Title,LoginName)`);
    const userId = Number(currentUser?.Id || 0);
    const groups = Array.isArray(currentUser?.Groups) ? currentUser.Groups : [];
    const groupIds = new Set<number>(groups.map((g: any) => Number(g?.Id || 0)).filter((id: number) => id > 0));

    for (const title of uniqueTitles) {
      const escapedTitle = title.replace(/'/g, "''");
      try {
        const listInfo = await getJson(`${baseApi}/lists/getByTitle('${escapedTitle}')?$select=Title,HasUniqueRoleAssignments,RootFolder/ServerRelativeUrl&$expand=RootFolder`);
        const ra = await getJson(`${baseApi}/lists/getByTitle('${escapedTitle}')/RoleAssignments?$expand=Member,RoleDefinitionBindings&$select=Member/Id,Member/Title,Member/LoginName,Member/PrincipalType,RoleDefinitionBindings/Name`);

        const roleAssignments = Array.isArray(ra?.value) ? ra.value : [];
        const matchedAssignments = roleAssignments.filter((a: any) => {
          const memberId = Number(a?.Member?.Id || 0);
          return memberId === userId || groupIds.has(memberId);
        });

        const directRoles = new Set<string>();
        const groupRoles = new Set<string>();
        for (const a of matchedAssignments) {
          const memberId = Number(a?.Member?.Id || 0);
          const roles = Array.isArray(a?.RoleDefinitionBindings) ? a.RoleDefinitionBindings : [];
          for (const r of roles) {
            const roleName = String(r?.Name || '').trim();
            if (!roleName) continue;
            if (memberId === userId) directRoles.add(roleName); else groupRoles.add(roleName);
          }
        }

        const allRoles = new Set<string>([...Array.from(directRoles), ...Array.from(groupRoles)]);
        const hasWriteLikeRole = Array.from(allRoles).some((n) => /full control|design|edit|contribute/i.test(n));

        console.error('[DynamicModalService] Library permission diagnostic', {
          libraryTitle: String(listInfo?.Title || title),
          rootFolder: String(listInfo?.RootFolder?.ServerRelativeUrl || ''),
          hasUniqueRoleAssignments: !!listInfo?.HasUniqueRoleAssignments,
          currentUser: {
            id: userId,
            loginName: String(currentUser?.LoginName || ''),
            email: String(currentUser?.Email || ''),
            title: String(currentUser?.Title || '')
          },
          currentUserGroups: groups.map((g: any) => ({
            id: Number(g?.Id || 0),
            title: String(g?.Title || ''),
            loginName: String(g?.LoginName || '')
          })),
          matchedRoleAssignmentsCount: matchedAssignments.length,
          directRoles: Array.from(directRoles),
          groupRoles: Array.from(groupRoles),
          hasWriteLikeRole
        });
      } catch (e) {
        console.error('[DynamicModalService] Library permission diagnostic failed for title', {
          title,
          error: e instanceof Error ? e.message : String(e || '')
        });
      }
    }
  }

  private ensureRichTextStyles(): void {
    const styleId = 'dynamic-crud-richtext-styles';
    if (document.getElementById(styleId)) return;

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      /* Rich Text Editor Container */
      .dynamic-richtext-container {
        border: 1px solid #ddd;
        border-radius: 8px;
        padding: 12px;
        background: #fff;
        min-height: 200px;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        line-height: 1.6;
      }

      /* Rich Text Toolbar */
      .dynamic-richtext-toolbar {
        border-bottom: 1px solid #e1e1e1;
        padding-bottom: 8px;
        margin-bottom: 12px;
        display: flex;
        flex-wrap: wrap;
        gap: 4px;
        align-items: center;
      }

      /* Rich Text Content Area */
      .dynamic-richtext-content {
        min-height: 150px;
        padding: 8px 0;
        outline: none;
        font-size: 14px;
        color: #333;
      }

      .dynamic-richtext-content:focus {
        outline: none;
      }

      /* Rich Text Content Styling */
      .dynamic-richtext-content p {
        margin: 0 0 12px 0;
        line-height: 1.6;
      }

      .dynamic-richtext-content p:last-child {
        margin-bottom: 0;
      }

      .dynamic-richtext-content h1,
      .dynamic-richtext-content h2,
      .dynamic-richtext-content h3,
      .dynamic-richtext-content h4,
      .dynamic-richtext-content h5,
      .dynamic-richtext-content h6 {
        margin: 16px 0 8px 0;
        font-weight: 600;
        color: #002F70;
      }

      .dynamic-richtext-content ul,
      .dynamic-richtext-content ol {
        margin: 12px 0;
        padding-left: 24px;
      }

      .dynamic-richtext-content li {
        margin-bottom: 4px;
        line-height: 1.5;
      }

      .dynamic-richtext-content blockquote {
        border-left: 4px solid #002F70;
        padding-left: 16px;
        margin: 16px 0;
        font-style: italic;
        color: #666;
      }

      .dynamic-richtext-content a {
        color: #0078d4;
        text-decoration: none;
      }

      .dynamic-richtext-content a:hover {
        text-decoration: underline;
      }

      .dynamic-richtext-content strong,
      .dynamic-richtext-content b,
      .dynamic-richtext-container .ql-editor strong,
      .dynamic-richtext-container .ql-editor b,
      .dynamic-richtext-container .ql-editor .ql-bold,
      .dynamic-richtext-container .ql-editor span[style*="font-weight:700"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight: 700"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight:bold"],
      .dynamic-richtext-container .ql-editor span[style*="font-weight: bold"] {
        font-weight: 700 !important;
        color: #002F70;
      }

      .dynamic-richtext-content em,
      .dynamic-richtext-content i {
        font-style: italic;
        color: #666;
      }

      .dynamic-richtext-content u {
        text-decoration: underline;
      }

      /* Image Upload Button */
      .dynamic-richtext-image-btn {
        background: #0078d4;
        color: white;
        border: none;
        padding: 6px 12px;
        border-radius: 4px;
        cursor: pointer;
        font-size: 12px;
        margin-left: 8px;
        display: inline-flex;
        align-items: center;
        gap: 4px;
      }

      .dynamic-richtext-image-btn:hover {
        background: #106ebe;
      }

      .dynamic-richtext-image-btn svg {
        width: 14px;
        height: 14px;
      }

      /* Image in content */
      .dynamic-richtext-content img {
        max-width: 100%;
        height: auto;
        border-radius: 4px;
        margin: 8px 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }

      /* Image resize styles - show resize handles on hover */
      .dynamic-richtext-content .ql-editor {
        min-height: 150px;
      }

      .dynamic-richtext-content .ql-editor img {
        max-width: 100%;
        height: auto;
        cursor: pointer;
        transition: box-shadow 0.2s ease;
      }

      .dynamic-richtext-content .ql-editor img.ql-active {
        outline: 2px solid #002F70;
        box-shadow: 0 4px 8px rgba(0,0,0,0.2);
      }

      /* Quill image resize handles */
      .dynamic-richtext-content .ql-editor ._imageResize_wrapper {
        position: relative;
        display: inline-block;
        max-width: 100%;
      }

      .dynamic-richtext-content .ql-editor ._imageResize_wrapper img {
        display: block;
      }

      /* Show resize handles when image is selected */
      .dynamic-richtext-content .ql-editor img:focus,
      .dynamic-richtext-content .ql-editor img.ql-active {
        outline: 2px solid #002F70;
      }

      /* Ensure image container allows resizing */
      .dynamic-richtext-content .ql-editor .ql-img {
        display: block;
        max-width: 100%;
      }

      /* Alternative approach: CSS-based resize handles for better visibility */
      .dynamic-richtext-content .ql-editor img[style*="width"] {
        max-width: none !important;
      }

      /* Placeholder text */
      .dynamic-richtext-placeholder {
        color: #999;
        font-style: italic;
        position: absolute;
        pointer-events: none;
        user-select: none;
      }

      /* Focus state */
      .dynamic-richtext-container:focus-within {
        border-color: #0078d4;
        box-shadow: 0 0 0 2px rgba(0, 120, 212, 0.2);
      }

      /* Responsive design */
      @media (max-width: 768px) {
        .dynamic-richtext-toolbar {
          justify-content: center;
        }

        .dynamic-richtext-container {
          padding: 8px;
        }
      }
    `;
    document.head.appendChild(style);
  }


    public initializeDateCalendars(container: HTMLElement): void {
    const enableTimePicker = true;
    const calendarInputSelector = enableTimePicker
      ? 'input[type="date"], input[type="datetime-local"]'
      : 'input[type="date"]';
    const dateInputs = container.querySelectorAll(calendarInputSelector) as NodeListOf<HTMLInputElement>;
    if (dateInputs.length === 0) {
      return;
    }


    // Inject CSS to hide native calendar icon and position custom icon
    if (!document.getElementById('dahc-date-input-styles')) {
      const style = document.createElement('style');
      style.id = 'dahc-date-input-styles';
      style.textContent = `
        /* Hide native calendar icon in Chrome, Edge, Safari */
        .date-input-wrapper input[type="date"]::-webkit-calendar-picker-indicator,
        .date-input-wrapper input[type="datetime-local"]::-webkit-calendar-picker-indicator {
          display: none;
          -webkit-appearance: none;
        }
        /* Hide native calendar icon in Firefox */
        .date-input-wrapper input[type="date"],
        .date-input-wrapper input[type="datetime-local"] {
          -moz-appearance: textfield;
        }
        .date-input-wrapper input[type="date"]::-moz-calendar-picker-indicator,
        .date-input-wrapper input[type="datetime-local"]::-moz-calendar-picker-indicator {
          display: none;
        }
        /* Position wrapper relative for absolute positioning of trigger */
        .date-input-wrapper {
          position: relative;
          display: inline-block;
          width: 100%;
        }
        /* Position trigger absolutely inside the input field (right side) */
        .date-input-wrapper .date-input-trigger {
          position: absolute;
          right: 8px;
          top: 50%;
          transform: translateY(-50%);
          margin-left: 0;
          z-index: 10;
          pointer-events: auto;
        }
        /* Add padding to input to make room for icon; hide native date text */
        .date-input-wrapper input[type="date"],
        .date-input-wrapper input[type="datetime-local"] {
          padding-right: 40px;
          color: transparent !important;
          -webkit-text-fill-color: transparent !important;
        }

        /* Disabled calendar day */
        .dahc-calendar-day-disabled {
          opacity: 0.4;
          pointer-events: none;
          cursor: not-allowed;
        }
        /* Friendly formatted date overlay ("05 Aug 2026") */
        .date-input-display {
          position: absolute;
          left: 0;
          top: 0;
          bottom: 0;
          right: 40px;
          display: flex;
          align-items: center;
          padding: 0 12px;
          pointer-events: none;
          z-index: 5;
          font-size: 16px;
          font-weight: 400;
          color: rgba(0, 47, 112, 1);
          background: transparent;
          white-space: nowrap;
          overflow: hidden;
        }
      `;
      document.head.appendChild(style);
    }

    // Inject CSS for form loading state
    if (!document.getElementById('dahc-form-loading-styles')) {
      const style = document.createElement('style');
      style.id = 'dahc-form-loading-styles';
      style.textContent = `
        /* Loading spinner for submit button */
        .btn-loading {
          position: relative;
          pointer-events: none;
          opacity: 0.7;
        }
        .btn-loading::after {
          content: "";
          position: absolute;
          width: 16px;
          height: 16px;
          top: 50%;
          left: 50%;
          margin-left: -8px;
          margin-top: -8px;
          border: 2px solid #ffffff;
          border-top-color: transparent;
          border-radius: 50%;
          animation: spin 0.6s linear infinite;
        }
        .btn-loading .btn-text {
          opacity: 0;
        }
        @keyframes spin {
          0% { transform: rotate(0deg); }
          100% { transform: rotate(360deg); }
        }
        /* Disable form inputs during loading */
        .form-loading input,
        .form-loading textarea,
        .form-loading select,
        .form-loading button:not(.btn-loading) {
          pointer-events: none;
          opacity: 0.6;
        }
      `;
      document.head.appendChild(style);
    }

    const isArabic = typeof window !== 'undefined'
      ? (/\/arabic(\/|$)/i.test(window.location.pathname) || document.documentElement.dir === 'rtl' || (!!document.documentElement.lang && document.documentElement.lang.toLowerCase().startsWith('ar')))
      : false;
    const activeCalendars = new Map<HTMLInputElement, { calendarContainer: HTMLElement; isOpen: boolean; viewDate: Date; timeHour: string; timeMinute: string; timePeriod: 'AM' | 'PM' }>();

    // Hide calendar for an input (declared early so it can be used in handlers)
    const hideCalendar = (input: HTMLInputElement): void => {
      const data = activeCalendars.get(input);
      if (data && data.isOpen) {
        data.calendarContainer.style.opacity = '0';
        setTimeout(() => {
          if (data.calendarContainer.parentElement) {
            data.calendarContainer.remove();
          }
        }, 200);
        activeCalendars.set(input, { ...data, isOpen: false });
      }
    };

    // Global click handler to close calendars when clicking outside (only add once)
    let globalClickHandlerAdded = false;
    const handleClickOutside = (e: MouseEvent): void => {
      const target = e.target as HTMLElement;
      // Check if click is inside any calendar container, wrapper, or trigger
      const clickedCalendar = target.closest('.dahc-calendar-container') ||
        target.closest('.dahc-calendar-wrapper') ||
        target.closest('.dahc-custom-calendar-card');
      const clickedDateWrapper = target.closest('.date-input-wrapper');
      const clickedTrigger = target.closest('.date-input-trigger');

      // Only close if click is truly outside calendar, wrapper, and trigger
      if (!clickedCalendar && !clickedDateWrapper && !clickedTrigger) {
        // Close all open calendars
        activeCalendars.forEach((data, input) => {
          if (data.isOpen) {
            hideCalendar(input);
          }
        });
      }
    };

    // Global Escape key handler (only add once)
    let globalEscapeHandlerAdded = false;
    const handleEscapeKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        activeCalendars.forEach((data, input) => {
          if (data.isOpen) {
            hideCalendar(input);
          }
        });
      }
    };

    // Helper to convert to Arabic numerals
    const toArabicNumerals = (value: any): string => {
      const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
      return value.toString().replace(/[0-9]/g, (d: any) => arabicDigits[parseInt(d)]);
    };

    // Helper to format date for input value (yyyy-MM-dd)
    const formatDateForInput = (date: Date): string => {
      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      return `${year}-${month}-${day}`;
    };

    const formatDateTimeForInput = (date: Date): string => {
      const year = date.getFullYear();
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const day = String(date.getDate()).padStart(2, '0');
      const hours = String(date.getHours()).padStart(2, '0');
      const minutes = String(date.getMinutes()).padStart(2, '0');
      return `${year}-${month}-${day}T${hours}:${minutes}`;
    };

    // Helper to format date for friendly display ("05 Aug 2026")
    const formatDateForDisplay = (date: Date): string => {
      const monthsShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const monthsAR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
      const day = String(date.getDate()).padStart(2, '0');
      const month = date.getMonth();
      const year = date.getFullYear();
      const monthName = isArabic ? monthsAR[month] : monthsShort[month];
      let result = `${day} ${monthName} ${year}`;
      if (isArabic) {
        const arabicDigits = ['٠', '١', '٢', '٣', '٤', '٥', '٦', '٧', '٨', '٩'];
        result = result.replace(/[0-9]/g, (d) => arabicDigits[parseInt(d)]);
      }
      return result;
    };

    const formatDateTimeForDisplay = (date: Date): string => {
      const base = formatDateForDisplay(date);
      const hours24 = date.getHours();
      const minutes = String(date.getMinutes()).padStart(2, '0');
      const period = hours24 >= 12 ? 'PM' : 'AM';
      const hours12 = hours24 % 12 || 12;
      return `${base} ${String(hours12).padStart(2, '0')}:${minutes} ${period}`;
    };

    const getTimePartsFromDate = (date: Date): { hour: string; minute: string; period: 'AM' | 'PM' } => {
      const hours24 = date.getHours();
      return {
        hour: String(hours24 % 12 || 12).padStart(2, '0'),
        minute: String(date.getMinutes()).padStart(2, '0'),
        period: hours24 >= 12 ? 'PM' : 'AM'
      };
    };

    const combineDateAndTime = (date: Date, hour: string, minute: string, period: 'AM' | 'PM'): string => {
      const combined = new Date(date);
      let hours = Number(hour) || 12;
      const minutes = Number(minute) || 0;
      hours = period === 'AM' ? (hours === 12 ? 0 : hours) : (hours === 12 ? 12 : hours + 12);
      combined.setHours(hours, minutes, 0, 0);
      return formatDateTimeForInput(combined);
    };

    // Helper to parse input value to Date
    const parseInputValue = (value: string): Date | null => {
      if (!value) return null;
      const normalized = value.includes('T') ? value : `${value}T00:00:00`;
      const date = new Date(normalized);
      return isNaN(date.getTime()) ? null : date;
    };

    const normalizeFieldKey = (v: string): string => (v || '').toLowerCase().trim();

    const getFieldValue = (fieldNameOrId: string): string => {
      const key = normalizeFieldKey(fieldNameOrId);
      const el = container.querySelector(`[name="${fieldNameOrId}"], #${fieldNameOrId}`) as HTMLInputElement | HTMLSelectElement | null;
      if (el) return (el as any).value || '';

      const all = container.querySelectorAll('input, select, textarea') as NodeListOf<HTMLElement>;
      for (const node of Array.from(all)) {
        const name = normalizeFieldKey((node as any).name || '');
        const id = normalizeFieldKey((node as any).id || '');
        if (name === key || id === key) {
          return ((node as any).value || '') as string;
        }
      }
      return '';
    };

    const getDateField = (fieldNameOrId: string): HTMLInputElement | null => {
      const key = normalizeFieldKey(fieldNameOrId);
      const direct = container.querySelector(`[name="${fieldNameOrId}"], #${fieldNameOrId}`) as HTMLInputElement | null;
      if (direct && (direct.type === 'date' || direct.type === 'datetime-local')) return direct;

      const allDates = container.querySelectorAll(calendarInputSelector) as NodeListOf<HTMLInputElement>;
      for (const d of Array.from(allDates)) {
        const name = normalizeFieldKey(d.name || '');
        const id = normalizeFieldKey(d.id || '');
        if (name === key || id === key) return d;
      }
      return null;
    };

    const toDateOnly = (d: Date): Date => new Date(d.getFullYear(), d.getMonth(), d.getDate());

    const parseInputMinMax = (input: HTMLInputElement): { min?: Date; max?: Date } => {
      const min = input.min ? parseInputValue(input.min) : null;
      const max = input.max ? parseInputValue(input.max) : null;
      return {
        min: min ? toDateOnly(min) : undefined,
        max: max ? toDateOnly(max) : undefined
      };
    };

    const setDisabled = (el: HTMLInputElement | HTMLSelectElement | null, disabled: boolean): void => {
      if (!el) return;
      el.disabled = disabled;
      if (disabled) {
        (el as HTMLElement).setAttribute('aria-disabled', 'true');
      } else {
        (el as HTMLElement).removeAttribute('aria-disabled');
      }

      // If this <select> has been converted to a StaffIdeas custom dropdown,
      // keep the visible button state in sync with the hidden original select.
      if (el instanceof HTMLSelectElement && (el as any).dataset?.staffIdeasDropdown === 'true') {
        const siblingDropdown = el.nextElementSibling as HTMLElement | null;
        const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
          ? siblingDropdown
          : (el.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

        if (dropdown) {
          const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
          if (btn) {
            btn.disabled = disabled;
          }
          if (disabled) {
            dropdown.classList.add('custom-dropdown--disabled');
          } else {
            dropdown.classList.remove('custom-dropdown--disabled');
          }
        }
      }
    };

    const setRequired = (el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null, required: boolean): void => {
      if (!el) return;
      if (required) {
        el.setAttribute('required', 'required');
      } else {
        el.removeAttribute('required');
      }
    };

    const setRequiredIndicator = (fieldNameOrId: string, required: boolean): void => {
      const key = (fieldNameOrId || '').trim();
      if (!key) return;

      const label = (container.querySelector(`label[for="${key}"]`) ||
        container.querySelector(`label[for="${key.toLowerCase()}"]`) ||
        container.querySelector(`label[for="${key.toUpperCase()}"]`)) as HTMLLabelElement | null;

      if (!label) return;

      const existing = label.querySelector('span.dynamic-required-asterisk') as HTMLSpanElement | null;
      if (required) {
        if (!existing) {
          const star = document.createElement('span');
          star.className = 'dynamic-required-asterisk text-danger';
          star.textContent = '*';
          star.style.marginLeft = '4px';
          label.appendChild(star);
        }
      } else if (existing) {
        existing.remove();
      }
    };

    const setStaffIdeasValidationUI = (selectEl: HTMLSelectElement, isInvalid: boolean, message?: string): void => {
      const siblingDropdown = selectEl.nextElementSibling as HTMLElement | null;
      const dropdown = siblingDropdown && siblingDropdown.classList.contains('custom-dropdown')
        ? siblingDropdown
        : (selectEl.parentElement?.querySelector('.custom-dropdown') as HTMLElement | null);

      if (!dropdown) return;

      const btn = dropdown.querySelector('button.custom-dropdown__button') as HTMLButtonElement | null;
      if (btn) {
        if (isInvalid) {
          btn.classList.add('is-invalid');
        } else {
          btn.classList.remove('is-invalid');
        }
      }

      const fieldKey = (selectEl.name || selectEl.id || '').trim();
      const errorId = fieldKey ? `staffideas-error-${fieldKey}` : '';
      const existing = errorId ? (dropdown.querySelector(`#${errorId}`) as HTMLElement | null) : (dropdown.querySelector('.staffideas-invalid-feedback') as HTMLElement | null);

      if (!isInvalid) {
        if (existing) existing.remove();
        dropdown.style.outline = '';
        dropdown.style.outlineOffset = '';
        return;
      }

      dropdown.style.outline = '2px solid #dc3545';
      dropdown.style.outlineOffset = '2px';

      const feedback = existing || document.createElement('div');
      if (!existing) {
        feedback.className = 'staffideas-invalid-feedback invalid-feedback';
        feedback.style.display = 'block';
        if (errorId) feedback.id = errorId;
        dropdown.appendChild(feedback);
      }
      
      feedback.textContent = message || (isArabic ? 'هذا الحقل مطلوب' : 'This field is required');
    };

    const clearFieldValue = (el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | null): void => {
      if (!el) return;
      // Clear value when the field becomes not-applicable (disabled/not required)
      const prevValue = (el as any).value;
      if (el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement) {
        el.value = '';
      } else if (el instanceof HTMLSelectElement) {
        el.value = '';
      }
      const nextValue = (el as any).value;
      if (String(prevValue ?? '') !== String(nextValue ?? '')) {
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
      }
    };

    const setVisibleRequired = (input: HTMLInputElement | null, visible: boolean, required: boolean): void => {
      if (!input) return;
      const wrapper = input.closest('.form-group') || input.closest('.ms-Grid-row') || input.parentElement;
      if (wrapper && wrapper instanceof HTMLElement) {
        wrapper.style.display = visible ? '' : 'none';
      }
      input.required = required;
      if (!visible) {
        input.value = '';
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
      }
    };

    let isApplyingBusinessRules = false;

    const applyBusinessRules = (): void => {
      if (isApplyingBusinessRules) {
        return;
      }

      isApplyingBusinessRules = true;
      try {
        // ClosedOn show/required when Status=Closed
        const statusVal = getFieldValue('Status');
        const closedOnInput = getDateField('ClosedOn');
        const isClosed = normalizeFieldKey(statusVal) === 'closed';
        setVisibleRequired(closedOnInput, isClosed, isClosed);

        // ReceivedOn max = today
        const receivedOnInput = getDateField('ReceivedOn');
        if (receivedOnInput) {
          const today = toDateOnly(new Date());
          receivedOnInput.max = formatDateForInput(today);
        }

        // Disable fields until Decision=Approved
        const decisionVal = getFieldValue('Decision');
        const isApproved = normalizeFieldKey(decisionVal) === 'approved';
        const implementationStatusEl = (container.querySelector('[name="ImplementationStatus"], #ImplementationStatus') as HTMLInputElement | HTMLSelectElement | null);
        const beReadyByInput = getDateField('BeReadyBy');
        setDisabled(implementationStatusEl, !isApproved);
        setDisabled(beReadyByInput, !isApproved);

        // When Decision=Approved, fields must be enabled AND mandatory
        setRequired(implementationStatusEl, isApproved);
        setRequired(beReadyByInput, isApproved);

        setRequiredIndicator('ImplementationStatus', isApproved);
        setRequiredIndicator('BeReadyBy', isApproved);

        // Clear validation UI when field becomes not required
        if (implementationStatusEl instanceof HTMLSelectElement && !isApproved) {
          setStaffIdeasValidationUI(implementationStatusEl, false);
        }

        const receivedOnInputForValidation = getDateField('ReceivedOn');
        if (beReadyByInput) {
          if (!isApproved) {
            beReadyByInput.setCustomValidity('');
          } else if (!beReadyByInput.value || !receivedOnInputForValidation?.value) {
            beReadyByInput.setCustomValidity('');
          } else {
            const beReadyDt = new Date(beReadyByInput.value);
            const receivedDt = new Date(receivedOnInputForValidation.value);
            if (!isNaN(beReadyDt.getTime()) && !isNaN(receivedDt.getTime()) && beReadyDt <= receivedDt) {
              beReadyByInput.setCustomValidity('Be Ready By must be greater than Received On');
            } else {
              beReadyByInput.setCustomValidity('');
            }
          }
        }

        // If Decision changes away from Approved, clear values to avoid stale data
        if (!isApproved) {
          clearFieldValue(implementationStatusEl);
          clearFieldValue(beReadyByInput);
        }
      } finally {
        isApplyingBusinessRules = false;
      }
    };

    // Render calendar HTML
    const renderCalendar = (viewDate: Date, selectedDate: Date | null, input: HTMLInputElement, timeParts: { hour: string; minute: string; period: 'AM' | 'PM' }): string => {
      const year = viewDate.getFullYear();
      const month = viewDate.getMonth();
      const firstDay = new Date(year, month, 1);
      const lastDay = new Date(year, month + 1, 0);
      const clampLoopBound = (value: number, max: number): number => {
        if (!Number.isSafeInteger(value)) {
          return 0;
        }

        return Math.min(Math.max(value, 0), max);
      };
      const daysInMonth = clampLoopBound(lastDay.getDate(), 31);
      const startingDayOfWeek = firstDay.getDay();
      const adjustedStartingDay = startingDayOfWeek === 0 ? 6 : startingDayOfWeek - 1;

      const prevMonth = new Date(year, month - 1, 0);
      const daysInPrevMonth = clampLoopBound(prevMonth.getDate(), 31);
      const trailingDays: number[] = [];
      for (let i = adjustedStartingDay - 1; i >= 0; i--) {
        trailingDays.push(daysInPrevMonth - i);
      }

      const currentMonthDays: number[] = [];
      for (let i = 1; i <= daysInMonth; i++) {
        currentMonthDays.push(i);
      }

      const remainingCells = clampLoopBound(42 - (trailingDays.length + currentMonthDays.length), 42);
      const leadingDays: number[] = [];
      for (let i = 1; i <= remainingCells; i++) {
        leadingDays.push(i);
      }

      const dayNames = isArabic
        ? ['الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت', 'الأحد']
        : ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sat', 'Su'];

      const monthNames = isArabic
        ? ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر']
        : ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

      const monthName = monthNames[month];
      const displayYear = isArabic ? toArabicNumerals(year) : year;

      const isSelected = (day: number, isPrev: boolean, isNext: boolean): boolean => {
        if (isPrev || isNext || !selectedDate) return false;
        const checkDate = new Date(year, month, day);
        return checkDate.toDateString() === selectedDate.toDateString();
      };

      const isToday = (day: number, isPrev: boolean, isNext: boolean): boolean => {
        if (isPrev || isNext) return false;
        const checkDate = new Date(year, month, day);
        const today = new Date();
        return checkDate.toDateString() === today.toDateString();
      };

      const { min, max } = parseInputMinMax(input);
      const isDisabledDay = (date: Date): boolean => {
        const d = toDateOnly(date);
        if (min && d.getTime() < min.getTime()) return true;
        if (max && d.getTime() > max.getTime()) return true;
        return false;
      };

      const calendarId = `calendar-${input.name || input.id || Date.now()}`;

      return `
        <div class="dahc-custom-calendar-card" id="${calendarId}">
          <div class="dahc-calendar-header">
            <button type="button" class="dahc-calendar-nav-btn dahc-calendar-nav-prev" data-action="prev">
              <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M10 12L6 8L10 4" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
              </svg>
            </button>
            <div class="dahc-calendar-month-year">${monthName} ${displayYear}</div>
            <button type="button" class="dahc-calendar-nav-btn dahc-calendar-nav-next" data-action="next">
              <svg width="16" height="16" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M6 4L10 8L6 12" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
              </svg>
            </button>
          </div>
          <div class="dahc-calendar-weekdays">
            ${dayNames.map(day => `<div class="dahc-calendar-weekday">${day}</div>`).join('')}
          </div>
          <div class="dahc-calendar-grid">
            ${trailingDays.map(day => {
        const date = new Date(year, month - 1, day);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-prev ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
              </div>`;
      }).join('')}
            ${currentMonthDays.map(day => {
        const date = new Date(year, month, day);
        const selected = isSelected(day, false, false);
        const today = !!selectedDate && isToday(day, false, false);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day ${selected ? 'dahc-calendar-day-selected' : ''} ${today ? 'dahc-calendar-day-today' : ''} ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
                ${today ? '<span class="dahc-calendar-day-today-dot"></span>' : ''}
              </div>`;
      }).join('')}
            ${leadingDays.map(day => {
        const date = new Date(year, month + 1, day);
        const disabled = isDisabledDay(date);
        return `<div class="dahc-calendar-day dahc-calendar-day-adjacent dahc-calendar-day-next ${disabled ? 'dahc-calendar-day-disabled' : ''}" data-date="${formatDateForInput(date)}" ${disabled ? 'data-disabled="true"' : ''}>
                <span class="dahc-calendar-day-number">${isArabic ? toArabicNumerals(day) : day}</span>
              </div>`;
      }).join('')}
          </div>
          ${enableTimePicker && input.type === "datetime-local" ? `
          <div class="dahc-calendar-footer" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:12px;border-top:1px solid #E5EBF0">
            <select class="dahc-calendar-time-select" data-time-part="hour" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${Array.from({ length: 12 }, (_, index) => String(index + 1).padStart(2, '0')).map((hour) => `<option value="${hour}" ${hour === timeParts.hour ? 'selected' : ''}>${hour}</option>`).join('')}
            </select>
            <select class="dahc-calendar-time-select" data-time-part="minute" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              ${Array.from({ length: 60 }, (_, index) => String(index).padStart(2, '0')).map((minute) => `<option value="${minute}" ${minute === timeParts.minute ? 'selected' : ''}>${minute}</option>`).join('')}
            </select>
            <select class="dahc-calendar-time-select" data-time-part="period" style="padding:6px 8px;border:1px solid #CCD6E0;border-radius:6px">
              <option value="AM" ${timeParts.period === 'AM' ? 'selected' : ''}>AM</option>
              <option value="PM" ${timeParts.period === 'PM' ? 'selected' : ''}>PM</option>
            </select>
            <button type="button" class="btn btn-sm btn-primary dahc-calendar-time-apply" style="margin-left:auto">${isArabic ? 'تطبيق' : 'Apply'}</button>
          </div>
          ` : ''}
        </div>
      `;
    };

    // Update calendar position
    const updateCalendarPosition = (calendarContainer: HTMLElement, trigger: HTMLElement): void => {
      const rect = trigger.getBoundingClientRect();
      const calendar = calendarContainer.querySelector('.dahc-custom-calendar-card') as HTMLElement;
      if (!calendar) return;

      let calendarWidth = calendar.offsetWidth || 350;
      let calendarHeight = calendar.offsetHeight || 400;
      if (calendarWidth === 0 || calendarHeight === 0) {
        calendar.style.display = 'block';
        void calendar.offsetHeight; // Force reflow
        calendarWidth = calendar.offsetWidth || 350;
        calendarHeight = calendar.offsetHeight || 400;
      }

      const gap = 4;
      const padding = 16;
      const viewportHeight = window.innerHeight;
      const viewportWidth = window.innerWidth;

      let top = rect.bottom + gap;
      // Move calendar slightly higher
      const verticalOffset = 10;
      top = top - verticalOffset;
      const topAbove = rect.top - calendarHeight - gap;
      const calendarBottom = top + calendarHeight;
      const maxAllowedBottom = viewportHeight - padding;

      if (calendarBottom > maxAllowedBottom) {
        if (topAbove >= padding) {
          top = rect.top - calendarHeight - gap;
        } else {
          top = viewportHeight - calendarHeight - padding;
        }
      }

      const maxTop = viewportHeight - calendarHeight - padding;
      top = Math.max(padding, Math.min(top, maxTop));

      const calendarBottomFinal = top + calendarHeight;
      if (calendarBottomFinal > rect.top && top < rect.bottom) {
        if (top < rect.top) {
          top = rect.top - calendarHeight - gap;
          top = Math.max(padding, top);
        } else {
          top = rect.bottom + gap;
          top = Math.min(maxTop, top);
        }
      }

      const triggerCenterX = rect.left + (rect.width / 2);
      let left = triggerCenterX - (calendarWidth / 2);

      // Shift calendar a bit to the left to better fit within the modal layout.
      const horizontalOffset = 150;
      left = left - horizontalOffset;
      const maxLeft = viewportWidth - calendarWidth - padding;
      const minLeft = padding;
      left = Math.max(minLeft, Math.min(left, maxLeft));

      calendarContainer.style.top = `${Math.round(top)}px`;
      calendarContainer.style.left = `${Math.round(left)}px`;
    };

    // Show calendar for an input
    const showCalendar = (input: HTMLInputElement): void => {
      // Close all other calendars first
      activeCalendars.forEach((data, otherInput) => {
        if (otherInput !== input && data.isOpen) {
          hideCalendar(otherInput);
        }
      });

      const currentValue = parseInputValue(input.value);
      // Keep empty inputs truly unselected; only use today as the initial visible month.
      const existingState = activeCalendars.get(input);
      const viewDate = existingState?.viewDate || currentValue || new Date();
      const timeParts = currentValue
        ? getTimePartsFromDate(currentValue)
        : {
          hour: existingState?.timeHour || '12',
          minute: existingState?.timeMinute || '00',
          period: existingState?.timePeriod || 'AM'
        };

      // Create or get calendar container
      let calendarContainer = document.getElementById(`calendar-container-${input.name || input.id}`) as HTMLElement;
      if (!calendarContainer) {
        calendarContainer = document.createElement('div');
        calendarContainer.id = `calendar-container-${input.name || input.id}`;
        calendarContainer.className = 'dahc-calendar-container';
        calendarContainer.style.cssText = 'position: fixed; z-index: 10000; pointer-events: none; opacity: 0;';
        document.body.appendChild(calendarContainer);
      }

      const calendarWrapper = document.createElement('div');
      calendarWrapper.className = 'dahc-calendar-wrapper';
      calendarWrapper.style.cssText = `pointer-events: auto; dir: ${isArabic ? 'rtl' : 'ltr'}`;
      calendarWrapper.innerHTML = renderCalendar(viewDate, currentValue, input, timeParts);
      calendarContainer.innerHTML = '';
      calendarContainer.appendChild(calendarWrapper);

      // Prevent clicks inside calendar from closing it
      calendarWrapper.addEventListener('click', (e) => {
        e.stopPropagation();
      });

      // Position calendar
      const trigger = input.parentElement?.querySelector('.date-input-trigger') as HTMLElement || input;
      updateCalendarPosition(calendarContainer, trigger);

      // Make visible
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          updateCalendarPosition(calendarContainer, trigger);
          calendarContainer.style.opacity = '1';
        });
      });

      // Attach event listeners
      const calendarId = `calendar-${input.name || input.id || Date.now()}`;
      const calendarEl = calendarContainer.querySelector(`#${calendarId}`) as HTMLElement;

      const syncCalendarValue = (selectedDate: Date, hour: string, minute: string, period: 'AM' | 'PM'): void => {
        const value = enableTimePicker && input.type === "datetime-local"
          ? combineDateAndTime(selectedDate, hour, minute, period)
          : formatDateForInput(selectedDate);
        input.value = value;
        const displayEl = input.parentElement?.querySelector('.date-input-display') as HTMLElement | null;
        if (displayEl) {
          const parsed = parseInputValue(value);
          if (parsed) {
            displayEl.textContent = enableTimePicker && input.type === "datetime-local"
              ? formatDateTimeForDisplay(parsed)
              : formatDateForDisplay(parsed);
          }
        }
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
      };

      // Month navigation
      calendarEl.querySelectorAll('.dahc-calendar-nav-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
          e.stopPropagation();
          const action = (btn as HTMLElement).dataset.action;
          const newViewDate = new Date(viewDate);
          if (action === 'prev') {
            newViewDate.setMonth(newViewDate.getMonth() - 1);
          } else if (action === 'next') {
            newViewDate.setMonth(newViewDate.getMonth() + 1);
          }
          activeCalendars.set(input, {
            calendarContainer,
            isOpen: true,
            viewDate: newViewDate,
            timeHour: timeParts.hour,
            timeMinute: timeParts.minute,
            timePeriod: timeParts.period
          });
          showCalendar(input); // Re-render with new view date
        });
      });

      // Date selection
      calendarEl.querySelectorAll('.dahc-calendar-day').forEach(dayEl => {
        dayEl.addEventListener('click', (e) => {
          e.stopPropagation();
          const isDisabled = (dayEl as HTMLElement).dataset.disabled === 'true' || dayEl.classList.contains('dahc-calendar-day-disabled');
          if (isDisabled) {
            return;
          }
          const dateStr = (dayEl as HTMLElement).dataset.date;
          if (dateStr) {
            const selectedDate = parseInputValue(dateStr);
            if (!selectedDate) return;

            const selectedHour = (calendarEl.querySelector('[data-time-part="hour"]') as HTMLSelectElement | null)?.value || timeParts.hour;
            const selectedMinute = (calendarEl.querySelector('[data-time-part="minute"]') as HTMLSelectElement | null)?.value || timeParts.minute;
            const selectedPeriod = ((calendarEl.querySelector('[data-time-part="period"]') as HTMLSelectElement | null)?.value || timeParts.period) as 'AM' | 'PM';

            activeCalendars.set(input, {
              calendarContainer,
              isOpen: true,
              viewDate: selectedDate,
              timeHour: selectedHour,
              timeMinute: selectedMinute,
              timePeriod: selectedPeriod
            });

            syncCalendarValue(selectedDate, selectedHour, selectedMinute, selectedPeriod);

            if (enableTimePicker) {
              showCalendar(input);
            } else {
              hideCalendar(input);
            }
          }
        });
      });

      if (enableTimePicker && input.type === "datetime-local") {
        const hourSelect = calendarEl.querySelector('[data-time-part="hour"]') as HTMLSelectElement | null;
        const minuteSelect = calendarEl.querySelector('[data-time-part="minute"]') as HTMLSelectElement | null;
        const periodSelect = calendarEl.querySelector('[data-time-part="period"]') as HTMLSelectElement | null;
        const applyBtn = calendarEl.querySelector('.dahc-calendar-time-apply') as HTMLButtonElement | null;

        const updateTimeState = (): void => {
          const selectedDate = parseInputValue(input.value) || currentValue || viewDate;
          if (!selectedDate) return;
          const selectedHour = hourSelect?.value || timeParts.hour;
          const selectedMinute = minuteSelect?.value || timeParts.minute;
          const selectedPeriod = (periodSelect?.value || timeParts.period) as 'AM' | 'PM';

          activeCalendars.set(input, {
            calendarContainer,
            isOpen: true,
            viewDate: selectedDate,
            timeHour: selectedHour,
            timeMinute: selectedMinute,
            timePeriod: selectedPeriod
          });
          syncCalendarValue(selectedDate, selectedHour, selectedMinute, selectedPeriod);
        };

        hourSelect?.addEventListener('change', updateTimeState);
        minuteSelect?.addEventListener('change', updateTimeState);
        periodSelect?.addEventListener('change', updateTimeState);
        applyBtn?.addEventListener('click', (e) => {
          e.preventDefault();
          e.stopPropagation();
          updateTimeState();
          hideCalendar(input);
        });
      }

      activeCalendars.set(input, {
        calendarContainer,
        isOpen: true,
        viewDate,
        timeHour: timeParts.hour,
        timeMinute: timeParts.minute,
        timePeriod: timeParts.period
      });
    };

    // Initialize each date input
    dateInputs.forEach((input) => {
      // Apply rules before wiring calendar for this input (sets min/max, show/hide, etc.)
      applyBusinessRules();

      // Wrap input with calendar trigger
      if (input.parentElement?.classList.contains('date-input-wrapper')) {
        return; // Already wrapped
      }

      /// changes from taher
      if (enableTimePicker && input.type === "datetime-local") {
        input.type = 'datetime-local';
        input.step = '60';
      }

      const wrapper = document.createElement('div');
      wrapper.className = 'date-input-wrapper';

      const trigger = document.createElement('div');
      trigger.className = 'date-input-trigger';
      trigger.style.cssText = 'cursor: pointer; display: flex; align-items: center;';
      trigger.innerHTML = `
        <svg width="21" height="21" viewBox="0 0 21 21" fill="none" xmlns="http://www.w3.org/2000/svg" style="pointer-events: none;">
          <path d="M7.16663 2.16669V5.50002" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M13.8334 2.16669V5.50002" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M16.3333 3.83331H4.66667C3.74619 3.83331 3 4.57951 3 5.49998V17.1666C3 18.0871 3.74619 18.8333 16.3333 18.8333H16.3333C17.2538 18.8333 18 18.0871 18 17.1666V5.49998C18 4.57951 17.2538 3.83331 16.3333 3.83331Z" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M3 8.83331H18" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
          <path d="M8 13.8334L9.66667 15.5L13 12.1667" stroke="#002F70" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" />
        </svg>
      `;

      input.parentElement?.insertBefore(wrapper, input);
      wrapper.appendChild(input);
      wrapper.appendChild(trigger);

      // Add friendly date display span (shows "dd MMM yyyy" overlaid on the transparent date input)
      const displaySpan = document.createElement('span');
      displaySpan.className = 'date-input-display';
      displaySpan.setAttribute('aria-hidden', 'true');
      // If input already has a value (edit mode), initialize the display span
      if (input.value) {
        const parsed = parseInputValue(input.value);
        if (parsed) {
          displaySpan.textContent = enableTimePicker && input.type === "datetime-local"
            ? formatDateTimeForDisplay(parsed)
            : formatDateForDisplay(parsed);
        }
      }
      wrapper.appendChild(displaySpan);

      // Keep native date UI inert; values are set only through the custom calendar.
      input.readOnly = true;

      // Prevent native date segment focus/selection (blue highlight) before click fires.
      input.addEventListener('mousedown', (e) => {
        e.preventDefault();
      });
      input.addEventListener('pointerdown', (e) => {
        e.preventDefault();
      });
      input.addEventListener('touchstart', (e) => {
        e.preventDefault();
      }, { passive: false });

      // Prevent native date picker from opening
      input.addEventListener('click', (e) => {
        // Don't prevent default if clicking on the trigger area
        const target = e.target as HTMLElement;
        if (target.closest('.date-input-trigger')) {
          return; // Let trigger handle it
        }
        e.preventDefault();
        e.stopPropagation();
        const data = activeCalendars.get(input);
        if (data && data.isOpen) {
          hideCalendar(input);
        } else {
          showCalendar(input);
        }
      });

      input.addEventListener('focus', (e) => {
        e.preventDefault();
        // Blur immediately to suppress the native date picker keyboard popup on mobile.
        // Do NOT call showCalendar here — the 'click' handler opens the calendar.
        // Calling showCalendar on focus then hideCalendar on click (because isOpen=true)
        // is exactly what causes the flash-and-close behaviour on desktop.
        input.blur();
      });

      // Prevent native date picker on keydown
      input.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          const data = activeCalendars.get(input);
          if (data && data.isOpen) {
            hideCalendar(input);
          } else {
            showCalendar(input);
          }
        }
      });

      // Add click handler to trigger
      trigger.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const data = activeCalendars.get(input);
        if (data && data.isOpen) {
          hideCalendar(input);
        } else {
          applyBusinessRules();
          showCalendar(input);
        }
      });

      // Add global click handler only once
      if (!globalClickHandlerAdded) {
        document.addEventListener('click', handleClickOutside, true);
        globalClickHandlerAdded = true;
      }

      // Add global Escape key handler only once
      if (!globalEscapeHandlerAdded) {
        document.addEventListener('keydown', handleEscapeKey);
        globalEscapeHandlerAdded = true;
      }

      // Wire dependent-field rules only once per container
      if (!(container as any).dataset?.dahcRulesWired) {
        (container as any).dataset.dahcRulesWired = 'true';

        const statusEl = (container.querySelector('[name="Status"], #Status') as HTMLInputElement | HTMLSelectElement | null);
        const decisionEl = (container.querySelector('[name="Decision"], #Decision') as HTMLInputElement | HTMLSelectElement | null);
        const receivedOnEl = (container.querySelector('[name="ReceivedOn"], #ReceivedOn') as HTMLInputElement | null);
        const beReadyByEl = (container.querySelector('[name="BeReadyBy"], #BeReadyBy') as HTMLInputElement | null);

        const onRulesChange = (): void => {
          applyBusinessRules();

          // If an open calendar belongs to a field that became constrained, re-render it
          activeCalendars.forEach((data, openInput) => {
            if (data.isOpen) {
              showCalendar(openInput);
            }
          });
        };

        if (statusEl) {
          statusEl.addEventListener('change', onRulesChange);
        }
        if (decisionEl) {
          decisionEl.addEventListener('change', onRulesChange);
        }
        if (receivedOnEl) {
          receivedOnEl.addEventListener('change', onRulesChange);
          receivedOnEl.addEventListener('input', onRulesChange);
        }
        if (beReadyByEl) {
          beReadyByEl.addEventListener('change', onRulesChange);
          beReadyByEl.addEventListener('input', onRulesChange);
        }

        // initial apply
        onRulesChange();
      }
    });

  }

}
