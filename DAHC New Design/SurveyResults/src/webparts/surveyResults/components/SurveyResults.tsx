import * as React from 'react';
import styles from './SurveyResults.module.scss';
import { 
  MessageBar, 
  MessageBarType, 
  // Spinner, 
  PrimaryButton, 
  // DefaultButton,
  // TextField,
  // Checkbox,
  // DatePicker,
  // SpinButton,
  // ComboBox,
  // IComboBoxOption,
  // // BasePeoplePicker,
  // NormalPeoplePicker,
  // IPersonaProps
} from '@fluentui/react';
import { SPHttpClient } from '@microsoft/sp-http';

// Import recharts as any to avoid TypeScript errors
import * as Recharts from 'recharts';
const { PieChart,  Pie,  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } = Recharts as any;

interface IRatingSubQuestion {
  id: string;
  text: string;
}


interface IQuestion {
  id: string;
  question: string;
  type: string; // Changed to string to support more field types
  choices?: string[];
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
  selectedList: string | null;

}

export interface ISurveyResultsProps {
  description: string;
  context: any;
  questionsPerPage?: number;
  selectedList?: string;
  languageMode?: 'en' | 'both'; // Add this property
}

export default class SurveyResults extends React.Component<ISurveyResultsProps, ISurveyState> {
  public static defaultProps: Partial<ISurveyResultsProps> = {
    questionsPerPage: 5
  };
  
  constructor(props: ISurveyResultsProps) {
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

      showResults: true,
      surveyResults: [],
      selectedList: null,

    };
  }

  

public async componentDidMount(): Promise<void> {
  console.log("🚀 componentDidMount Running");

  try {
    // Read list name from URL or fallback to props
    const urlParams = new URLSearchParams(window.location.search);
    const listFromUrl = urlParams.get('list');
    const selectedList = listFromUrl || this.props.selectedList;

    if (!selectedList) {
      this.setState({
        loading: false,
        error: "No survey list provided via URL or props.",
        selectedList: null
      });
      return;
    }

    this.setState({ selectedList });

    console.log("📋 Using selectedList:", selectedList);

    const hasSubmitted = await this.checkUserSubmission(selectedList);

    if (hasSubmitted) {
      await this.loadSurveyQuestions(selectedList);
      await this.fetchSurveyResults(selectedList);
    } else {
      await this.loadSurveyQuestions(selectedList);
    }

    this.setState({ loading: false });

  } catch (err) {
    console.error("❌ Error in componentDidMount:", err);
    this.setState({
      loading: false,
      error: "Failed to initialize survey. Please try again later."
    });
  }
}

  
  

public async componentDidUpdate(prevProps: ISurveyResultsProps): Promise<void> {
  if (prevProps.selectedList !== this.props.selectedList) {
    const selectedList = this.props.selectedList;
    if (!selectedList) return;

    this.setState({ loading: true, error: null });

    const hasSubmitted = await this.checkUserSubmission(selectedList);

    if (hasSubmitted) {
      await this.loadSurveyQuestions(selectedList);
      await this.fetchSurveyResults(selectedList);
    } else {
      await this.loadSurveyQuestions(selectedList);
    }

    this.setState({ loading: false, selectedList });
  }
}

  


private async checkUserSubmission(selectedList: string): Promise<boolean> {
  console.log("🔍 checkUserSubmission called");
  
  console.log("✅ Using selectedList in method:", selectedList);

    if (!selectedList) {
      console.error("❌ No selected list provided.");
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
        selectedList
      )}')/items?$select=Id,Author/Name&$expand=Author&$top=100`;
  
      console.log("🛰️ Submission check URL:", url);
  
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) throw new Error("Failed to fetch user submissions");
  
      const data = await response.json();
  
      const hasSubmitted = data.value.some((item: any) => item.Author?.Name === loginName);
  
      this.setState({ showResults: hasSubmitted, loading: false });
      return hasSubmitted;
    } catch (err) {
      console.error("❌ Error in checkUserSubmission:", err);
      this.setState({
        loading: false,
        error: "Failed to check previous submissions. Please try again later."
      });
      return false;
    }
  }
  
  
  
  
  
  
  
  
  
  
  
  
  


  private async fetchSurveyResults(selectedList: string): Promise<void> {
    
    console.log("✅ Using selectedList in method:", selectedList);

    if (!selectedList) {
      return;
    }
  
    try {
      // Get all survey responses
      const responsesUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(selectedList)}')/items?$top=5000`;
      
      const responsesResponse = await this.props.context.spHttpClient.get(
        responsesUrl,
        SPHttpClient.configurations.v1
      );
  
      if (!responsesResponse.ok) {
        throw new Error(`HTTP error ${responsesResponse.status}`);
      }
  
      const responsesData = await responsesResponse.json();
      
      console.log("📊 Raw responses fetched:", responsesData.value);
      console.log("📊 Setting surveyResults state:", responsesData.value.length);
      
      // Process and structure the responses data as needed
      // This will depend on how your survey data is structured
      this.setState({
        surveyResults: responsesData.value || [],
        loading: false
      });
    } catch (error) {
      console.error('Error fetching survey results:', error);
      this.setState({ 
        error: 'Failed to load survey results. Please try again later.',
        loading: false 
      });
    }
  }
  


  // private renderSurveyResults(): React.ReactNode {

  //   console.log("📊 Rendering surveyResults with count:", this.state.surveyResults.length);

  //   const { questions, surveyResults } = this.state;
    
  //   if (surveyResults.length === 0) {
  //     return <MessageBar>No survey responses found.</MessageBar>;
  //   }
  
  //   return (
  //     <div className={styles.resultsContainer}>
  //       <h2>Survey Results</h2>
        
  //       {questions.map(question => {
  //         if (question.type === 'page_separator') return null;
          
  //         return (
  //           <div key={question.id} className={styles.resultChart}>
  //             <h3>{this.renderText(question.question)}</h3>
  //             {this.renderQuestionChart(question, surveyResults)}
  //           </div>
  //         );
  //       })}
  //     </div>
  //   );
  // }
  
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
          return this.renderTextChart(question, results);
        default:
          return <div>Chart not available for this question type</div>;
      }
    } catch (error) {
      console.error(`Error rendering chart for ${question.question}:`, error);
      return <div>Error rendering chart</div>;
    }
  }
  

  private renderDateChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const dateResponses = results
      .map(result => fieldName ? new Date(result[fieldName]) : null)
      .filter(date => date && !isNaN(date.getTime()));
  
    if (dateResponses.length === 0) {
      return <div>No date responses available</div>;
    }
  
    // Sort dates chronologically
    dateResponses.sort((a, b) => (a && b ? a.getTime() - b.getTime() : 0));
  
    // Option 1: Daily/Weekly/Monthly distribution
    const timeDistribution = this.analyzeDateDistribution(dateResponses.filter((date): date is Date => date !== null));
  
    // Option 2: Over time line chart
    // const overTimeData = this.analyzeDatesOverTime(dateResponses.filter((date): date is Date => date !== null));
  
    return (
      <div>
        <h4>Response Distribution Over Time</h4>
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
  

      </div>
    );
  }

  private analyzeDateDistribution(dates: Date[]): { period: string; count: number }[] {
    // Group by month/year by default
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
      .map(result => fieldName ? result[fieldName] : '')
      .filter(text => text && text.trim().length > 0);
  
    if (textResponses.length === 0) {
      return <div>No text responses available</div>;
    }
  
    // Get the last 6 responses (most recent first)
    const lastThreeResponses = [...textResponses].reverse().slice(0, 3);
  
    // Keep the length distribution analysis
    // const lengthData = this.analyzeResponseLengths(textResponses);
  
    return (
      <div>
        <h4>Latest Responses</h4>
        <div className={styles.textResponsesContainer}>
          {lastThreeResponses.map((response, index) => (
            <div key={index} className={styles.textResponse}>
              {/* <p><strong>Response #{textResponses.length - index}:</strong></p> */}
              <p>{response}</p>
            </div>
          ))}
        </div>
  
      </div>
    );
  }
  
  
  private renderChoiceChart(question: IQuestion, results: any[]): React.ReactNode {
    const fieldName = question.internalName;
    const counts: { [key: string]: number } = {};
  
    results.forEach(result => {
      const value = fieldName ? result[fieldName] : undefined;
      if (value) {
        counts[value] = (counts[value] || 0) + 1;
      }
    });
  
    const total = Object.values(counts).reduce((sum, val) => sum + val, 0);
    const data = Object.entries(counts).map(([choice, count]) => ({
      label: choice,
      percent: Math.round((count / total) * 100)
    }));
  
    return (
      <div className={styles.choiceCard}>
        {data.map((item, index) => (
          <div key={index} className={styles.choiceRow}>
            <div className={styles.choiceLabel}>{item.label}</div>
            <div className={styles.choiceBarContainer}>
              <div className={styles.choiceBar} style={{ width: `${item.percent}%` }}></div>
              <div className={styles.choicePercent}>{item.percent}%</div>
            </div>
          </div>
        ))}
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
            <Pie data={data} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={100} fill="#8884d8" label />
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
    
    // Initialize data structure
    const ratingData: { [key: string]: { [rating: string]: number } } = {};
    
    subQuestions.forEach(subQ => {
      ratingData[subQ.text] = {};
      for (let i = ratingOptions.min; i <= ratingOptions.max; i++) {
        ratingData[subQ.text][i] = 0;
      }
    });
    
    // Count ratings
    results.forEach(result => {
      const ratingValues = fieldName ? result[fieldName] : undefined;
      if (ratingValues && Array.isArray(ratingValues)) {
        ratingValues.forEach((rating: any) => {
          if (rating.Question && rating.Answer !== undefined) {
            const question = rating.Question;
            const answer = rating.Answer;
            if (ratingData[question] && answer > 0) { // Skip N/A (value 0)
              ratingData[question][answer] = (ratingData[question][answer] || 0) + 1;
            }
          }
        });
      }
    });
    
    // Format for chart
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
            {Array.from({ length: ratingOptions.max - ratingOptions.min + 1 }, 
              (_, i) => {
                const rating = i + ratingOptions.min;
                return <Bar key={`rating${rating}`} dataKey={`rating${rating}`} name={`Rating ${rating}`} fill={`hsl(${220 + (i * 30)}, 70%, 60%)`} />
              }
            )}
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
    
    const bins: {[key: string]: number} = {};
    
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
    const median = values.sort((a, b) => a - b)[Math.floor(values.length / 2)];
    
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
  
  
  

  private async loadSurveyQuestions(selectedList: string): Promise<void> {
    console.log("✅ Using selectedList in method:", selectedList);

    if (!selectedList) {
      this.setState({
        error: "Please select a survey list in the web part properties.",
        loading: false
      });
      return;
    }
  
    try {
      this.setState({ loading: true, error: null });
  
      const listUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(selectedList ?? '')}')`;
  
      const listResponse = await this.props.context.spHttpClient.get(
        `${listUrl}?$select=BaseTemplate,Id`,
        SPHttpClient.configurations.v1
      );
  
      if (!listResponse.ok) {
        this.setState({
          error: `The list '${selectedList}' doesn't exist or you don't have permission to access it.`,
          loading: false
        });
        return;
      }
  
      const listData = await listResponse.json();
      const isSurveyList = listData.BaseTemplate === 102;
  
      const fieldsResponse = await this.props.context.spHttpClient.get(
        `${listUrl}/fields`,
        SPHttpClient.configurations.v1
      );
  
      const fieldsData = await fieldsResponse.json();
      const questionFields = fieldsData.value.filter((field: any) => {
        if (isSurveyList) {
          return !field.Hidden &&
                 !field.InternalName.startsWith('_') &&
                 field.InternalName !== 'Title' &&
                 field.InternalName !== 'ContentType' &&
                 !field.ReadOnlyField;
        } else {
          return !field.Hidden &&
                 field.FromBaseType === false &&
                 field.InternalName !== 'Title' &&
                 !field.InternalName.startsWith('_');
        }
      });
  
      const questions: IQuestion[] = [];
      const lookupPromises: Promise<void>[] = [];
      const lookupData: { [key: string]: any[] } = {};
  
      for (const field of questionFields) {
        let questionType: string = 'text';
        let choices: string[] | undefined;
        let lookupList: string | undefined;
        let lookupField: string | undefined;

        let min: number | undefined = field.MinimumValue !== undefined ? parseFloat(field.MinimumValue) : undefined;
        let max: number | undefined = field.MaximumValue !== undefined ? parseFloat(field.MaximumValue) : undefined;

        // Log for debugging
        console.log(`Field "${field.Title}" - min: ${min}, max: ${max}, type: ${field.TypeAsString}`);


        // const allowMultiple = field.TypeAsString === 'UserMulti';

          // Log the field being processed
        console.log('Processing field:', field);
        // --- CUSTOM DETECTION BASED ON TITLE ---
        if (field.TypeAsString === 'GridChoice') {
          questionType = 'rating';
          
          questions.push({
            id: field.Id,
            question: field.Title,
            type: questionType,
            internalName: field.InternalName,
            required: field.Required,
            subQuestions: field.Choices?.map((choice: string, index: number) => ({
              id: `subq_${index}`,
              text: choice
            })) || [],
            // Include rating scale metadata from field definition
            ratingOptions: {
              min: field.GridStartNumber || 1,
              max: field.GridEndNumber || 5,
              labels: {
                low: field.GridTextRangeLow || 'Low',
                mid: field.GridTextRangeAverage || 'Medium',
                high: field.GridTextRangeHigh || 'High',
                na: field.GridNAOptionText || 'N/A'
              }
            },

          });
          continue;
        }
        
        
  
        // --- BASED ON FIELD TYPES ---
        else if (field.TypeAsString === 'Choice' || field.TypeAsString === 'MultiChoice') {
          questionType = 'choice';
          choices = field.Choices || [];
          console.log('Detected choice question:', field.Title, 'Choices:', choices);

        }
  
        else if (field.TypeAsString === 'Number') {
          questionType = field.Title.includes('Rating') ? 'rating' : 'number';
        }
  
        else if (field.TypeAsString === 'DateTime') {
          questionType = 'datetime';
        }
  
        else if (field.TypeAsString === 'Text') {
          questionType = 'singlelinetext';
        }
  
        else if (field.TypeAsString === 'Note') {
          questionType = 'multilinetext';
        }
  
        else if (field.TypeAsString === 'Currency') {
          questionType = 'currency';
        }
  
        else if (field.TypeAsString === 'Boolean') {
          questionType = 'yesno';
        }
  
        else if (field.TypeAsString === 'Lookup') {
          questionType = 'lookup';
          lookupList = field.LookupList;
          lookupField = field.LookupField;
  
          if (lookupList) {
            const fetchLookup = async () => {
              try {
                const lookupItemsResponse = await this.props.context.spHttpClient.get(
                  `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${lookupList}')/items?$select=Id,${lookupField}`,
                  SPHttpClient.configurations.v1
                );
                if (lookupItemsResponse.ok) {
                  const lookupItemsData = await lookupItemsResponse.json();
                  lookupData[field.Id] = lookupItemsData.value;
                }
              } catch (error) {
                console.error(`Error fetching lookup data for ${field.Title}:`, error);
              }
            };
            lookupPromises.push(fetchLookup());
          }
        }
  
        else if (field.TypeAsString === 'UserMulti') {
          questionType = 'person';
          
          questions.push({
            id: field.Id,
            question: field.Title,
            type: questionType,
            internalName: field.InternalName,
            required: field.Required,
            allowMultiple: true, // Always true for UserMulti
            entityPropertyName: field.EntityPropertyName,
            lookupList: field.LookupList,
            lookupField: field.LookupField
          });
        }
        
  
        else if (field.TypeAsString === 'TaxonomyFieldType') {
          questionType = 'managed_metadata';
        }
  
        else if (field.TypeAsString === 'PageSeparator' || (field.Title && field.Title.toLowerCase().includes('page separator'))) {
          questionType = 'page_separator';
        }
  
        else if (field.TypeAsString === 'External') {
          questionType = 'external';
        }
  
        // Add to questions list
        questions.push({
          id: field.Id,
          question: field.Title,
          type: questionType,
          choices,
          lookupList,
          lookupField,
          internalName: field.InternalName,
          required: field.Required,
          min,
          max
        });
      }
  
      // Wait for lookups
      if (lookupPromises.length > 0) {
        await Promise.all(lookupPromises);
      }
  
      const questionsPerPage = this.props.questionsPerPage || 5;
      const nonSeparatorQuestions = questions.filter(q => q.type !== 'page_separator');
      const totalPages = Math.max(1, Math.ceil(nonSeparatorQuestions.length / questionsPerPage));
  
      this.setState({
        questions,
        loading: false,
        totalPages,
        currentPage: 1,
        lookupData
      });

      const responses: { [key: string]: any } = {};

questions.forEach(q => {
  if (q.type === 'yesno') {
    responses[q.id] = false; 
  }
});

this.setState(prev => ({
  ...prev,
  responses: {
    ...responses,
    ...prev.responses
  }
}));

  
    } catch (error) {
      console.error('Error fetching survey questions:', error);
      this.setState({
        error: 'Failed to load survey questions. Check console for details.',
        loading: false
      });
    }
    this.setState({ loading: false });

  }


  
  public render(): React.ReactNode {
    const { loading, error, surveyResults, questions } = this.state;
    const selectedList = this.props.selectedList || this.state.selectedList;
  
    if (loading) return <div>Loading...</div>;
  
    if (error) {
      return (
        <div className={styles.survey}>
          <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>
          <PrimaryButton
            text="Retry"
            onClick={() => {
              this.setState({ loading: true, error: null });
              this.componentDidMount();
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
  
    // Simple, normal rendering: title + list of questions with their charts
    return (
      <div className={ styles.fullLayout}>
        <h2>Survey Results</h2>
  
        {surveyResults.length === 0 && (
          <MessageBar messageBarType={MessageBarType.info}>No survey responses found.</MessageBar>
        )}
  
        <div >
          {questions
            .filter(q => q.type !== 'page_separator')
            .map(question => (
              <div key={question.id} >
                <h3 >{this.renderText(question.question)}</h3>
                <div >
                  {this.renderQuestionChart(question, surveyResults)}
                </div>
              </div>
            ))}
        </div>
      </div>
    );
  }
  
  
  

  
  
}

