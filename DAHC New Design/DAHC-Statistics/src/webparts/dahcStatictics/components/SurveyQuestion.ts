export type SurveyQuestionType =
  | 'text'
  | 'multiline'
  | 'choice'
  | 'number'
  | 'currency'
  | 'date'
  | 'yesNo';

export type SurveyChoiceDisplay = 'dropdown' | 'radio' | 'checkboxes';

export interface ISurveyQuestion {
  internalName?: string;
  title: string;
  type: SurveyQuestionType;
  required: boolean;
  enforceUnique: boolean;
  choices: string[];
  choiceDisplay: SurveyChoiceDisplay;
  allowFillIn: boolean;
  defaultValue: string;
  maxLength: number;
  numberOfLines: number;
  richText: boolean;
  minimumValue: string;
  maximumValue: string;
  decimalPlaces: number;
  currencyLocaleId: number;
  showAsPercentage: boolean;
  dateFormat: 'dateOnly' | 'dateTime';
  dateDisplayFormat: 'standard' | 'friendly';
  dateDefaultType: 'none' | 'today' | 'specific' | 'calculated';
  defaultFormula: string;
  columnFormatting: string;
  validationFormula: string;
  validationMessage: string;
}

export const createEmptySurveyQuestion = (): ISurveyQuestion => ({
  title: '',
  type: 'choice',
  required: false,
  enforceUnique: false,
  choices: ['Enter Choice #1', 'Enter Choice #2', 'Enter Choice #3'],
  choiceDisplay: 'radio',
  allowFillIn: false,
  defaultValue: '',
  maxLength: 255,
  numberOfLines: 6,
  richText: false,
  minimumValue: '',
  maximumValue: '',
  decimalPlaces: -1,
  currencyLocaleId: 1033,
  showAsPercentage: false,
  dateFormat: 'dateOnly',
  dateDisplayFormat: 'standard',
  dateDefaultType: 'none',
  defaultFormula: '',
  columnFormatting: '',
  validationFormula: '',
  validationMessage: ''
});

export const surveyCurrencyFormats: Array<{ value: number; label: string }> = [
  { value: 1033, locale: 'en-US', currency: 'USD', region: 'United States' },
  { value: 14337, locale: 'en-AE', currency: 'AED', region: 'United Arab Emirates' },
  { value: 1025, locale: 'en-SA', currency: 'SAR', region: 'Saudi Arabia' },
  { value: 16385, locale: 'en-QA', currency: 'QAR', region: 'Qatar' },
  { value: 13313, locale: 'en-KW', currency: 'KWD', region: 'Kuwait' },
  { value: 15361, locale: 'en-BH', currency: 'BHD', region: 'Bahrain' },
  { value: 8193, locale: 'en-OM', currency: 'OMR', region: 'Oman' },
  { value: 3073, locale: 'en-EG', currency: 'EGP', region: 'Egypt' },
  { value: 2057, locale: 'en-GB', currency: 'GBP', region: 'United Kingdom' },
  { value: 1031, locale: 'de-DE', currency: 'EUR', region: 'Germany' },
  { value: 1036, locale: 'fr-FR', currency: 'EUR', region: 'France' },
  { value: 1040, locale: 'it-IT', currency: 'EUR', region: 'Italy' },
  { value: 3082, locale: 'es-ES', currency: 'EUR', region: 'Spain' },
  { value: 4105, locale: 'en-CA', currency: 'CAD', region: 'Canada' },
  { value: 3081, locale: 'en-AU', currency: 'AUD', region: 'Australia' },
  { value: 5129, locale: 'en-NZ', currency: 'NZD', region: 'New Zealand' },
  { value: 16393, locale: 'en-IN', currency: 'INR', region: 'India' },
  { value: 1041, locale: 'ja-JP', currency: 'JPY', region: 'Japan' },
  { value: 2052, locale: 'zh-CN', currency: 'CNY', region: 'China' },
  { value: 18441, locale: 'en-SG', currency: 'SGD', region: 'Singapore' },
  { value: 2055, locale: 'de-CH', currency: 'CHF', region: 'Switzerland' },
  { value: 1046, locale: 'pt-BR', currency: 'BRL', region: 'Brazil' },
  { value: 7177, locale: 'en-ZA', currency: 'ZAR', region: 'South Africa' }
].map((format) => ({
  value: format.value,
  label: `${new Intl.NumberFormat(format.locale, { style: 'currency', currency: format.currency, minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(123456)} (${format.region})`
})).concat([
  { value: -1, label: 'EUR 123,456.00 (Euro prefix)' },
  { value: -2, label: '123,456.00 EUR (Euro suffix)' }
]);

export const surveyQuestionTypes: Array<{ value: SurveyQuestionType; label: string }> = [
  { value: 'text', label: 'Single line of text' },
  { value: 'multiline', label: 'Multiple lines of text' },
  { value: 'choice', label: 'Choice (menu to choose from)' },
  { value: 'number', label: 'Number' },
  { value: 'currency', label: 'Currency' },
  { value: 'date', label: 'Date and Time' },
  { value: 'yesNo', label: 'Yes/No (check box)' }
];
