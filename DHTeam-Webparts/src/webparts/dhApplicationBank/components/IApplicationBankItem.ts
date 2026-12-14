export interface IApplicationBankItem {
  id: number;
  title: string;
  arabicTitle: string;
  url: string;
  arabicUrl: string;
  category: string;
  arabicCategory: string;
  tooltip: string;
  arabicTooltip: string;
  isExternal: boolean;
  show: boolean;
  iconUrl?: string;
}

export interface IApplicationBankApiItem {
  Id: number;
  Title: string;
  ArabicTitle?: string;
  URL?: string;
  ArabicUrl?: string;
  Category?: string;
  ArabicCategory?: string;
  ToolTip?: string;
  ArabicToolTip?: string;
  IsExternal?: boolean;
  Show?: boolean;
  Icon?: any;
}