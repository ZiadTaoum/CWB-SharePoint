export interface IDataSourceConfig {
  listName: string;
  siteUrl?: string;
  fields?: string[];
  filter?: string;
  orderBy?: string;
  top?: number;
}

export interface IChartLegendConfig {
  display?: boolean;
  position?: 'top' | 'bottom' | 'left' | 'right';
  align?: 'start' | 'center' | 'end';
  labels?: {
    boxWidth?: number;
    boxHeight?: number;
    padding?: number;
    fontSize?: number;
    usePointStyle?: boolean;
    pointStyle?: 'circle' | 'rect' | 'rectRounded' | 'triangle';
  };
}

export interface IChartConfig {
  type: 'pie' | 'bar' | 'line' | 'doughnut';
  dataSourceKey: string;
  labelField: string;
  valueField: string;
  title?: string;
  colors?: string[];
  filters?: IFilterConfig[];
  legend?: IChartLegendConfig;
}

export interface IFilterConfig {
  field: string;
  type: 'dropdown' | 'date' | 'text';
  label: string;
  options?: string[];
  dataSourceKey?: string;
  optionTextField?: string;
  optionValueField?: string;
}

export interface IDashboardConfig {
  dataSources: { [key: string]: IDataSourceConfig };
  charts?: IChartConfig[];
  filters?: IFilterConfig[];
  customTemplate?: string;
  customCss?: string;
}
