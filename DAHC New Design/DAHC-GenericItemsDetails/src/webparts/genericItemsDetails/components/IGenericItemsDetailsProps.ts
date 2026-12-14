import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IGenericItemsDetailsProps {
  context: WebPartContext;
  siteRoot?: string;
  englishSegment?: string;
  webUrlOverride?: string;
  listTitle: string;
  idParamName: string;
  fallbackParamNames: string[];
  listSelect: string;
  listExpand: string;
  allowRawInTemplates: boolean;
  disableSWNavPreload: boolean;
  detailsTemplate: string;
  customCss: string;
  customScript: string;
  dateFormat: string;
  enableImageDownload?: boolean;
  enableMultiImageDownload?: boolean;
  enableOrderBy: string;     
  orderByField: string;      
  orderByDirection: string; 
  filterConditions?: string;
  filterOperator?: "AND" | "OR";
}
