import { WebPartContext } from '@microsoft/sp-webpart-base';

/**
 * Props for the CustomOrgChart component
 */
export interface ICustomOrgChartProps {
  /** SharePoint context providing access to the SPHttpClient and page context */
  context: WebPartContext;
  
  /** Display title for the node chart web part */
  title: string;

  /** Whether to show the title heading above the chart */
  showTitle: boolean;

  /** Name of the SharePoint list containing the node chart data */
  listTitle: string;
}