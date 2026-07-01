import * as React from "react";
import * as ReactDom from "react-dom";
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";

import CustomOrgChart from "./components/CustomOrgChart";
import ErrorBoundary from "./components/ErrorBoundary";

/**
 * Properties interface for the CustomOrgChartWebPart
 */
export interface ICustomOrgChartWebPartProps {
  /** Display title for the node chart */
  title: string;

  /** Whether to show the title heading above the chart */
  showTitle: boolean;

  /** Name of the SharePoint list containing the chart data */
  listTitle: string;
}

/**
 * Node Chart Web Part
 *
 * Renders a multi-level hierarchical chart (a "node chart") from a SharePoint
 * list. It works for any tree-shaped data — org charts, taxonomies, category
 * trees, site maps, and more.
 * The list should contain columns: NodeKey, ParentNodeKey, Name, Description, SmallText, Url, SortOrder, IsVisible
 *
 * Features:
 * - Configurable title and list name via property pane
 * - Responsive design for desktop and mobile
 * - Keyboard accessible (Tab, Enter, Space)
 * - Error handling with helpful messages
 * - Async data loading from SharePoint REST API
 */
export default class CustomOrgChartWebPart extends BaseClientSideWebPart<ICustomOrgChartWebPartProps> {
  /**
   * Renders the web part with error boundary wrapper
   */
  public render(): void {
    const element: React.ReactElement = React.createElement(
      ErrorBoundary,
      null,
      React.createElement(CustomOrgChart, {
        context: this.context,
        title: this.properties.title || "Node Chart",
        showTitle: this.properties.showTitle !== false,
        listTitle: this.properties.listTitle ?? "",
      }),
    );

    ReactDom.render(element, this.domElement);
  }

  /**
   * Cleanup on dispose
   */
  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  /**
   * Configure property pane settings
   */
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: "Configure the node chart web part",
          },
          groups: [
            {
              groupName: "Display Settings",
              groupFields: [
                PropertyPaneToggle("showTitle", {
                  label: "Show heading",
                  onText: "Shown",
                  offText: "Hidden",
                }),
                PropertyPaneTextField("title", {
                  label: "Chart heading",
                  description: "Heading displayed above the chart",
                }),
              ],
            },
            {
              groupName: "Data Source",
              groupFields: [
                PropertyPaneTextField("listTitle", {
                  label: "List name",
                  description:
                    'Exact name of a list on this site. Avoid "&" and other special characters in the list name.',
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}
