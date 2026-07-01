/**
 * Represents a node in the hierarchical chart.
 * Mapped from SharePoint list items containing node structure and display fields.
 */
export interface IOrgNode {
  /** Unique SharePoint item ID */
  id: number;

  /** SharePoint Title field (optional; the chart ignores it) */
  title: string;

  /** Unique identifier for this node (e.g., "TOP", "BRANCH_A") */
  nodeKey: string;

  /** NodeKey of the parent in the hierarchy; empty string for root node */
  parentNodeKey: string;

  /** Primary label shown on the card */
  name: string;

  /** Secondary text shown under the primary label */
  description: string;

  /** Optional smaller detail line on the card */
  smallText: string;

  /** Optional link opened when the card is clicked */
  url: string;

  /** Sort order within sibling nodes */
  sortOrder: number;

  /** Whether this node should be displayed */
  isVisible: boolean;
}
