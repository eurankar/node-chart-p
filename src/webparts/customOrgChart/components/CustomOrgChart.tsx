import * as React from 'react';
import { useCallback, useEffect, useMemo, useState } from "react";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import { ICustomOrgChartProps } from "./ICustomOrgChartProps";
import { IOrgNode } from "./IOrgNode";
import { getMockOrgData } from "../services/mockDataService";
import styles from "./CustomOrgChart.module.scss";

/**
 * MARK FOR CHANGE: Local Testing Flag
 * Set USE_MOCK_DATA to false when deploying to production SharePoint
 * This controls whether the component uses mock data (development) or SharePoint API (production)
 */
const USE_MOCK_DATA = false; // Change to false for production!

/**
 * The columns the SharePoint list can contain, with the exact internal name and
 * the SharePoint column type to create. Required columns must exist for the
 * chart to render at all; optional columns only enable extra detail and degrade
 * gracefully when absent. This is the single source of truth for both the data
 * query and the user-facing "missing columns" help text.
 */
const COLUMN_SPECS: ReadonlyArray<{
  name: string;
  type: string;
  required: boolean;
  help: string;
}> = [
  {
    name: "Title",
    type: "Single line of text (built-in)",
    required: false,
    help: "SharePoint item title. Optional — not shown on cards (use Name). Fill for imports if SharePoint requires it.",
  },
  {
    name: "NodeKey",
    type: "Single line of text",
    required: true,
    help: "Unique ID for this row (e.g. TOP, BRANCH_A). Any text. Not shown on cards — only links rows.",
  },
  {
    name: "ParentNodeKey",
    type: "Single line of text",
    required: true,
    help: "NodeKey of this row's parent. Must match another row exactly. Empty only for the top node.",
  },
  {
    name: "Name",
    type: "Single line of text",
    required: true,
    help: "Main label on the card. Any text (person, team, step, product, etc.).",
  },
  {
    name: "Description",
    type: "Single line of text",
    required: false,
    help: "Subtitle under Name on the card. Optional.",
  },
  {
    name: "SmallText",
    type: "Single line of text",
    required: false,
    help: "Small detail line on the card. Optional (email, ID, note, etc.).",
  },
  {
    name: "Url",
    type: "Single line of text",
    required: false,
    help: "Link opened when the card is clicked. Optional — without Url, the card is not clickable.",
  },
  {
    name: "SortOrder",
    type: "Number",
    required: false,
    help: "Order among siblings under the same parent. Smaller number = further left. Any number works (e.g. 0, 6, 111, -5, 1.5). Gaps are fine. Defaults to 0.",
  },
  {
    name: "IsVisible",
    type: "Yes/No",
    required: false,
    help: "Yes = show on chart, No = hide. Defaults to Yes.",
  },
];

/**
 * Constants for configuration.
 */
const CONST = {
  REQUIRED_FIELDS: COLUMN_SPECS.filter((c) => c.required).map((c) => c.name),
  OPTIONAL_FIELDS: COLUMN_SPECS.filter(
    (c) => !c.required && c.name !== "Title",
  ).map((c) => c.name),
};

/**
 * Rules that apply across columns — included in setup and empty-list errors.
 */
const describeDataRules = (): string =>
  "Data rules:\n" +
  "\u2022 One list row = one node on the chart.\n" +
  "\u2022 NodeKey must be unique on every row (duplicates break the tree).\n" +
  "\u2022 One row should have an empty ParentNodeKey (the top of the chart). The chart will render with multiple parent nodes, but that is not guaranteed to work perfectly.\n" +
  "\u2022 Every other row's ParentNodeKey must match some row's NodeKey exactly.\n" +
  "\u2022 SortOrder: among siblings, smaller number appears first (left to right). Any number is OK — whole numbers, decimals, or negatives (e.g. -1, 0, 6, 111). LEFT/RIGHT in NodeKey does not affect layout.\n" +
  "\u2022 Name, Description, and SmallText are what users see on cards.";

/**
 * Builds a readable column reference for error messages.
 */
const describeColumns = (): string =>
  "Column reference:\n" +
  COLUMN_SPECS.map((c) => {
    const req = c.required ? "required" : "optional";
    return `\u2022 ${c.name} (${req}) \u2014 ${c.type}\n  ${c.help}`;
  }).join("\n");

/**
 * Shared setup steps shown when no list is configured or a list must be created.
 */
const describeListSetup = (): string =>
  "How to set up the list:\n" +
  "\u2022 On THIS site: Settings \u2192 Site contents \u2192 New \u2192 List (it's simpler to import data from a csv file).\n" +
  '\u2022 Use a simple list name (letters, numbers, underscores). Avoid "&" and similar characters.\n' +
  "\u2022 Add the columns below (display names must match exactly).\n" +
  "\u2022 Add one row per node. See data rules below.\n\n" +
  describeDataRules() +
  "\n\n" +
  describeColumns();

/**
 * A node of the chart with its resolved children.
 * Built from the flat list via NodeKey / ParentNodeKey.
 */
interface ITreeNode extends IOrgNode {
  children: ITreeNode[];
}

/**
 * Builds a hierarchy of arbitrary depth from a flat list of nodes.
 * - Nodes are linked through nodeKey / parentNodeKey.
 * - Any node whose parent is missing (or has no parent) becomes a root.
 * - Children are sorted by sortOrder at every level.
 */
const buildTree = (nodes: IOrgNode[]): ITreeNode[] => {
  const map = new Map<string, ITreeNode>();
  nodes.forEach((n) => map.set(n.nodeKey, { ...n, children: [] }));

  const roots: ITreeNode[] = [];
  map.forEach((node) => {
    const parent = node.parentNodeKey ? map.get(node.parentNodeKey) : undefined;
    if (parent) {
      parent.children.push(node);
    } else {
      roots.push(node);
    }
  });

  const sortRecursive = (arr: ITreeNode[]): void => {
    arr.sort((a, b) => a.sortOrder - b.sortOrder);
    arr.forEach((n) => sortRecursive(n.children));
  };
  sortRecursive(roots);

  return roots;
};

/**
 * Extracts a human-readable message from a failed SharePoint REST response.
 */
const extractSpError = async (
  response: SPHttpClientResponse,
): Promise<string> => {
  const text = await response.text();
  try {
    const json = JSON.parse(text);
    return (
      json.error?.message?.value ||
      json.error?.message ||
      text ||
      "Unknown error"
    );
  } catch {
    return text || "Unknown error";
  }
};

/** SharePoint field metadata returned from the fields REST endpoint. */
interface ISharePointListField {
  InternalName: string;
  Title: string;
  Hidden?: boolean;
}

/** Logical column names used by the chart (excludes built-in Title). */
const LOGICAL_COLUMNS = COLUMN_SPECS.filter((c) => c.name !== "Title").map(
  (c) => c.name,
);

/** Built-in fields that share display titles with custom columns (e.g. "Name"). */
const SYSTEM_FIELD_INTERNAL_NAMES = new Set([
  "FileLeafRef",
  "LinkFilename",
  "LinkFilenameNoMenu",
  "LinkFilename2",
  "LinkTitle",
  "LinkTitleNoMenu",
  "BaseName",
]);

/**
 * Resolves a logical column to the list field's InternalName.
 * Prefers exact internal-name matches, then visible custom columns over
 * hidden system fields that reuse the same display title (notably "Name").
 */
const resolveFieldInternalName = (
  logical: string,
  fields: ISharePointListField[],
): string | undefined => {
  if (fields.some((f) => f.InternalName === logical)) {
    return logical;
  }

  const matches = fields.filter((f) => f.Title === logical);
  if (matches.length === 0) {
    return undefined;
  }

  const visible = matches.filter((f) => f.Hidden !== true);
  const pool = visible.length > 0 ? visible : matches;

  const customField = pool.find((f) => /^field_\d+$/i.test(f.InternalName));
  if (customField) {
    return customField.InternalName;
  }

  const nonSystem = pool.find(
    (f) => !SYSTEM_FIELD_INTERNAL_NAMES.has(f.InternalName),
  );
  return nonSystem?.InternalName ?? pool[0]?.InternalName;
};

/**
 * Maps each logical column name (e.g. NodeKey) to the list field's InternalName.
 * SharePoint often assigns generic internal names (field_1, field_2) when columns
 * are created in the UI, so we match by internal name first, then by display Title.
 */
const resolveColumnMap = (
  fields: ISharePointListField[],
): Map<string, string> => {
  const map = new Map<string, string>();

  for (const logical of LOGICAL_COLUMNS) {
    const internalName = resolveFieldInternalName(logical, fields);
    if (internalName) {
      map.set(logical, internalName);
    }
  }

  return map;
};

/**
 * SharePoint list-item OData entities expose properties like `Name` that are not
 * custom columns. When a column's internal name matches one of these, $select
 * and the JSON payload must use the OData_ prefix (same rule as fields whose
 * internal name starts with "_").
 */
const ODATA_CONFLICTING_INTERNAL_NAMES = new Set(["Name"]);

const toRestSelectFieldName = (internalName: string): string => {
  if (
    ODATA_CONFLICTING_INTERNAL_NAMES.has(internalName) ||
    internalName.startsWith("_")
  ) {
    return `OData_${internalName}`;
  }
  return internalName;
};

const getItemFieldValue = (
  item: Record<string, unknown>,
  internalName: string,
): unknown => {
  if (!internalName) {
    return undefined;
  }
  const restKey = toRestSelectFieldName(internalName);
  if (restKey in item) {
    return item[restKey];
  }
  return item[internalName];
};

const readTextValue = (
  item: Record<string, unknown>,
  internalName: string,
): string => {
  const value = getItemFieldValue(item, internalName);
  if (value == null) {
    return "";
  }
  if (typeof value === "string") {
    return value;
  }
  if (typeof value === "object" && value !== null && "Url" in value) {
    const url = (value as { Url?: string }).Url;
    return url ?? "";
  }
  return String(value);
};

const readNumberValue = (
  item: Record<string, unknown>,
  internalName: string,
): number => {
  const value = getItemFieldValue(item, internalName);
  if (typeof value === "number" && !Number.isNaN(value)) {
    return value;
  }
  if (typeof value === "string" && value.trim() !== "") {
    const parsed = Number(value);
    return Number.isNaN(parsed) ? 0 : parsed;
  }
  return 0;
};

const readBooleanValue = (
  item: Record<string, unknown>,
  internalName: string,
  defaultValue: boolean,
): boolean => {
  const value = getItemFieldValue(item, internalName);
  if (typeof value === "boolean") {
    return value;
  }
  if (value == null) {
    return defaultValue;
  }
  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (normalized === "yes" || normalized === "true" || normalized === "1") {
      return true;
    }
    if (normalized === "no" || normalized === "false" || normalized === "0") {
      return false;
    }
  }
  return defaultValue;
};

/**
 * CustomOrgChart component
 * Renders a hierarchical node chart from SharePoint list data.
 * Supports an arbitrary number of levels (driven entirely by the data).
 *
 * Features:
 * - Async data loading from SharePoint REST API
 * - Recursive rendering for any depth of hierarchy
 * - Connector lines that adapt to screen size (pure CSS, no fixed widths)
 * - Keyboard accessibility (Enter/Space to open links)
 * - Responsive design (mobile-friendly, horizontal scroll for wide charts)
 * - Error handling and loading states
 */
const CustomOrgChart: React.FC<ICustomOrgChartProps> = ({
  context,
  title,
  showTitle,
  listTitle,
}) => {
  const [nodes, setNodes] = useState<IOrgNode[]>([]);
  const [error, setError] = useState<string>("");
  const [errorKind, setErrorKind] = useState<"setup" | "blocking">("blocking");
  const [loading, setLoading] = useState<boolean>(true);

  /**
   * Loads chart data from SharePoint list or mock data
   */
  useEffect(() => {
    const loadData = async (): Promise<void> => {
      setLoading(true);
      setError("");
      setErrorKind("blocking");

      try {
        // MARK FOR CHANGE: Remove mock data logic when deploying to production
        if (USE_MOCK_DATA) {
          console.log(
            "⚠️  Using MOCK DATA for development. Change USE_MOCK_DATA to false for production!",
          );
          const mockData = await getMockOrgData(500);
          setNodes(mockData);
          return;
        }

        if (!listTitle?.trim()) {
          throw new Error(
            "No SharePoint list has been configured for this chart.\n" +
              "\u2022 Edit the page, select this web part, and open its properties.\n" +
              "\u2022 In the 'List name' field, type the exact name of a list on this site.\n" +
              "\u2022 The list must already exist in this site's Site contents before the chart can load.\n\n" +
              describeListSetup(),
          );
        }

        const webUrl = context?.pageContext?.web?.absoluteUrl;
        if (!webUrl) {
          throw new Error(
            "Unable to retrieve web URL from context. Try removing and re-adding " +
              "the web part, or reload the page.",
          );
        }

        const encodedTitle = encodeURIComponent(listTitle.trim());
        const requestHeaders = { Accept: "application/json;odata=nometadata" };

        // 1) Inspect the list's columns first. This lets us (a) detect a missing
        //    list, (b) tell the user exactly which required columns are missing,
        //    and (c) only request columns that actually exist, so an absent
        //    optional column degrades gracefully instead of failing the load.
        const fieldsUrl =
          `${webUrl}/_api/web/lists/GetByTitle('${encodedTitle}')/fields` +
          `?$select=InternalName,Title,Hidden&$top=500`;

        const fieldsResponse: SPHttpClientResponse =
          await context.spHttpClient.get(
            fieldsUrl,
            SPHttpClient.configurations.v1,
            { headers: requestHeaders },
          );

        if (!fieldsResponse.ok) {
          if (fieldsResponse.status === 404) {
            throw new Error(
              `No list named "${listTitle}" exists on this site.\n` +
                "\u2022 Check the name you typed in the web part's 'List name' field — " +
                "it must match the list's name exactly (as shown at the top of the list or in list settings).\n" +
                "\u2022 If the name is correct but doesn't match in this error message, try editing the list name by typing an extra character and then deleting it.\n" +
                '\u2022 Avoid special characters in the list name (for example "&"). SharePoint often cannot use them, ' +
                'and names like "A&B_list" may not resolve even if the list URL looks similar.\n' +
                "\u2022 The list must be in THIS site's Site contents (Settings \u2192 Site contents). " +
                "A list on another site or subsite won't be found.\n" +
                "\u2022 If the list doesn't exist yet, create it as follows:\n\n" +
                describeListSetup(),
            );
          }
          throw new Error(
            `Couldn't read the list '${listTitle}' (${fieldsResponse.status} ` +
              `${fieldsResponse.statusText}): ${await extractSpError(fieldsResponse)}`,
          );
        }

        const fieldsJson = await fieldsResponse.json();
        const listFields =
          (fieldsJson.value as ISharePointListField[] | undefined) ?? [];
        const columnMap = resolveColumnMap(listFields);

        const missingRequired = CONST.REQUIRED_FIELDS.filter(
          (f) => !columnMap.has(f),
        );
        if (missingRequired.length > 0) {
          throw new Error(
            `The list "${listTitle}" exists, but it's missing required column(s): ` +
              `${missingRequired.join(", ")}.\n` +
              "Create columns whose display names match exactly (case-sensitive). " +
              "SharePoint may store internal names like field_1 — the chart matches by column title.\n\n" +
              describeColumns() +
              "\n\n" +
              describeDataRules() +
              "\n\nAfter adding the missing column(s), reload the page.",
          );
        }

        const optionalInternalNames = CONST.OPTIONAL_FIELDS.filter((f) =>
          columnMap.has(f),
        ).map((f) => columnMap.get(f)!);

        const selectFields = [
          "Id",
          "Title",
          ...CONST.REQUIRED_FIELDS.map((f) =>
            toRestSelectFieldName(columnMap.get(f)!),
          ),
          ...optionalInternalNames.map(toRestSelectFieldName),
        ];

        // 2) Fetch the items. Ordering is done client-side (by SortOrder) so a
        //    missing SortOrder column never breaks the query.
        const url =
          `${webUrl}/_api/web/lists/GetByTitle('${encodedTitle}')/items` +
          `?$select=${selectFields.join(",")}&$top=5000`;

        const response: SPHttpClientResponse = await context.spHttpClient.get(
          url,
          SPHttpClient.configurations.v1,
          { headers: requestHeaders },
        );

        if (!response.ok) {
          throw new Error(
            `Couldn't load items from '${listTitle}' (${response.status} ` +
              `${response.statusText}): ${await extractSpError(response)}`,
          );
        }

        const json = await response.json();
        const items = json.value as Record<string, unknown>[] | undefined;

        if (!items || !Array.isArray(items)) {
          throw new Error(
            "SharePoint returned an unexpected response format. Please reload the page.",
          );
        }

        const col = (logical: string): string => columnMap.get(logical) ?? "";

        const mapped: IOrgNode[] = items
          .map((item) => ({
            id: item.Id as number,
            title: readTextValue(item, "Title"),
            nodeKey: readTextValue(item, col("NodeKey")),
            parentNodeKey: readTextValue(item, col("ParentNodeKey")),
            name:
              readTextValue(item, col("Name")) || readTextValue(item, "Title"),
            description: readTextValue(item, col("Description")),
            smallText: readTextValue(item, col("SmallText")),
            url: readTextValue(item, col("Url")),
            sortOrder: columnMap.has("SortOrder")
              ? readNumberValue(item, col("SortOrder"))
              : 0,
            isVisible: columnMap.has("IsVisible")
              ? readBooleanValue(item, col("IsVisible"), true)
              : true,
          }))
          .filter((node) => node.isVisible);

        setNodes(mapped);
      } catch (e) {
        const errorMessage =
          e instanceof Error ? e.message : "Unknown error occurred";
        setErrorKind(!listTitle?.trim() ? "setup" : "blocking");
        setError(errorMessage);
        console.error("Node chart data loading failed:", e);
      } finally {
        setLoading(false);
      }
    };

    // eslint-disable-next-line no-void
    void loadData();
  }, [context, listTitle]);

  /**
   * Memoized hierarchy of arbitrary depth, built from the flat list.
   */
  const roots = useMemo(() => buildTree(nodes), [nodes]);

  /**
   * Opens the node's link URL in a new window when Url is set.
   */
  const openLink = useCallback((node: IOrgNode): void => {
    if (!node.url?.trim()) {
      return;
    }
    window.open(node.url, "_blank", "noopener,noreferrer");
  }, []);

  /**
   * Renders an individual chart card.
   * `depth` lets the top of the hierarchy be styled differently (0 = root).
   */
  const renderCard = useCallback(
    (node: IOrgNode, depth: number): JSX.Element => {
      const isClickable = !!node.url?.trim();
      const detailSuffix = node.smallText ? ` (${node.smallText})` : "";
      const ariaLabel = `${node.name}, ${node.description}${detailSuffix}`;

      const levelClass =
        depth === 0 ? styles.rootCard : depth === 1 ? styles.headCard : "";

      return (
        <div
          className={`${styles.card} ${levelClass} ${isClickable ? styles.clickable : ""}`}
          onClick={() => openLink(node)}
          onKeyDown={(e) => {
            if (isClickable && (e.key === "Enter" || e.key === " ")) {
              e.preventDefault();
              openLink(node);
            }
          }}
          role={isClickable ? "button" : "article"}
          tabIndex={isClickable ? 0 : -1}
          aria-label={ariaLabel}
          title={isClickable ? `Open link for ${node.name}` : ariaLabel}
        >
          <div className={styles.name}>{node.name}</div>
          {node.description && (
            <div className={styles.description}>{node.description}</div>
          )}
          {node.smallText && (
            <div className={styles.smallText}>{node.smallText}</div>
          )}
        </div>
      );
    },
    [openLink],
  );

  /**
   * Recursively renders a node and all of its descendants as a tree.
   * Connector lines are drawn entirely in CSS relative to each node, so they
   * stay aligned at any screen size and any depth.
   */
  const renderTreeNode = useCallback(
    (node: ITreeNode, depth: number): JSX.Element => {
      const children = node.children;
      const hasChildren = children.length > 0;

      // A "leaf group" is a set of children that have no reports of their own.
      // These stack into a compact 2-column box with a single connector line,
      // instead of spreading out horizontally.
      const isLeafGroup =
        hasChildren && children.every((c) => c.children.length === 0);

      return (
        <li key={node.id} className={styles.treeNode} role="listitem">
          {renderCard(node, depth)}

          {isLeafGroup && (
            <div className={styles.leafGroup}>
              <div
                className={`${styles.leafGrid} ${children.length === 1 ? styles.singleColumn : ""}`}
                role="list"
              >
                {children.map((child) => (
                  <div
                    key={child.id}
                    className={styles.leafItem}
                    role="listitem"
                  >
                    {renderCard(child, depth + 1)}
                  </div>
                ))}
              </div>
            </div>
          )}

          {hasChildren && !isLeafGroup && (
            <ul className={styles.treeChildren} role="list">
              {children.map((child) => renderTreeNode(child, depth + 1))}
            </ul>
          )}
        </li>
      );
    },
    [renderCard],
  );

  // ============================================================================
  // Render: Loading State
  // ============================================================================
  if (loading) {
    return (
      <div className={styles.orgChart} role="status" aria-live="polite">
        <div className={styles.message}>Loading chart...</div>
      </div>
    );
  }

  // ============================================================================
  // Render: Error State
  // ============================================================================
  if (error) {
    const isSetup = errorKind === "setup";
    return (
      <div className={styles.orgChart} role={isSetup ? "status" : "alert"}>
        <div className={isSetup ? styles.setupNotice : styles.error}>
          <div className={isSetup ? styles.setupTitle : styles.errorTitle}>
            {isSetup ? "A list must be added" : "Unable to load chart"}
          </div>
          <div className={isSetup ? styles.setupMessage : styles.errorMessage}>
            {error}
          </div>
        </div>
      </div>
    );
  }

  // ============================================================================
  // Render: Empty / No Root Node
  // ============================================================================
  if (roots.length === 0) {
    const isEmpty = nodes.length === 0;
    return (
      <div className={styles.orgChart} role="alert">
        <div className={styles.error}>
          <div className={styles.errorTitle}>
            {isEmpty ? "Nothing to show" : "No top of the chart found"}
          </div>
          <div className={styles.errorMessage}>
            {isEmpty
              ? `The '${listTitle}' list has no visible items yet.\n\n` +
                "Add one row per node. Start with the top node:\n" +
                "\u2022 NodeKey: any unique ID (e.g. TOP)\n" +
                "\u2022 ParentNodeKey: leave empty\n" +
                "\u2022 Name: label shown on the card\n\n" +
                describeDataRules()
              : `No top node found — every row has a ParentNodeKey pointing to another row ` +
                `(or ParentNodeKey values don't match any NodeKey).\n\n` +
                "Fix: set ParentNodeKey to empty on exactly one row (the top of the chart). " +
                "Every other row's ParentNodeKey must match its parent's NodeKey exactly.\n\n" +
                describeDataRules()}
          </div>
        </div>
      </div>
    );
  }

  // ============================================================================
  // Render: Node Chart (recursive, any depth)
  // ============================================================================
  return (
    <div className={styles.orgChart}>
      {showTitle && title ? (
        <h1 className={styles.webPartTitle}>{title}</h1>
      ) : null}

      <div className={styles.treeScroll}>
        <ul className={styles.tree} role="list">
          {roots.map((root) => renderTreeNode(root, 0))}
        </ul>
      </div>
    </div>
  );
};

export default CustomOrgChart;