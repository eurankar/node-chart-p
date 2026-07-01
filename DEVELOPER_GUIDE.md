# Node Chart — Developer Guide

For **list columns, data rules, and deployment** → **[GUIDE.md](GUIDE.md)** (read that first).

This file is for people **changing the code**.

---

## Key files

| File | Role |
| ---- | ---- |
| `components/CustomOrgChart.tsx` | List load, column mapping, tree build, error messages, render |
| `components/CustomOrgChart.module.scss` | Connectors, cards, responsive layout |
| `components/IOrgNode.ts` | TypeScript shape for a node |
| `CustomOrgChartWebPart.ts` | Property pane: title, list name |
| `services/mockDataService.ts` | Sample data when `USE_MOCK_DATA = true` |
| `config/package-solution.json` | Solution version for `.sppkg` |

---

## Data flow

1. Load list fields → map display names to internal names (`resolveColumnMap`).
2. Fetch items → map to `IOrgNode[]` → filter `IsVisible`.
3. `buildTree()` links rows by `NodeKey` / `ParentNodeKey`, sorts by `SortOrder`.
4. `renderTreeNode()` recurses; leaf children use a 2-column box.

Column reference and uniqueness rules live in `COLUMN_SPECS` in `CustomOrgChart.tsx` (same text as **GUIDE.md** and in-app error boxes).

---

## Local development

```bash
npm install
npm start          # hosted workbench + hot reload
npm run build      # production bundle + node-chart.sppkg
```

- **`USE_MOCK_DATA`** in `CustomOrgChart.tsx` — `true` for mock tree, `false` for SharePoint (production).
- **`test-chart.html`** — static preview without SPFx.

---

## Common customizations

**Card click:** edit `openLink()` in `CustomOrgChart.tsx`.

**Colors / layout:** `CustomOrgChart.module.scss` (`.rootCard`, `.headCard`, `.leafGrid`, …).

**New displayed field:** add SharePoint column → extend `IOrgNode`, `COLUMN_SPECS`, mapping in `loadData`, `renderCard`, SCSS.

**Error copy:** `COLUMN_SPECS`, `describeColumns()`, `describeDataRules()`, `describeListSetup()` in `CustomOrgChart.tsx`.

---

## SharePoint quirks handled in code

- Columns created in UI may have internal names `field_1`, `field_2`, … — matched by **display title**.
- Hidden system columns also titled **Name** — custom **Name** column preferred over `FileLeafRef`.
- Column internal name `Name` uses `OData_` prefix in REST `$select`.

---

## Build output

```
sharepoint/solution/node-chart.sppkg
```

Upload to tenant App Catalog; bump `version` in `config/package-solution.json` when redeploying.
