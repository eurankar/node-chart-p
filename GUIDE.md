# Node Chart — Guide

**Read this document** for setup, list columns, deployment, and troubleshooting.

| Document | Read when… |
| -------- | ---------- |
| **[GUIDE.md](GUIDE.md)** (this file) | Using or administering the web part — list setup, columns, deploy, fixes |
| **[README.md](README.md)** | Quick project overview and install |
| **[DEVELOPER_GUIDE.md](DEVELOPER_GUIDE.md)** | Changing code, styling, or building the package |

---

## What it is

A SharePoint Framework (SPFx) web part that draws a **hierarchical node chart** from a SharePoint list. Edit the list → the chart updates. No code changes needed for content.

---

## List columns — what to put in each field

One **row** = one **node** on the chart.

| Column | Required | Type | What to enter | Shown on card? |
| ------ | -------- | ---- | ------------- | -------------- |
| **Title** | No | Text (built-in) | Any text; can match **Name**. SharePoint may require it on import. | No |
| **NodeKey** | Yes | Text | **Unique** ID for this row. Any text (`TOP`, `ENG1`, `branch-a`). Used only to link rows. | No |
| **ParentNodeKey** | Yes | Text | **NodeKey of the parent row.** Must match exactly (case-sensitive). **Leave empty only on the top node.** | No |
| **Name** | Yes | Text | Main label. Any text (person, team, product, step, …). | Yes (title) |
| **Description** | No | Text | Subtitle under **Name**. | Yes |
| **SmallText** | No | Text | Small detail line (email, ID, note, …). | Yes |
| **Url** | No | Text / Hyperlink | Full URL. Card opens this link when clicked. Without **Url**, card is not clickable. | No |
| **SortOrder** | No | Number | Among **siblings** only: **smaller number = further left**. Any number works — integers, decimals, or negatives (e.g. `-1`, `0`, `6`, `111`, `1.5`); gaps are fine. Defaults to `0`. | No |
| **IsVisible** | No | Yes/No | `Yes` = show, `No` = hide. Defaults to `Yes`. | — |

### Data rules

- **NodeKey** must be **unique** on every row (duplicates break the tree).
- **One** row should have an **empty ParentNodeKey** (the top of the chart). The chart will render with multiple parent nodes, but that is not guaranteed to work perfectly.
- Every other row's **ParentNodeKey** must equal some row's **NodeKey** (typo → node missing or extra root).
- **SortOrder**: among siblings, **smaller number = further left**. Any number is OK (integers, decimals, negatives). Words like `LEFT` / `RIGHT` in **NodeKey** do not affect layout.
- **Name**, **Description**, **SmallText** are what users see. **NodeKey** / **ParentNodeKey** are internal wiring only.

### Example

```
NodeKey   ParentNodeKey   Name           Description              SortOrder
TOP       (empty)         Alex Morgan    Chief Executive Officer  10
ENG       TOP             Priya Sharma   VP, Engineering          10
ENG1      ENG             Tom Baker      Engineering Lead         10
ENG2      ENG             Sara Khan      Senior Engineer          20
```

Import template: **`NodeChart.csv`** in the repo root (fill **Title** on each row for SharePoint import).

Test fixtures: **`test-data/`** — valid cases and **`test-BREAK-*.csv`** intentional failures — see [test-data/README.md](test-data/README.md).

---

## Set up the SharePoint list

1. **Site contents** → **New** → **List** (blank).
2. List name: simple text (e.g. `NodeChart`). Avoid `&` in the list name.
3. Add columns from the table above (display names must match exactly).
4. Add one row per node; follow the data rules.
5. On a page: add the **Node Chart** web part → property pane → set **List name** → publish.

---

## Build and deploy

**Requirements:** Node.js 22.14.x, SharePoint Online tenant with App Catalog.

```bash
npm install
```

In `CustomOrgChart.tsx`, set `USE_MOCK_DATA = false` for production.

```bash
npm run build
```

Upload `sharepoint/solution/node-chart.sppkg` to the App Catalog → **Deploy** → add the app to your site.

**Update chart content:** edit the list only (no redeploy).  
**Update code/styling:** rebuild, upload new `.sppkg`, replace in App Catalog.

---

## Local development

| Method | Command / file | Purpose |
| ------ | -------------- | ------- |
| Static preview | `npx http-server -p 8899` → open `test-chart.html` | Layout/CSS without SharePoint |
| SPFx workbench | `npm start` → hosted workbench on your tenant | Real web part, local bundle |
| Mock data | `USE_MOCK_DATA = true` in `CustomOrgChart.tsx` | Sample tree without a list |

Hosted workbench URL (replace site path):

`https://your-tenant.sharepoint.com/sites/YourSite/_layouts/15/workbench.aspx`

---

## Troubleshooting

| Symptom | Fix |
| ------- | --- |
| "A list must be added" / no list configured | Property pane → **List name** → exact list name on this site |
| List not found | Spelling, no `&` in list name, list is on **this** site |
| Missing columns error | Add required columns; names must match table above |
| Cards show `1_.000` instead of names | Redeploy latest `.sppkg` (fixes **Name** column resolution) |
| Nothing to show | Add rows; at least one with **IsVisible** = Yes |
| No top node found | Exactly one row with empty **ParentNodeKey** |
| Node missing from chart | **ParentNodeKey** typo or points to wrong **NodeKey** |
| Two separate trees | More than one empty **ParentNodeKey** |
| Wrong left/right order | Change **SortOrder** among siblings (smaller = left); not **NodeKey** text |
| Cards not clickable | Fill **Url** |
| Sample data instead of list | `USE_MOCK_DATA = false` and rebuild |

The web part's orange/red error boxes repeat the column reference and data rules when setup fails.

---

## Project layout

```
src/webparts/customOrgChart/
  CustomOrgChartWebPart.ts     Property pane (title, list name)
  components/CustomOrgChart.tsx   Data load, tree, error messages
  components/CustomOrgChart.module.scss
  services/mockDataService.ts  Dev sample data
config/package-solution.json   Version → .sppkg
NodeChart.csv                  Import template
```

See **[DEVELOPER_GUIDE.md](DEVELOPER_GUIDE.md)** for customization and architecture notes.
