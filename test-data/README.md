# Test CSV files

Import into a **blank SharePoint list** (columns are created from the CSV header). See [GUIDE.md](../GUIDE.md).

**Format rules (all files):** every row has a filled **Title**, empty `ParentNodeKey` is `""`, exactly **9 columns**, no blank lines between rows.

## Valid fixtures (should render)

| File | What it tests |
| ---- | ------------- |
| [test-simple.csv](test-simple.csv) | Smallest useful tree: 1 root, 2 branches, 3 leaves |
| [test-linear-chain.csv](test-linear-chain.csv) | Single-child chain (5 levels) |
| [test-deep.csv](test-deep.csv) | 5-level depth + wide sibling row |
| [test-dual-root.csv](test-dual-root.csv) | Two top nodes (two side-by-side trees) |
| [test-sort-order.csv](test-sort-order.csv) | Negative, decimal, and gapped SortOrder |
| [test-mixed-fields.csv](test-mixed-fields.csv) | Empty fields, hidden row, special characters, no Url |
| [test-leaf-box.csv](test-leaf-box.csv) | 11 leaf siblings (2-column box) |

## BREAK fixtures (should fail or misbehave)

| File | Expected result |
| ---- | ---------------- |
| [test-BREAK-no-root-cycle.csv](test-BREAK-no-root-cycle.csv) | **Web part error:** “No top of the chart found” (A→B→C→A ring) |
| [test-BREAK-all-hidden.csv](test-BREAK-all-hidden.csv) | **Web part error:** “Nothing to show” (all rows `IsVisible` = No) |
| [test-BREAK-wrong-column-names.csv](test-BREAK-wrong-column-names.csv) | **Web part error:** missing required columns (`PersonName` not `Name`) |
| [test-BREAK-self-parent.csv](test-BREAK-self-parent.csv) | **Render failure** — `ParentNodeKey` = `NodeKey` |
| [test-BREAK-import-empty-rows.csv](test-BREAK-import-empty-rows.csv) | Import OK → **delete the placeholder row** → web part “Nothing to show” |
| [test-BREAK-import-missing-title.csv](test-BREAK-import-missing-title.csv) | Import OK; clear **Title** in list UI to test SharePoint validation |
| [test-BREAK-duplicate-nodekey.csv](test-BREAK-duplicate-nodekey.csv) | **No error** — duplicate `NodeKey`; chart wrong |
| [test-BREAK-bad-parent-keys.csv](test-BREAK-bad-parent-keys.csv) | **No error** — bad `ParentNodeKey`; extra roots |

**Tip:** Use one list per file (e.g. `NodeChart_Simple`, `NodeChart_BREAK_cycle`).
