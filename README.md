# Node Chart

SharePoint Framework web part that renders a **hierarchical node chart** from a SharePoint list.

## Features

- Any-depth tree from flat list data (`NodeKey` / `ParentNodeKey`)
- Responsive layout with adaptive connector lines
- Accessible cards (keyboard, screen readers)
- Optional link on each card (`Url` column)

## Documentation

| Document | Purpose |
| -------- | ------- |
| **[GUIDE.md](GUIDE.md)** | **Start here** — list columns, data rules, deploy, troubleshoot |
| **[DEVELOPER_GUIDE.md](DEVELOPER_GUIDE.md)** | Code changes, build, customization |

## Quick start (local)

```bash
npm install
npm start
```

Open the hosted workbench URL shown in the terminal, add **Node Chart**.

For list setup, column meanings, and production deploy → **[GUIDE.md](GUIDE.md)**.

## Tech

- SPFx 1.23.x · React 17 · TypeScript · SCSS
- SharePoint REST API (production) · mock data (development)
