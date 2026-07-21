<p align="center">
  <img src="assets/icon-80.png" width="80" height="80" alt="Excel AI Assistant icon">
</p>

# Excel AI Assistant

[![CI](https://github.com/ntkrnlmp/excel-ai-assistant/actions/workflows/ci.yml/badge.svg)](https://github.com/ntkrnlmp/excel-ai-assistant/actions/workflows/ci.yml)
[![TypeScript](https://img.shields.io/badge/TypeScript-5-3178C6?style=flat-square&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![React](https://img.shields.io/badge/React-18-20232A?style=flat-square&logo=react&logoColor=61DAFB)](https://react.dev/)
[![Office.js](https://img.shields.io/badge/Office.js-Excel-217346?style=flat-square&logo=microsoftexcel&logoColor=white)](https://learn.microsoft.com/office/dev/add-ins/excel/)

A conversational Office add-in that can inspect an Excel workbook, answer questions about selected data, and request a controlled set of workbook operations through Office.js.

The model never receives a generic JavaScript execution tool. It can request only named capabilities, inputs are validated before dispatch, and every workbook mutation requires user confirmation.

## Contents

- [What it can do](#what-it-can-do)
- [Quick start](#quick-start)
- [Example workflow](#example-workflow)
- [Capability boundary](#capability-boundary)
- [Architecture](#architecture)
- [Verification](#verification)
- [Project structure](#project-structure)
- [Deployment and data safety](#deployment-and-data-safety)

## What it can do

| Area | Supported operations |
|---|---|
| Workbook context | List sheets and tables, inspect the active sheet and selection |
| Data access | Read ranges and table rows, inspect formulas, list charts |
| Editing | Write values, set or repair formulas, format and autofit ranges |
| Structure | Create tables, charts, and worksheets |
| Organization | Sort ranges, filter tables, and clear filters |
| Conversation | Stream responses, retain local history, branch chats, cancel generation |
| Attachments | Accept images, text, CSV, JSON, PDF, and `.xlsx` files |
| Recovery | Record undo state for supported range, formula, and chart changes |

## Quick start

Requirements:

- Node.js 18 or newer
- Microsoft Excel desktop
- An Anthropic API key

```powershell
git clone https://github.com/ntkrnlmp/excel-ai-assistant.git
cd excel-ai-assistant
npm ci
npm run validate
npm start
```

`npm start` creates or reuses the Office development certificate and sideloads `manifest.xml`. Open the add-in from Excel, enter the API key in Settings, and keep the development server running.

For browser-only frontend work without sideloading Excel:

```powershell
npm run dev
```

## Example workflow

Suppose the active sheet contains monthly values in `D2:D11` and the user asks:

```text
Put the total in D12.
```

The model can request the named capability:

```json
{
  "name": "set_formula",
  "input": {
    "address": "D12",
    "formula": "=SUM(D2:D11)"
  }
}
```

Before Office.js receives the request, the add-in presents the exact confirmation boundary:

```text
Allow Excel Assistant to set formula on D12?
```

Approval writes the formula and records the previous cell state for Undo. Declining returns a structured result without touching the workbook:

```json
{
  "success": false,
  "error": "User declined: set formula on D12"
}
```

## Capability boundary

The current policy exposes 17 named workbook capabilities. Six are read operations and execute without a mutation prompt. Eleven can change the workbook and require confirmation.

| Access | Capabilities | Confirmation |
|---|---|---|
| Read | `get_workbook_context`, `read_range`, `get_table_data`, `analyze_formulas`, `suggest_formula`, `list_charts` | No |
| Write | `write_range`, `set_formula`, `create_table`, `sort_range`, `filter_table`, `clear_filters`, `format_range`, `create_chart`, `add_worksheet`, `autofit_columns`, `fix_formula` | Yes |

Unknown tool names are rejected. Required strings, arrays, matrices, numbers, and booleans are checked before the corresponding Office.js function is called.

> [!IMPORTANT]
> Earlier versions passed model-generated JavaScript to `AsyncFunction`. That path has been removed. The current source contains no generic `eval`, `Function`, or `AsyncFunction` execution path.

## Architecture

```mermaid
flowchart LR
    A[React task pane] --> B[Anthropic provider]
    B --> C[Named tool request]
    C --> D{Capability allowlisted?}
    D -->|No| E[Structured rejection]
    D -->|Yes| F[Validate inputs]
    F --> G{Read or write?}
    G -->|Read| H[Office.js operation]
    G -->|Write| I{User confirms?}
    I -->|No| E
    I -->|Yes| J[Capture supported undo state]
    J --> H
    H --> K[Workbook result]
```

Webpack starts at `src/taskpane/index.tsx` and renders the React application in `src/components/App.tsx`. Zustand stores own chat, settings, mode, and undo state. The provider loop streams Anthropic responses and dispatches tool requests through `src/services/ai/tools.ts`.

The workbook boundary is split across three focused layers:

1. `capabilityPolicy.ts` owns the closed allowlist and read/write classification.
2. `tools.ts` validates inputs, requests confirmation, and dispatches approved operations.
3. `basicTools.ts` contains the Office.js implementations.

Messages, attachments, workbook content, and model responses are all treated as untrusted input.

## Verification

Run the same checks used by CI:

```powershell
npm run check
```

This runs TypeScript checking, ESLint, Vitest, and a production webpack build. Policy tests cover allowlisting, read/write classification, approved mutations, declined mutations, and unknown capabilities.

Manual Excel verification should include:

- Read a range and confirm that no mutation prompt appears.
- Decline a write and verify that the workbook remains unchanged.
- Approve a supported write and exercise Undo.
- Cancel a streaming response.
- Reload the task pane and verify that the API key was not persisted.

## Project structure

```text
src/taskpane/index.tsx                 Office and React entry point
src/components/App.tsx                Task-pane UI and streaming model loop
src/services/ai/provider.ts           Local browser provider boundary
src/services/ai/tools.ts              Tool schemas, validation, and dispatch
src/services/excel/capabilityPolicy.ts Capability allowlist and access policy
src/services/excel/basicTools.ts       Focused Office.js operations
src/services/excel/contextExtractor.ts Bounded workbook context
src/store/                             Chat, settings, mode, and undo state
```

## Deployment and data safety

> [!WARNING]
> The development build calls Anthropic directly from the task pane by using `dangerouslyAllowBrowser: true`. The API key stays in application memory for the current session, but workbook content and attachments selected for a conversation can be sent to the configured provider.

For a managed deployment, place the model call behind a server-side broker, keep provider credentials off the client, authenticate users, enforce quotas, and repeat the capability policy on the server.

Do not include API keys or private workbook data in issues. Revoke an exposed key first, then use a synthetic workbook for the reproduction.

## License

No license has been selected. The source is available for review, but normal copyright restrictions apply.
