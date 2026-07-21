# Excel AI Assistant

Excel AI Assistant is an Office add-in that puts a conversational interface next to a workbook. It can inspect sheets, answer questions about selected data, and perform a small set of workbook operations through Office.js.

The interesting part is not the chat panel. It is the boundary between model output and a live workbook. Earlier versions passed generated JavaScript to `AsyncFunction`. A regex rejected a handful of strings, but that did not make arbitrary code execution safe. The current implementation removes that path entirely. The model can only request named capabilities, and the user confirms every workbook mutation.

## What it does

- Reads workbook structure, ranges, tables, formulas, and charts
- Writes ranges and formulas through typed Office.js functions
- Creates tables, charts, and worksheets
- Formats, sorts, and filters existing data
- Keeps local conversation history and supports branching conversations
- Handles images, text files, PDFs, and `.xlsx` workbooks as chat attachments
- Records undo information for supported range and chart changes

## Setup

You need Node.js 18 or newer, Microsoft Excel, and an Anthropic API key.

```powershell
git clone https://github.com/ntkrnlmp/excel-ai-assistant.git
cd excel-ai-assistant
npm ci
npm run validate
npm start
```

`npm start` creates or uses the Office development certificate and sideloads `manifest.xml`. Open the add-in in Excel, enter the API key in Settings, and keep the development server running.

For frontend work without sideloading Excel:

```powershell
npm run dev
```

## Implementation

Webpack starts at `src/taskpane/index.tsx` and renders one React application from `src/components/App.tsx`. Zustand stores own chat, settings, mode, and undo state. The model loop streams Anthropic responses and dispatches tool calls through `src/services/ai/tools.ts`.

The workbook boundary has three layers:

1. `capabilityPolicy.ts` is the allowlist and classifies tools as reads or writes.
2. `tools.ts` validates tool inputs and asks for confirmation before writes.
3. `basicTools.ts` contains the Office.js implementation for each operation.

There is no generic JavaScript tool and no `eval`, `Function`, or `AsyncFunction` execution path.

The runtime path is deliberately short:

```text
React UI -> provider client -> model tool call -> capability policy
    -> read operation, or confirmed write operation -> Office.js -> workbook
```

The add-in treats messages, attachments, workbook content, and model responses as untrusted input. Tool names must be on the closed capability list. The dispatcher validates arguments before Office.js sees them. Unknown tools and declined writes return structured errors without touching the workbook.

## Experiments and verification

The security policy is tested as pure logic. Tests cover allowlisting, read and write classification, approval, and rejection. The repository also checks TypeScript, ESLint, tests, and a production webpack build in CI.

```powershell
npm run check
```

Manual Excel testing should cover:

- Reading a range without a confirmation dialog
- Declining a requested write and confirming that the workbook stays unchanged
- Approving a write and using Undo when the operation supports it
- Cancelling a streaming response
- Reloading the task pane and confirming that the API key was not persisted

The default development build calls Anthropic directly and keeps the API key in browser
memory for the current session. Managed deployments should use a server-side broker,
keep provider credentials off the client, authenticate users, enforce quotas, and repeat
the capability policy on the server. The provider boundary in
`src/services/ai/provider.ts` keeps that migration separate from workbook operations.

Do not include API keys or private workbook data in issues. Revoke an exposed credential
first, then report the problem with a synthetic workbook and minimal reproduction steps.

## Project structure

```text
src/taskpane/index.tsx                 Office and React entry point
src/components/App.tsx                Chat UI and streaming conversation loop
src/services/ai/provider.ts           Local BYOK provider boundary
src/services/ai/tools.ts              Tool schemas, validation, and dispatch
src/services/excel/capabilityPolicy.ts Capability allowlist and access policy
src/services/excel/basicTools.ts       Focused Office.js operations
src/services/excel/contextExtractor.ts Bounded workbook context
src/store/                             Chat, settings, mode, and undo state
```

## License

No license has been selected yet. Until one is added, the source is available for review but normal copyright restrictions apply.
