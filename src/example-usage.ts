/**
 * Example Usage
 *
 * This shows how to use the Excel AI Agent in an add-in.
 */

import { ExcelAgent } from './services/ai';

// Initialize the agent with user's API key
const agent = new ExcelAgent({
  apiKey: 'user-api-key-here',
  model: 'sonnet', // or 'opus' for complex tasks, 'haiku' for simple ones

  // Optional callbacks for UI updates
  onToolCall: (tool, input) => {
    console.log(`🔧 Calling tool: ${tool}`);
    console.log('   Input:', JSON.stringify(input, null, 2));
  },
  onToolResult: (tool, result) => {
    console.log(`✅ Tool result: ${tool}`);
    if (result.success === false) {
      console.log('   Error:', result.error);
    }
  },
  onText: (text) => {
    // Stream text to UI
    process.stdout.write(text);
  }
});

// Example 1: Simple chat
async function simpleChat() {
  const response = await agent.chat('What data is in the current sheet?');
  console.log('Response:', response);
}

// Example 2: Streaming chat with progress
async function streamingChat() {
  const stream = agent.chatStream(
    'Create a pivot table from the Sales table showing total revenue by region and product category'
  );

  for await (const event of stream) {
    switch (event.type) {
      case 'text':
        process.stdout.write(event.data);
        break;
      case 'tool_call':
        console.log(`\n[Executing: ${event.data.name}]`);
        break;
      case 'tool_result':
        if (event.data.result?.success) {
          console.log(`[✓ ${event.data.name} completed]`);
        } else {
          console.log(`[✗ ${event.data.name} failed: ${event.data.result?.error}]`);
        }
        break;
      case 'done':
        console.log('\n[Done]');
        break;
    }
  }
}

// Example 3: Direct code execution (without the full agent)
import { executeCode } from './services/excel';

async function directCodeExecution() {
  const result = await executeCode({
    code: `
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const usedRange = sheet.getUsedRange();
      usedRange.load("address, rowCount, columnCount, values");
      await context.sync();

      // Analyze the data
      const data = usedRange.values;
      const headers = data[0];
      const numericColumns = headers.filter((_, i) =>
        data.slice(1).every(row => typeof row[i] === 'number')
      );

      return {
        range: usedRange.address,
        rows: usedRange.rowCount,
        columns: usedRange.columnCount,
        headers: headers,
        numericColumns: numericColumns
      };
    `,
    description: 'Analyze sheet data'
  });

  console.log('Execution result:', result);
}

// Example 4: Get workbook context
import { extractWorkbookContext, getQuickSummary } from './services/excel';

async function getContext() {
  const summary = await getQuickSummary();
  console.log('Quick summary:', summary);

  const fullContext = await extractWorkbookContext();
  console.log('Full context:', JSON.stringify(fullContext, null, 2));
}

// Example 5: Use convenience tools directly
import { basicTools } from './services/excel';

async function useBasicTools() {
  // Read data
  const data = await basicTools.readRange('A1:D10');
  console.log('Data:', data);

  // Write data
  await basicTools.writeRange('F1', [
    ['Summary', 'Value'],
    ['Total', '=SUM(D2:D10)'],
    ['Average', '=AVERAGE(D2:D10)']
  ]);

  // Create chart
  await basicTools.createChart('A1:B10', 'column', 'Sales Chart');

  // Format
  await basicTools.formatRange('A1:D1', {
    bold: true,
    fillColor: '#4472C4',
    fontColor: '#FFFFFF'
  });
}
