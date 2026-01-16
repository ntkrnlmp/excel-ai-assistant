const fs = require('fs');
const path = require('path');

// Read the Office.js type definitions
const typeDefs = fs.readFileSync(
  path.join(__dirname, '../node_modules/@types/office-js/index.d.ts'),
  'utf-8'
);

// Find the Excel namespace
const excelStart = typeDefs.indexOf('declare namespace Excel {');
const excelEnd = typeDefs.indexOf('declare namespace Excel.Interfaces {');
const excelNamespace = typeDefs.substring(excelStart, excelEnd);

console.log('Excel namespace length:', excelNamespace.length);

// Key classes we want to document (core Excel functionality)
const keyClasses = [
  'Application',
  'Workbook',
  'Worksheet',
  'WorksheetCollection',
  'Range',
  'RangeAreas',
  'Table',
  'TableCollection',
  'TableColumn',
  'TableColumnCollection',
  'TableRow',
  'TableRowCollection',
  'PivotTable',
  'PivotTableCollection',
  'Chart',
  'ChartCollection',
  'ChartSeries',
  'ChartSeriesCollection',
  'ChartAxis',
  'ChartTitle',
  'ChartLegend',
  'ChartDataLabels',
  'ConditionalFormat',
  'ConditionalFormatCollection',
  'DataValidation',
  'RangeFormat',
  'RangeFill',
  'RangeFont',
  'RangeBorder',
  'NamedItem',
  'NamedItemCollection',
  'Slicer',
  'SlicerCollection',
  'AutoFilter',
  'RangeSort',
  'Comment',
  'CommentCollection',
  'Shape',
  'ShapeCollection',
  'Filter',
  'PivotHierarchy',
  'PivotHierarchyCollection',
  'RowColumnPivotHierarchy',
  'RowColumnPivotHierarchyCollection',
  'DataPivotHierarchy',
  'DataPivotHierarchyCollection',
  'FilterPivotHierarchy',
  'PivotField',
  'PivotLayout',
];

// Extract class definitions
function extractClass(className) {
  // Find class start
  const classStart = excelNamespace.indexOf(`    class ${className} extends OfficeExtension.ClientObject {`);
  if (classStart === -1) {
    return null;
  }

  // Find next class (to know where this one ends)
  let classEnd = excelNamespace.indexOf('\n    class ', classStart + 1);
  if (classEnd === -1) {
    classEnd = excelNamespace.indexOf('\n    interface ', classStart + 1);
  }
  if (classEnd === -1) {
    classEnd = excelNamespace.length;
  }

  const classContent = excelNamespace.substring(classStart, classEnd);

  // Extract properties
  const properties = [];
  const lines = classContent.split('\n');

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Match property declarations (8 spaces indent)
    const propMatch = line.match(/^        (readonly\s+)?(\w+):\s*([^;]+);$/);
    if (propMatch) {
      const isReadonly = !!propMatch[1];
      const name = propMatch[2];
      const type = propMatch[3].trim();
      if (!name.startsWith('_') && name !== 'context') {
        properties.push({ name, type, readonly: isReadonly });
      }
    }
  }

  // Extract methods
  const methods = [];
  const methodRegex = /^        (\w+)\(([^)]*)\):\s*([^;{]+)/gm;
  let methodMatch;
  const seenMethods = new Set();

  while ((methodMatch = methodRegex.exec(classContent)) !== null) {
    const name = methodMatch[1];
    const params = methodMatch[2].trim();
    const returnType = methodMatch[3].trim();

    if (!name.startsWith('_') &&
        name !== 'set' &&
        name !== 'load' &&
        name !== 'toJSON' &&
        !seenMethods.has(name)) {
      methods.push({ name, params: params || 'none', returnType });
      seenMethods.add(name);
    }
  }

  return { className, properties, methods };
}

// Build the condensed API reference
const apiRef = {};
for (const className of keyClasses) {
  const extracted = extractClass(className);
  if (extracted) {
    apiRef[className] = extracted;
    console.log(`Extracted ${className}: ${extracted.properties.length} props, ${extracted.methods.length} methods`);
  } else {
    console.log(`Could not find class: ${className}`);
  }
}

// Extract key enums
const keyEnums = [
  'ChartType',
  'ConditionalFormatType',
  'ClearApplyTo',
  'DeleteShiftDirection',
  'InsertShiftDirection',
  'SortOrientation',
  'FilterOn',
  'DynamicFilterCriteria',
  'AggregationFunction',
  'PivotLayoutType',
  'BorderLineStyle',
  'BorderWeight',
  'HorizontalAlignment',
  'VerticalAlignment',
  'ChartLegendPosition',
  'NumberFormatCategory',
];

function extractEnum(enumName) {
  const enumStart = excelNamespace.indexOf(`    enum ${enumName} {`);
  if (enumStart === -1) return null;

  const enumEnd = excelNamespace.indexOf('\n    }', enumStart);
  const enumContent = excelNamespace.substring(enumStart, enumEnd);

  const valueRegex = /(\w+)\s*=\s*"([^"]+)"/g;
  const values = [];
  let valueMatch;
  while ((valueMatch = valueRegex.exec(enumContent)) !== null) {
    values.push(valueMatch[2]);
  }

  return { enumName, values };
}

const enumsRef = {};
for (const enumName of keyEnums) {
  const extracted = extractEnum(enumName);
  if (extracted && extracted.values.length > 0) {
    enumsRef[enumName] = extracted;
    console.log(`Extracted enum ${enumName}: ${extracted.values.length} values`);
  }
}

// Generate condensed reference document
let output = `# Office.js Excel API - Condensed Reference

This is a condensed reference of the Excel JavaScript API for AI code generation.
All operations must be wrapped in \`Excel.run(async (context) => { ... })\`.

## Essential Pattern

\`\`\`javascript
await Excel.run(async (context) => {
    // 1. Get references to Excel objects
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange("A1:D100");

    // 2. Queue read operations with load()
    range.load("values, formulas, address, rowCount, columnCount");

    // 3. Execute the queued operations
    await context.sync();

    // 4. Now you can read the loaded properties
    console.log(range.values);  // 2D array of values
    console.log(range.address); // "Sheet1!A1:D100"

    // 5. Queue write operations
    range.values = [["New", "Data"], [1, 2]];
    range.format.fill.color = "#FFFF00";

    // 6. Execute write operations
    await context.sync();
});
\`\`\`

## Important Notes

1. **Always load before reading**: Properties like \`values\`, \`formulas\`, \`address\` must be loaded with \`range.load("property")\` before \`context.sync()\` to be readable.
2. **Batch operations**: Queue multiple operations before calling \`context.sync()\` for better performance.
3. **2D arrays**: Range values/formulas are always 2D arrays, even for single cells: \`[[value]]\`
4. **Error handling**: Wrap in try/catch and check for \`context.sync()\` failures.

---

## Core Classes

`;

// Generate class documentation
for (const [name, data] of Object.entries(apiRef)) {
  output += `### ${name}\n\n`;

  if (data.properties.length > 0) {
    output += `**Properties:**\n`;
    const propsToShow = data.properties.slice(0, 25);
    for (const prop of propsToShow) {
      const ro = prop.readonly ? ' *(readonly)*' : '';
      // Simplify type for readability
      let type = prop.type
        .replace(/Excel\./g, '')
        .replace(/OfficeExtension\./g, '');
      if (type.length > 60) type = type.substring(0, 57) + '...';
      output += \`- \\\`\${prop.name}\\\`: \${type}\${ro}\\n\`;
    }
    if (data.properties.length > 25) {
      output += \`- *... and \${data.properties.length - 25} more properties*\\n\`;
    }
    output += '\\n';
  }

  if (data.methods.length > 0) {
    output += \`**Methods:**\\n\`;
    const methodsToShow = data.methods.slice(0, 30);
    for (const method of methodsToShow) {
      let params = method.params;
      if (params.length > 50) params = params.substring(0, 47) + '...';
      let ret = method.returnType.replace(/Excel\./g, '').replace(/OfficeExtension\./g, '');
      if (ret.length > 40) ret = ret.substring(0, 37) + '...';
      output += \`- \\\`\${method.name}(\${params})\\\` → \${ret}\\n\`;
    }
    if (data.methods.length > 30) {
      output += \`- *... and \${data.methods.length - 30} more methods*\\n\`;
    }
    output += '\\n';
  }
}

output += \`## Key Enums\\n\\n\`;
for (const [name, data] of Object.entries(enumsRef)) {
  output += \`### \${name}\\n\`;
  output += \`Values: \\\`\${data.values.join('\`, \`')}\\\`\\n\\n\`;
}

output += \`
## Common Code Patterns

### Reading Data from a Range
\\\`\\\`\\\`javascript
const range = sheet.getRange("A1:D100");
range.load("values, formulas, numberFormat, address, rowCount, columnCount");
await context.sync();

const data = range.values;      // 2D array: [[row1], [row2], ...]
const formulas = range.formulas; // 2D array of formulas
\\\`\\\`\\\`

### Writing Data to a Range
\\\`\\\`\\\`javascript
const range = sheet.getRange("A1");
range.values = [
    ["Name", "Quantity", "Price"],
    ["Widget", 10, 25.99],
    ["Gadget", 5, 49.99]
];
await context.sync();
\\\`\\\`\\\`

### Setting Formulas
\\\`\\\`\\\`javascript
// Regular formula
sheet.getRange("D2").formulas = [["=B2*C2"]];

// Dynamic array formula (spills automatically)
sheet.getRange("F1").formulas = [["=UNIQUE(A1:A100)"]];
sheet.getRange("G1").formulas = [["=FILTER(A1:D100, B1:B100>100)"]];
sheet.getRange("H1").formulas = [["=SORT(A1:D100, 2, -1)"]]; // Sort by col 2 desc
\\\`\\\`\\\`

### Working with Tables
\\\`\\\`\\\`javascript
// Create a table
const table = sheet.tables.add("A1:D10", true); // true = has headers
table.name = "SalesData";

// Add rows
table.rows.add(null, [["NewItem", 15, 39.99, "=B2*C2"]]);

// Get table data
const bodyRange = table.getDataBodyRange();
bodyRange.load("values");
await context.sync();

// Filter
table.columns.getItem("Category").filter.apply({
    filterOn: Excel.FilterOn.values,
    values: ["Electronics", "Clothing"]
});

// Sort
table.sort.apply([
    { key: 0, ascending: true },
    { key: 2, ascending: false }
]);

// Clear filters
table.clearFilters();
\\\`\\\`\\\`

### Creating PivotTables
\\\`\\\`\\\`javascript
// Create pivot table from range
const pivotTable = sheet.pivotTables.add(
    "SalesPivot",      // name
    "A1:E1000",        // source data range
    "G1"               // destination cell
);

// Add row hierarchy (grouping)
pivotTable.rowHierarchies.add(
    pivotTable.hierarchies.getItem("Region")
);
pivotTable.rowHierarchies.add(
    pivotTable.hierarchies.getItem("Category")
);

// Add column hierarchy
pivotTable.columnHierarchies.add(
    pivotTable.hierarchies.getItem("Year")
);

// Add data (values) - automatically sums
const dataHierarchy = pivotTable.dataHierarchies.add(
    pivotTable.hierarchies.getItem("Sales")
);
dataHierarchy.summarizeBy = Excel.AggregationFunction.sum;

// Change to average
dataHierarchy.summarizeBy = Excel.AggregationFunction.average;

await context.sync();
\\\`\\\`\\\`

### Creating Charts
\\\`\\\`\\\`javascript
const chart = sheet.charts.add(
    Excel.ChartType.columnClustered,
    sheet.getRange("A1:B10"),
    Excel.ChartSeriesBy.auto
);

chart.title.text = "Sales by Region";
chart.legend.position = Excel.ChartLegendPosition.right;
chart.legend.visible = true;

// Position the chart
chart.top = 100;
chart.left = 300;
chart.width = 400;
chart.height = 300;

await context.sync();
\\\`\\\`\\\`

### Conditional Formatting
\\\`\\\`\\\`javascript
const range = sheet.getRange("B2:B100");

// Color scale (gradient)
const colorScale = range.conditionalFormats.add(
    Excel.ConditionalFormatType.colorScale
);
colorScale.colorScale.criteria = {
    minimum: { type: "LowestValue", color: "#FF0000" },
    midpoint: { type: "Percent", value: 50, color: "#FFFF00" },
    maximum: { type: "HighestValue", color: "#00FF00" }
};

// Data bars
const dataBar = range.conditionalFormats.add(
    Excel.ConditionalFormatType.dataBar
);
dataBar.dataBar.barDirection = Excel.ConditionalDataBarDirection.leftToRight;

// Cell value rule
const cellValue = range.conditionalFormats.add(
    Excel.ConditionalFormatType.cellValue
);
cellValue.cellValue.rule = {
    formula1: "=0",
    operator: "LessThan"
};
cellValue.cellValue.format.font.color = "#FF0000";

await context.sync();
\\\`\\\`\\\`

### Formatting Cells
\\\`\\\`\\\`javascript
const range = sheet.getRange("A1:D1");

// Fill color
range.format.fill.color = "#4472C4";

// Font
range.format.font.bold = true;
range.format.font.color = "white";
range.format.font.size = 14;
range.format.font.name = "Calibri";

// Alignment
range.format.horizontalAlignment = "Center";
range.format.verticalAlignment = "Center";

// Borders
range.format.borders.getItem("EdgeBottom").style = "Continuous";
range.format.borders.getItem("EdgeBottom").weight = "Medium";

// Number format
sheet.getRange("C2:C100").numberFormat = [["$#,##0.00"]];
sheet.getRange("D2:D100").numberFormat = [["0.00%"]];

// Auto-fit column width
range.format.autofitColumns();

await context.sync();
\\\`\\\`\\\`

### Working with Worksheets
\\\`\\\`\\\`javascript
// Get all worksheets
const sheets = context.workbook.worksheets;
sheets.load("items/name");
await context.sync();

for (const sheet of sheets.items) {
    console.log(sheet.name);
}

// Add new worksheet
const newSheet = sheets.add("NewSheet");
newSheet.activate();

// Get active worksheet
const activeSheet = sheets.getActiveWorksheet();

// Delete worksheet
sheets.getItem("OldSheet").delete();

await context.sync();
\\\`\\\`\\\`

### Named Ranges
\\\`\\\`\\\`javascript
// Create named range
context.workbook.names.add("SalesData", sheet.getRange("A1:D100"));

// Use named range
const namedRange = context.workbook.names.getItem("SalesData").getRange();
namedRange.load("values");
await context.sync();
\\\`\\\`\\\`

### Data Validation (Dropdowns)
\\\`\\\`\\\`javascript
const range = sheet.getRange("E2:E100");

// Create dropdown list
range.dataValidation.rule = {
    list: {
        inCellDropDown: true,
        source: "Active,Pending,Completed,Cancelled"
    }
};

// Add error message
range.dataValidation.errorAlert = {
    showAlert: true,
    style: "Stop",
    title: "Invalid Status",
    message: "Please select from the dropdown list."
};

await context.sync();
\\\`\\\`\\\`

### Find and Replace
\\\`\\\`\\\`javascript
// Find cells containing text
const foundRange = sheet.getRange("A1:Z1000").find("search term", {
    completeMatch: false,
    matchCase: false,
    searchDirection: Excel.SearchDirection.forward
});
foundRange.load("address");
await context.sync();
console.log("Found at:", foundRange.address);
\\\`\\\`\\\`

### Copy and Paste
\\\`\\\`\\\`javascript
const sourceRange = sheet.getRange("A1:D10");
const destRange = sheet.getRange("F1");

// Copy values and formatting
destRange.copyFrom(sourceRange, Excel.RangeCopyType.all);

// Copy only values (no formulas)
destRange.copyFrom(sourceRange, Excel.RangeCopyType.values);

// Copy only formulas
destRange.copyFrom(sourceRange, Excel.RangeCopyType.formulas);

await context.sync();
\\\`\\\`\\\`

### Insert/Delete Rows and Columns
\\\`\\\`\\\`javascript
// Insert rows (shifts existing data down)
sheet.getRange("5:5").insert(Excel.InsertShiftDirection.down);

// Insert multiple rows
sheet.getRange("5:10").insert(Excel.InsertShiftDirection.down);

// Delete rows
sheet.getRange("5:5").delete(Excel.DeleteShiftDirection.up);

// Insert column
sheet.getRange("C:C").insert(Excel.InsertShiftDirection.right);

await context.sync();
\\\`\\\`\\\`

### Getting Used Range
\\\`\\\`\\\`javascript
const usedRange = sheet.getUsedRange();
usedRange.load("address, rowCount, columnCount, values");
await context.sync();

console.log("Data range:", usedRange.address);
console.log("Rows:", usedRange.rowCount);
console.log("Columns:", usedRange.columnCount);
\\\`\\\`\\\`

### Error Handling
\\\`\\\`\\\`javascript
try {
    await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem("NonExistent");
        await context.sync();
    });
} catch (error) {
    if (error.code === "ItemNotFound") {
        console.log("Worksheet not found");
    } else {
        console.log("Error:", error.message);
    }
}
\\\`\\\`\\\`
\`;

// Write output
fs.writeFileSync(
  path.join(__dirname, '../EXCEL_API_REFERENCE.md'),
  output,
  'utf-8'
);

console.log('\\nAPI reference generated: EXCEL_API_REFERENCE.md');
console.log(\`Classes documented: \${Object.keys(apiRef).length}\`);
console.log(\`Enums documented: \${Object.keys(enumsRef).length}\`);
