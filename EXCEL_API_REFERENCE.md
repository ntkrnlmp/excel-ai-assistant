# Office.js Excel API - Condensed Reference

This is a condensed reference of the Excel JavaScript API for use by AI assistants.
All operations must be wrapped in `Excel.run(async (context) => { ... })`.

## Key Pattern

```javascript
await Excel.run(async (context) => {
    // Get workbook and worksheets
    const sheet = context.workbook.worksheets.getActiveWorksheet();

    // Get ranges and manipulate data
    const range = sheet.getRange("A1:B10");
    range.values = [["Header1", "Header2"], ...];

    // Load properties before reading
    range.load("values, address");
    await context.sync();

    console.log(range.values);
});
```

## Core Classes

## Key Enums


## Common Patterns

### Read Data
```javascript
const range = sheet.getRange("A1:D100");
range.load("values, formulas, numberFormat");
await context.sync();
const data = range.values; // 2D array
```

### Write Data
```javascript
const range = sheet.getRange("A1");
range.values = [["Name", "Value"], ["Item1", 100], ["Item2", 200]];
await context.sync();
```

### Create Table
```javascript
const table = sheet.tables.add("A1:C10", true); // true = has headers
table.name = "SalesData";
table.getHeaderRowRange().values = [["Product", "Qty", "Price"]];
await context.sync();
```

### Create PivotTable
```javascript
const pivotTable = sheet.pivotTables.add("MyPivot", "A1:D100", "F1");
pivotTable.rowHierarchies.add(pivotTable.hierarchies.getItem("Category"));
pivotTable.dataHierarchies.add(pivotTable.hierarchies.getItem("Sales"));
await context.sync();
```

### Create Chart
```javascript
const chart = sheet.charts.add(Excel.ChartType.columnClustered, range);
chart.title.text = "Sales by Region";
chart.legend.position = Excel.ChartLegendPosition.right;
await context.sync();
```

### Conditional Formatting
```javascript
const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.colorScale);
cf.colorScale.criteria = {
    minimum: { type: "LowestValue", color: "red" },
    maximum: { type: "HighestValue", color: "green" }
};
await context.sync();
```

### Filter Table
```javascript
table.columns.getItem("Status").filter.apply({
    filterOn: Excel.FilterOn.values,
    values: ["Active", "Pending"]
});
await context.sync();
```

### Sort Range
```javascript
range.sort.apply([
    { key: 0, ascending: true },  // Sort by first column
    { key: 2, ascending: false }  // Then by third column descending
]);
await context.sync();
```
