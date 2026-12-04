---
title: Import and visualize sales data in Excel
page_type: sample
urlFragment: excel-track-sales
products:
  - office-excel
  - office
  - m365
languages:
  - typescript
extensions:
  contentType: samples
  technologies:
    - Add-ins
  createdDate: "11/25/2026 10:00:00 AM"
description: "Use the Excel JavaScript API and a Fluent UI task pane to import demo sales and customize tables and charts."
---

# Import and visualize sales data in Excel

Build an Excel add-in that imports and visualizes sales trends using the Excel JavaScript API and a React task pane with Fluent UI React v9 controls. The sample demonstrates how to:

- Navigate **Sales**, **Table**, and **Chart** tabs with Fluent UI `TabList` and `Tab`.
- Import bundled demo sales filtered by product and an inclusive date range.
- Change Excel table styles and worksheet column visibility.
- Create and update native Excel line, clustered column, and area charts.
- Preserve selections across tabs and display workbook progress and errors.

The sample uses bundled demo data, not a live sales service.

## Applies to

- Excel on Windows
- Excel on Mac
- Excel on the web

The complete workflow requires **ExcelApi 1.13**, including support for resizing an existing table, and uses the unified manifest for Microsoft 365. Manifest support requires Excel on Windows version 2501 or later, or Excel on Mac version 16.103 or later. The client must meet both the API and manifest requirements. For more information, see:

- [Excel API requirement sets](https://learn.microsoft.com/javascript/api/requirement-sets/excel/excel-api-requirement-sets)
- [Unified manifest platform support](https://learn.microsoft.com/office/dev/add-ins/develop/unified-manifest-overview#client-and-platform-support)

## Prerequisites

- A current LTS version of [Node.js](https://nodejs.org/) and [npm](https://www.npmjs.com/get-npm).
- A supported Excel installation connected to a Microsoft 365 account. Get a [free developer sandbox](https://developer.microsoft.com/microsoft-365/dev-program#Subscription) that provides a renewable 90-day Microsoft 365 E5 developer subscription.

## Run the sample

### Install and sideload the add-in

1. Clone or download this repository, then open a terminal in **Samples/excel-track-sales**.
1. Install dependencies.

   ```console
   npm install
   ```

1. Start the HTTPS development server and sideload the add-in.

   ```console
   npm start
   ```

   Trust the development certificate if prompted.

   > [!NOTE]
   > Running `npm start` also sideloads the add-in to Excel on the web.

### Import and customize sales

1. In Excel, select **Home** > **Track sales** to open the task pane.
1. On the **Sales** tab, select a product and start and end dates within November 1-12, 2026. Select **Get sales data**. The date range includes both endpoints and can cover a single day.

   The add-in creates or updates the **Sales Tracker** worksheet, **SalesTrackerData** table, and **SalesTrackerChart** chart.

1. On the **Table** tab, select the columns to show and a table color, then select **Apply table settings**. Hiding a column hides the entire worksheet column, not just the table cells.
1. On the **Chart** tab, select a data source, chart type, and chart theme, then select **Apply chart settings**.

   Selections persist when switching tabs. Settings are disabled until a sales table exists and while a workbook operation is running. Use the arrow keys to focus a tab, then press Enter or Space to select it.

> [!NOTE]
> Each import resets the table color and column visibility but retains chart selections. Subsequent imports update the same named table and chart rather than creating duplicates.

### Stop and remove the add-in

Run the following command to stop the development server and remove the sideloaded add-in.

```console
npm stop
```

## Key parts of the sample

The sample follows a sales-analysis workflow: import the selected records, format the table, and visualize a metric in a chart. The following sections explain how Office.js supports each step.

### Import data into an Excel table

After the user selects a product and date range, the sample prepares the matching sales records for Excel. It first converts the source dates to numeric Excel dates with [`Workbook.functions.date`](https://learn.microsoft.com/javascript/api/excel/excel.functions#excel-excel-functions-date-member(1)), respecting the workbook's date system. It then writes the records with [`Range.values`](https://learn.microsoft.com/javascript/api/excel/excel.range#excel-excel-range-values-member) and organizes them into a table with [`TableCollection.add`](https://learn.microsoft.com/javascript/api/excel/excel.tablecollection).

Subsequent imports update the same table. [`Table.resize`](https://learn.microsoft.com/javascript/api/excel/excel.table#excel-excel-table-resize-member(1)) adjusts its size to the new selection, and [`Table.getDataBodyRange`](https://learn.microsoft.com/javascript/api/excel/excel.table#excel-excel-table-getdatabodyrange-member(1)) provides the range for writing the replacement records.

To learn more about table creation, resizing, and formatting, see [Create, read, and manage Excel tables with JavaScript](https://learn.microsoft.com/office/dev/add-ins/excel/excel-add-ins-tables).

### Format tables and control column visibility

Once the records are in the table, formatting makes them easier to read. The sample combines a built-in style through [`Table.style`](https://learn.microsoft.com/javascript/api/excel/excel.table#excel-excel-table-style-member) with [`Range.numberFormat`](https://learn.microsoft.com/javascript/api/excel/excel.range) for dates, unit counts, and currency amounts. [`RangeFormat.autofitColumns`](https://learn.microsoft.com/javascript/api/excel/excel.rangeformat) then sizes the columns to fit their contents.

Users can also hide columns to focus on the information they need. The sample obtains each column's range with [`TableColumn.getRange`](https://learn.microsoft.com/javascript/api/excel/excel.tablecolumn) and sets [`Range.columnHidden`](https://learn.microsoft.com/javascript/api/excel/excel.range#excel-excel-range-columnhidden-member). This hides the corresponding worksheet column, not just its cells within the table.

### Create and customize a chart

The chart turns the imported records into a view of the selected metric over time. The sample creates it with [`ChartCollection.add`](https://learn.microsoft.com/javascript/api/excel/excel.chartcollection), then uses [`ChartSeries.setXAxisValues`](https://learn.microsoft.com/javascript/api/excel/excel.chartseries#excel-excel-chartseries-setxaxisvalues-member(1)) and [`ChartSeries.setValues`](https://learn.microsoft.com/javascript/api/excel/excel.chartseries#excel-excel-chartseries-setvalues-member(1)) to connect the series to the table's dates and metric values.

Users can change the presentation without replacing the chart: [`Chart.chartType`](https://learn.microsoft.com/javascript/api/excel/excel.chart#excel-excel-chart-charttype-member) switches between line, clustered column, and area visualizations, while [chart formatting](https://learn.microsoft.com/javascript/api/excel/excel.chartformat) and [series formatting and marker properties](https://learn.microsoft.com/javascript/api/excel/excel.chartseries) apply the color themes. Setting [`Chart.plotVisibleOnly = false`](https://learn.microsoft.com/javascript/api/excel/excel.chart#excel-excel-chart-plotvisibleonly-member) also keeps the metric plotted when its worksheet column is hidden.

To explore chart series and formatting patterns, see [Create and customize Excel charts with JavaScript](https://learn.microsoft.com/office/dev/add-ins/excel/excel-add-ins-charts).

### Work with the workbook asynchronously

All of these steps use the same asynchronous workbook model. Within [`Excel.run`](https://learn.microsoft.com/javascript/api/excel), the sample queues reads with object [`load`](https://learn.microsoft.com/javascript/api/office/officeextension.clientobject) calls and submits queued reads and updates through [`context.sync`](https://learn.microsoft.com/javascript/api/office/officeextension.clientrequestcontext).

To support repeated imports, it checks the [worksheet](https://learn.microsoft.com/javascript/api/excel/excel.worksheetcollection), [table](https://learn.microsoft.com/javascript/api/excel/excel.tablecollection), and [chart](https://learn.microsoft.com/javascript/api/excel/excel.chartcollection) collections with `getItemOrNullObject` before creating sample objects. After populating the table, [`Worksheet.activate`](https://learn.microsoft.com/javascript/api/excel/excel.worksheet) and [`Range.select`](https://learn.microsoft.com/javascript/api/excel/excel.range) bring the results into view.

For the workbook operations, see [sales-workbook.ts](src/sales-workbook.ts). The entry point in [taskpane.tsx](src/taskpane.tsx) waits for [`Office.onReady`](https://learn.microsoft.com/javascript/api/office) and checks the required API support with [`Office.context.requirements.isSetSupported`](https://learn.microsoft.com/javascript/api/office/office.requirementsets) before enabling the workflow.

To understand batching, loading properties, and synchronization, see [Using the application-specific API model](https://learn.microsoft.com/office/dev/add-ins/develop/application-specific-api-model).

### Fluent UI task pane

The task pane in [App.tsx](src/App.tsx) uses Fluent UI controls to organize the Sales, Table, and Chart workflow. React preserves selections across tabs, disables controls during workbook operations, and displays progress and errors. Fluent UI styles the task pane, not the workbook's native table and chart.

For implementation guidance, see [Fluent UI tabs](https://react.fluentui.dev/?path=/docs/components-tablist--docs), [theming with FluentProvider](https://react.fluentui.dev/?path=/docs/components-fluentprovider--docs), and [message bars](https://react.fluentui.dev/?path=/docs/components-messagebar--docs).

## For VSTO developers

Office Add-ins extend Excel on Windows, Mac, and the web, whereas VSTO add-ins run only on Windows. Familiar operations, such as styling tables, hiding columns, and changing chart types, use the Excel JavaScript object model. Unlike direct calls in VSTO, workbook operations are queued and submitted asynchronously.

The [Key parts of the sample](#key-parts-of-the-sample) section explains these operations and introduces the task pane UI. For broader guidance, see the [VSTO add-in developer's guide to Office Web Add-ins](https://learn.microsoft.com/office/dev/add-ins/overview/learning-path-transition).

For a corresponding C# implementation, explore the archived [Tables and Charts VSTO sample](https://github.com/microsoftarchive/msdn-code-gallery-community-s-z/tree/master/VSTO%20-%20Generate%20tables%20and%20charts%20by%20using%20an%20Excel%20add-in). Use it as an object-model comparison rather than current setup guidance.

## Solution

| Solution | Author(s) |
| --- | --- |
| Import and visualize sales data in Excel | Microsoft |

## Version history

| Version | Date | Comments |
| --- | --- | --- |
| 1.0 | November 25, 2026 | Initial release. |
| 1.1 | December 3, 2026 | Implemented the task pane with React and Fluent UI. |

## Additional resources

- [Use React to build an Excel task pane add-in](https://learn.microsoft.com/office/dev/add-ins/quickstarts/excel-quickstart-react)
- [Fluent UI React v9](https://react.fluentui.dev/)
- [Excel JavaScript API reference](https://learn.microsoft.com/javascript/api/excel)

## Questions and feedback

- Did you experience any problems with the sample? [Create an issue](https://github.com/OfficeDev/Office-Add-in-samples/issues/new/choose) and we'll help you out.
- For general questions about developing Office Add-ins, go to [Microsoft Q&A](https://learn.microsoft.com/answers/topics/office-js-dev.html) using the office-js-dev tag.

## Copyright

Copyright (c) 2026 Microsoft Corporation. All rights reserved.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information, see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/excel-track-sales" />
