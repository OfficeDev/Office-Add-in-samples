---
page_type: sample
urlFragment: excel-custom-functions-sync
products:
  - office-excel
  - office
languages:
  - typescript
extensions:
  contentType: samples
  technologies:
    - Add-ins
  createdDate: 03/19/2026 4:00:00 PM
description: "Shows how to create a synchronous custom function that reads a cell value during Excel formula evaluation."
---

# Create synchronous custom functions in Excel

<img src="./assets/thumbnail.png" width="800" alt="A workbook with a synchronous custom function reading cell values.">

This sample shows how to create a synchronous custom function that reads a cell value during Excel formula evaluation. You'll learn how to:

- Create synchronous custom functions in Excel.
- Use the shared runtime.
- Configure the same add-in with either an add-in only XML manifest or the unified manifest for Microsoft 365.

## How to run this sample

### Prerequisites

- Node.js (the latest LTS version). Visit the [Node.js site](https://nodejs.org/) to download and install the right version for your operating system. To verify if you've already installed these tools, run the commands `node -v` and `npm -v` in your terminal.
- Microsoft Office connected to a Microsoft 365 subscription. You might qualify for a Microsoft 365 E5 developer subscription through the [Microsoft 365 Developer Program](https://developer.microsoft.com/microsoft-365/dev-program), see [FAQ](https://learn.microsoft.com/office/developer-program/microsoft-365-developer-program-faq#who-qualifies-for-a-microsoft-365-e5-developer-subscription-) for details. Alternatively, you can [sign up for a 1-month free trial](https://www.microsoft.com/microsoft-365/try?rtc=1) or [purchase a Microsoft 365 plan](https://www.microsoft.com/microsoft-365/buy/compare-all-microsoft-365-products).

### Run the add-in

1. Open a Command Prompt, Terminal, or bash shell.
1. Run `npm install`.
1. When the installation is finished, choose a manifest:
   - Run `npm run start:xml` to use the add-in only XML manifest. This option supports the widest range of Office clients.
   - Run `npm run start:unified` to use the unified manifest for Microsoft 365 on a [supported client and platform](https://learn.microsoft.com/office/dev/add-ins/develop/unified-manifest-overview#client-and-platform-support).
1. A web server launches and Excel opens. This may take several minutes.
1. See [Use the sample add-in](#use-the-sample-add-in) for instructions about running the add-in.

> **Note:** Stop the add-in with the command that matches the manifest you started: `npm run stop:xml` or `npm run stop:unified`. Before switching manifests, stop the running add-in and close Excel. We recommend that you [clear the Office cache](https://learn.microsoft.com/office/dev/add-ins/testing/clear-cache).

## Use the sample add-in

1. If the **Sync CF Sample** control group doesn't automatically appear on the Excel **Home** tab ribbon, select the **Add-ins** button on the **Home tab**. Select the add-in on the flyout that opens.
1. Select the **Set up sample data** button in the task pane to populate the active worksheet with sample values.
1. Cells B2 and B3 use the `GETCELLVALUE` custom function to read values from A2 and A3.
1. Change the values in A2 or A3 to see the custom function update.
1. Select cell B2, select **Formulas** > **Evaluate Formula**, and step through the formula. The `@supportSync` metadata allows the custom function to return its result while Excel is evaluating the formula.

The add-in adds the following custom function to the workbook.

- `=SyncCFSample.GETCELLVALUE("A1")`: Reads the value of the specified cell and supports Excel processes that require a synchronous result.

## Explore sample files

These are the important files in the sample project.

```
| .eslintrc.json
| .gitignore
| .vscode/
|   | extensions.json
|   | launch.json               Launch and debug configurations
|   | settings.json
|   | tasks.json
| assets/                       Static assets, such as images
| babel.config.json
| manifest.xml                  Add-in only XML manifest
| manifest.json                 Unified manifest for Microsoft 365
| package.json
| README.md
| src/                          Add-ins source code
|   | taskpane/
|   |   | taskpane.html         Task pane entry HTML
|   |   | taskpane.js           Add API calls and logic here
|   | functions/
|   |   | functions.ts          Custom function TypeScript
| tsconfig.json
| webpack.config.js             Webpack config
```

## Details

### Create the synchronous custom function

The `getCellValue` function in [functions.ts](src/functions/functions.ts) is marked with `@supportSync` so that it can return a result during supported synchronous Excel processes, such as formula evaluation. It creates a new `Excel.RequestContext`, calls `setInvocation` with the invocation parameter, and reads a cell value. For more details, see the `getCellValue` function in [functions.ts](src/functions/functions.ts).

### Choose a manifest

Both manifests configure the same custom function namespace, shared runtime, metadata, script, and task pane. They use separate manifest IDs, and the unified manifest links to the XML add-in as an alternate version. Use **manifest.xml** for the broadest client compatibility. Use **manifest.json** to explore the unified manifest for Microsoft 365. The unified manifest requires a supported Office client and uses `Document.ReadWrite.User`, `SharedRuntime 1.1`, a long-lived runtime, and the same `SyncCFSample` namespace as the XML manifest.

Validate both manifests by running `npm run validate`.

### Set up and use the custom function

The [taskpane.js](src/taskpane/taskpane.js) file populates sample data in column A and inserts formulas using `GETCELLVALUE` in column B. When you change a value in column A, the custom function recalculates and column B updates.

## Troubleshooting

If you have problems running the sample, take the following steps.

- Close any open instances of Excel.
- Open a Command Prompt, Terminal, or bash shell in the project sample and run `npm run stop:xml` or `npm run stop:unified`, depending on the manifest you started.
- Try to run the sample again.

If you still have problems, see [troubleshoot development errors](https://learn.microsoft.com//office/dev/add-ins/testing/troubleshoot-development-errors) or [create a GitHub issue](https://aka.ms/officedevkitnewissue) and we'll help you.

For information on running the sample on Excel on the web, see [Sideload Office Add-ins to Office on the web](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).

For information on debugging on older versions of Office, see [Debug add-ins using developer tools in Microsoft Edge Legacy](https://learn.microsoft.com/office/dev/add-ins/testing/debug-add-ins-using-devtools-edge-legacy).

## Make code changes

Once you understand the sample, make it your own! All the information about Office Add-ins is found in our [official documentation](https://learn.microsoft.com/office/dev/add-ins/overview/office-add-ins).

## Engage with the team

Did you experience any problems with the sample? [Create an issue](https://github.com/OfficeDev/Office-Add-in-samples/issues/new/choose) and we'll help you out.

## Copyright

Copyright (c) 2026 Microsoft Corporation. All rights reserved.
This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information, see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/excel-custom-functions-sync" />
