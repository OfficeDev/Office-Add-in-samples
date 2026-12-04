---
title: Insert Excel chart images from OneDrive into PowerPoint
page_type: sample
urlFragment: powerpoint-insert-chart
products:
  - m365
  - office-powerpoint
  - ms-graph
languages:
  - typescript
extensions:
  contentType: samples
  technologies:
    - Add-ins
    - Microsoft Graph
  createdDate: "12/02/2026 10:00:00 AM"
description: "Find Excel workbooks in OneDrive for Business, preview their charts through Microsoft Graph, and insert a chart image into a PowerPoint slide."
---

# Insert Excel chart images from OneDrive into PowerPoint

Connect a PowerPoint task pane to OneDrive for Business with MSAL.js nested app authentication (NAA). Find an Excel workbook, choose a chart from any worksheet, preview it, and insert its image into the selected slide.

- Use Microsoft Graph to discover workbooks and retrieve worksheet charts.
- Load an image only when the user selects a chart.
- Insert the image with Office.js and report the insertion result.

The inserted chart is a static image, not an editable chart. It isn't linked to the source workbook and doesn't refresh when that workbook changes. The add-in reads workbook data but doesn't change the source workbook.

## Applies to

- PowerPoint on Windows version 2501 (build 18407.20002) or later connected to a Microsoft 365 subscription.
- PowerPoint on Mac version 16.103 (build 25101427) or later connected to a Microsoft 365 subscription.
- PowerPoint on the web, with the presentation opened from OneDrive for Business or SharePoint Online.

## Prerequisites

- The current Node.js LTS release and npm.
- A Microsoft 365 work or school account with a provisioned OneDrive for Business.
- Permission to create a Microsoft Entra app registration and consent to delegated Microsoft Graph `Files.ReadWrite`, or administrator assistance if your tenant restricts these actions.
- An `.xlsx` workbook containing at least one chart in your own OneDrive. Use the supplied [demo workbook](assets/chart-demo.xlsx) to get started.

> [!NOTE]
> The [chart-image endpoint](https://learn.microsoft.com/graph/api/chart-image) requires delegated `Files.ReadWrite` even though this sample only reads charts. Personal Microsoft accounts and application-only access aren't supported by that endpoint. The sample doesn't request `Files.Read.All` or `User.Read`.

## Configure the sample

Clone or download this repository. Then, follow the steps below to set up the sample.

### Register the application

1. Open [Microsoft Entra app registrations](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade).
1. Select **New registration** and enter a descriptive name.
1. From the **Supported account types** dropdown list, select **Multiple Entra ID tenants**, then select **Allow all tenants**. This supports work or school accounts across organizations.
1. Register the application and copy its **Application (client) ID**.
1. Under **Authentication**, add a **Single-page application** (SPA) platform with the redirect URI `brk-multihub://localhost:3000`. This registers the trusted NAA broker origin.
1. Add `https://localhost:3000/auth.html` as an additional SPA redirect URI. This page hosts the MSAL response bridge for browser authentication, including the Office-dialog fallback.
1. Under **API permissions**, add **Microsoft Graph > Delegated permissions > Files.ReadWrite**. Remove the default `User.Read` permission if it was added. Grant consent according to your tenant's policy.
1. Open the sample's [src/config.ts](src/config.ts) and replace "YOUR_APPLICATION_CLIENT_ID" with your application ID. This is a public application identifier, not a secret. Don't create a client secret.

For more information on how to configure NAA for your Office Add-in, see [Enable SSO with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in).

### Host the authentication pages

The sample's development server hosts the authentication pages and bundles on the same origin as the task pane and sends `Cache-Control: no-store`. If you deploy the sample, keep these pages and bundles on the application's own origin, prevent caching of authentication responses, and don't add `Cross-Origin-Opener-Policy` headers to the response bridge. Preserve the popup relay's restrictive Content Security Policy.

### Prepare the workbook

1. Upload [assets/chart-demo.xlsx](assets/chart-demo.xlsx) to your own OneDrive for Business.
1. Open it in Excel on the web to confirm that the **Revenue** worksheet contains a **Quarterly revenue** column chart, then close it.
1. Allow time for OneDrive search to index the file. The sample searches your drive for `.xlsx` files, including files in subfolders. It excludes folders, other file formats, and remote shortcuts.

> [!NOTE]
> You can use your own supported `.xlsx` workbook instead. Password-protected or otherwise restricted workbooks may be unavailable to the Excel REST APIs.

## Run the sample

1. Open a terminal in this sample's directory and install dependencies.

   ```console
   npm install
   ```

   The sample's `.npmrc` selects the public npm registry at `https://registry.npmjs.org/` instead of a machine-level Microsoft feed.

1. Start the HTTPS development server and sideload the add-in.

   ```console
   npm start
   ```

   > [!NOTE]
   > Sideloading makes the add-in available to PowerPoint on the web for that account.

1. Create or open a PowerPoint presentation with at least one slide, in editing view.
1. On the **Insert** tab, in **OneDrive charts**, select **Pick a chart**.
1. Select **Find workbooks**. Complete sign-in or consent if requested.

   **Note**: If authentication is canceled, consent is denied, or Graph or PowerPoint returns an error, the task pane displays the error. Retry the action after resolving it. If no files appear, confirm that you uploaded the workbook to the signed-in account's own OneDrive and allow time for search indexing.
1. From the **Workbook** dropdown, select **chart-demo.xlsx**.
1. From the **Chart** dropdown, select **Revenue: Quarterly revenue**. The task pane displays the chart preview.
1. Select the destination slide in PowerPoint, then select **Insert chart image**.
1. Verify that one image appears on the selected slide and that the task pane confirms insertion. The image is 600 points wide; its height scales to preserve the chart's aspect ratio.
1. Stop the development session when you're finished.

   ```console
   npm stop
   ```

## Key parts of the sample

### Connect to the signed-in user's OneDrive

Selecting **Find workbooks** requests access to the user's OneDrive through MSAL.js and nested app authentication. [src/auth.ts](src/auth.ts) requests delegated `Files.ReadWrite`, reuses tokens when possible, and prompts for sign-in or consent when needed. If the sign-in popup can't open, the sample uses an Office dialog.

For authentication setup and implementation guidance, see [Enable SSO with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in) and [Using MSAL Browser in your JavaScript applications](https://learn.microsoft.com/entra/msal/javascript/browser/about-msal-browser).

### Discover workbooks and their charts

Selecting **Find workbooks** calls the Graph [drive-item search API](https://learn.microsoft.com/graph/api/driveitem-search). [src/graph.ts](src/graph.ts) follows `@odata.nextLink` pagination, filters results to local `.xlsx` files, and removes duplicates.

After the user chooses a workbook, the add-in [lists its worksheets](https://learn.microsoft.com/graph/api/workbook-list-worksheets) and [lists the charts](https://learn.microsoft.com/graph/api/worksheet-list-charts) on each worksheet. The picker includes worksheet names so charts with similar names can be distinguished. See [Working with Excel in Microsoft Graph](https://learn.microsoft.com/graph/api/resources/excel).

### Preview and insert the selected chart

Choosing a chart calls Graph's [chart-image API](https://learn.microsoft.com/graph/api/chart-image). The API returns a JSON object whose `value` is a Base64-encoded PNG. The task pane uses a data URL for the preview and enables insertion only after the image decodes successfully.

[src/insert-chart.ts](src/insert-chart.ts) passes the raw Base64 value to [`Office.context.document.setSelectedDataAsync`](https://learn.microsoft.com/javascript/api/office/office.document#office-office-document-setselecteddataasync-member(1)) with `Office.CoercionType.Image`. Its completion callback determines whether insertion succeeded. Setting the width without a height preserves the image's aspect ratio. For a simple example of inserting an image into a slide, see the [Script Lab image snippet](https://github.com/OfficeDev/office-js-snippets/blob/main/samples/powerpoint/images/insert-image.yaml).

## Solution

Solution | Author(s)
---------|----------
Insert Excel chart images from OneDrive into PowerPoint | Microsoft

## Version history

Version | Date | Comments
--------|------|---------
1.0 | December 2, 2026 | Moved and updated sample to use the unified manifest for Microsoft 365.

## Additional resources

- [Enable single sign-on in an Office Add-in with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in)
- [Office Add-in with NAA sample](../auth/Office-Add-in-SSO-NAA)
- [Using MSAL Browser in your JavaScript applications](https://learn.microsoft.com/entra/msal/javascript/browser/about-msal-browser)
- [Authorize to Microsoft Graph from an Office Add-in](https://learn.microsoft.com/office/dev/add-ins/develop/authorize-to-microsoft-graph-without-sso)
- [Microsoft Graph permissions reference](https://learn.microsoft.com/graph/permissions-reference)

## Questions and feedback

- Did you experience any problems with the sample? [Create an issue](https://github.com/OfficeDev/Office-Add-in-samples/issues/new/choose) and we'll help you out.
- For general questions about developing Office Add-ins, go to [Microsoft Q&A](https://learn.microsoft.com/answers/topics/office-js-dev.html) using the office-js-dev tag.

## Copyright

Copyright (c) 2026 Microsoft Corporation. All rights reserved.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information, see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/powerpoint-insert-chart" />
