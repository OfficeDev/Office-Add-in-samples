---
title: Estimation game in an Excel task pane
page_type: sample
urlFragment: excel-estimation-game
products:
  - office-excel
  - office
  - m365
languages:
  - javascript
extensions:
  contentType: samples
  technologies:
    - Add-ins
  createdDate: "12/04/2026 10:00:00 AM"
description: "Build an Excel task pane add-in that runs a daily size and weight estimation game, writes questions and answer keys into the sheet, and stores a streak in localStorage."
---

# Estimation game in an Excel task pane

This sample builds a small estimation game that runs in an Excel task pane. Every day the pane shows one size or weight question with four options. The sample demonstrates:

- Rendering a daily question chosen by UTC date from a built-in question bank.
- Giving instant answer feedback with a short fact.
- Writing the question, options, answer key, and fact into the worksheet at the selected cell with the Excel JavaScript API.
- Writing a full practice set as a formatted table in one action.
- Storing a daily streak and score in `localStorage`, with no account and no network calls besides loading the add-in pages and Office.js.

The question facts come from the Magnitudle open facts dataset, released under CC BY 4.0. The full daily game is at [magnitudle.net](https://www.magnitudle.net/).

## Applies to

- Excel on Windows
- Excel on Mac
- Excel on the web

The sample requires **ExcelApi 1.7**. To check API availability across supported clients, see [Excel JavaScript API requirement sets](https://learn.microsoft.com/javascript/api/requirement-sets/excel/excel-api-requirement-sets).

## Prerequisites

- A supported Excel installation connected to a Microsoft 365 account. Get a [free developer sandbox](https://developer.microsoft.com/microsoft-365/dev-program#Subscription) that provides a renewable 90-day Microsoft 365 E5 developer subscription.

## Run the sample

The sample is hosted as static pages, so there is nothing to build.

1. Download `manifest.xml` from this folder.
2. Sideload the add-in in Excel on the web: open a workbook, choose **Home > Add-ins > More Add-ins > Upload My Add-in**, and select the manifest file. For other clients, see [Sideload Office Add-ins for testing](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).
3. On the **Home** tab, choose **Daily Question** to open the task pane.
4. Pick an answer to see feedback and the fact.
5. Choose **Insert question into sheet** to write the question block at the selected cell, or **Insert full practice set (16 questions)** to write the practice table.
6. Choose **Practice another question** to cycle through the bank without affecting the daily streak.

To run the sample from your own hosting, copy `taskpane.html`, `taskpane.css`, `taskpane.js`, `commands.html`, and `commands.js` to any HTTPS static host and update the URLs in `manifest.xml` to match.

## Key parts of the sample

- `taskpane.js` holds the 16-question bank and the daily rotation. The daily question index is derived from the UTC date, so every user sees the same question on the same day.
- `insertQuestion` writes a labeled block (question, four options, answer, fact) starting at the active cell using `range.values`, then formats the answer row.
- `insertPracticeSet` builds a 17-row table (header plus 16 questions) and applies column widths and header formatting.
- Streak and score state is kept in `localStorage` under a single key. Answering today's question updates the streak once per UTC day; practice questions never change it.
- `commands.js` registers the ribbon button action that opens the task pane.

## Solution

Solution | Author(s)
---------|----------
excel-estimation-game | Magnitudle

## Version history

Version  | Date | Comments
---------| -----| --------
1.0  | December 4, 2026 | Initial release.

## Additional resources

- [Office Add-ins platform overview](https://learn.microsoft.com/office/dev/add-ins/overview/office-add-ins)
- [Excel JavaScript API overview](https://learn.microsoft.com/office/dev/add-ins/excel/excel-add-ins-ranges)
- [Sideload Office Add-ins for testing](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

## Questions and feedback

- Did you experience any problems with the sample? [Create an issue](https://github.com/OfficeDev/Office-Add-in-samples/issues/new/choose) and we'll help you out.
- For general questions about developing Office Add-ins, go to [Microsoft Q&A](https://learn.microsoft.com/answers/topics/office-js-dev.html) using the office-js-dev tag.

## Copyright

Copyright (c) 2026 Microsoft Corporation. All rights reserved.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information, see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/excel-estimation-game" />
