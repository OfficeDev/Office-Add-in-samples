---
title: Convert between Word and Markdown
page_type: sample
urlFragment: word-markdown-conversion
products:
  - office-word
  - office
  - m365
languages:
  - typescript
  - javascript
extensions:
  contentType: samples
  technologies:
    - Add-ins
  createdDate: "11/30/2026 12:00:00 AM"
description: "Convert Markdown into editable Word headings, lists, tables, and formatted ranges, then export the document body to Markdown."
---

# Convert between Word and Markdown

Use a Word task pane add-in to edit Markdown content in Word.

- Convert Markdown headings, emphasis, links, code, nested lists, and tables into Word content.
- Edit the resulting paragraphs, lists, tables, and text ranges with Word.
- Export the document body to the task pane and download a Markdown file without changing the Word document.

The bundled example uses sample project notes. Conversion runs locally in the add-in; document content isn't sent to a conversion service.

## Applies to

This sample uses **WordApi 1.3** and a **unified manifest for Microsoft 365**.

- Word on Windows, Version 2501 (Build 18407.20002) or later, connected to a Microsoft 365 subscription
- Word on Mac, Version 16.103 (25101427) or later
- Word on the web

For manifest support, see [Client and platform support](https://learn.microsoft.com/office/dev/add-ins/develop/unified-manifest-overview#client-and-platform-support).

## Prerequisites

- An active LTS release of [Node.js](https://nodejs.org/) and npm.
- A supported Word client and a Microsoft 365 account that permits sideloading add-ins.

## Run the sample

1. Clone or download this repository. Open a terminal in **Samples/word-markdown-conversion**.
1. Install the dependencies.

   ```console
   npm install
   ```

1. Save your work and close Word if it's open. Start the local HTTPS server and sideload the add-in.

   ```console
   npm start
   ```

   Accept the development certificate prompt if prompted. If authentication is requested, sign in with the account you use in Word. For installation details, see [Sideload add-ins that use the unified manifest](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-add-in-with-unified-manifest).

   Sideloading on Windows or on Mac also makes the add-in available on the web for that account.

1. On the **Home** tab, select **Open converter** in the **Markdown** group. If the command isn't visible, select **Home** > **Add-ins** > **Word Markdown converter**.
1. From the task pane, select **Load example Markdown**. This changes only the task pane text box.
1. Select **Replace the entire document body when converting to Word**, then select **Convert Markdown to Word**.

   The example produces headings, three separate lists, a four-row table, a code block, and formatted text. The numbered list starts at "3". The nested bullet items have one level of indentation. Existing body content is replaced; headers and footers aren't reset. Save a copy first. Each successful import clears the replacement confirmation.

1. Edit a heading, a list item, and a table cell in Word.
1. Select **Export Word to Markdown**. The text box contains Markdown reflecting those edits. The Word document remains unchanged.
1. Select **Download Markdown**, or copy the contents of the text box into a Markdown editor. Download saves the current contents of the text box, so export again after further Word edits.
1. When finished, stop the local server and remove the sideloaded add-in.

   ```console
   npm stop
   ```

### Conversion limitations of the sample

This is a focused API sample, not a lossless document converter.

- Import supports headings 1-6, paragraphs, bold and italic text, inline code, code blocks, links, simple lists, and GitHub-style pipe tables. Blank lines and soft line breaks are normalized. Code-fence language labels and table alignment hints aren't preserved.
- Lists support up to nine levels. Within one Word list, each level has one bullet or numbering type and starting number. Each item must have one text paragraph and optional nested lists. Separate lists and lists at the end of the input are supported. Task lists and loose, multiparagraph lists are rejected.
- Table cells should contain single-paragraph inline content. Export flattens cell paragraph breaks to spaces and treats the first row as the Markdown header. Merged cells and nested tables are rejected.
- Links must use HTTP, HTTPS, `mailto:`, or a bookmark fragment. A bookmark link requires an existing Word bookmark; headings don't automatically create Word bookmarks for Markdown heading links. Same-document absolute links are reduced to fragments during export when their document URL matches.
- Raw HTML, images, block quotes, strikethrough, and other unsupported Markdown syntax are rejected before the document is changed. Markdown is parsed with the Marked library, then inserted as text and Word formatting rather than as untrusted HTML.
- Export reads only the document body. Headers, footers, comments, images, tracked-change metadata, custom styles, page layout, and other Word-only features aren't represented in Markdown. Use supported content for round-trip comparisons.
- Export recognizes built-in heading styles. A **No Spacing** paragraph entirely in **Consolas** is treated as code. Other font choices aren't preserved. Non-Arabic list numbering must be changed before export.
- Inline export uses Word's HTML representation and the Turndown library. Bold, italic, links, and monospace spans are supported, but platform-specific or stylesheet-only formatting can require manual correction. Adjacent code blocks can merge when they have the same Word formatting.

## Key parts of the sample

### Create editable paragraphs and formatted ranges

When you import Markdown, [the parser](src/markdown.ts) validates the complete input and produces blocks and formatted text runs. [The Word conversion code](src/word-conversion.ts) creates paragraphs and sets [`Paragraph.styleBuiltIn`](https://learn.microsoft.com/javascript/api/word/word.paragraph?#word-word-paragraph-stylebuiltin-member), so headings work independently of the Word display language.

Each run is inserted with [`Range.insertText`](https://learn.microsoft.com/javascript/api/word/word.range#word-word-range-inserttext-member(1)). The returned range's [`font`](https://learn.microsoft.com/javascript/api/word/word.range#word-word-range-font-member) and [`hyperlink`](https://learn.microsoft.com/javascript/api/word/word.range#word-word-range-hyperlink-member) properties apply emphasis, code formatting, and links. The converted content is inserted into the Word document and can be edited directly in Word.

### Build independent lists and real tables

For each Markdown list, [`Paragraph.startNewList`](https://learn.microsoft.com/javascript/api/word/word.paragraph#word-word-paragraph-startnewlist-member(1)) creates a separate Word list. [`List.insertParagraph`](https://learn.microsoft.com/javascript/api/word/word.list#word-word-list-insertparagraph-member(1)) adds subsequent items without relying on collection indexes or manually guessing list IDs. [`List.setLevelNumbering`](https://learn.microsoft.com/javascript/api/word/word.list#word-word-list-setlevelnumbering-member(2)), [`List.setLevelStartingNumber`](https://learn.microsoft.com/javascript/api/word/word.list#word-word-list-setlevelstartingnumber-member(1)), and [`ListItem.level`](https://learn.microsoft.com/javascript/api/word/word.listitem#word-word-listitem-level-member) preserve numbering starts and indentation.

New paragraphs can automatically become items in the preceding list. Import loads and synchronizes `Paragraph.isListItem` before calling `detachFromList`, and detaches only actual list items. This prevents newly inserted paragraphs from unintentionally continuing the preceding list.

Pipe-table rows become a real table through [`Body.insertTable`](https://learn.microsoft.com/javascript/api/word/word.body#word-word-body-inserttable-member(1)). Each cell receives its own formatted ranges, so editing the table in Word is part of the same round-trip workflow.

### Export without rewriting the document

Export loads paragraph styles, list levels, and tables through Word.js. It uses [`Range.compareLocationWith`](https://learn.microsoft.com/javascript/api/word/word.range#word-word-range-comparelocationwith-member(1)) to locate each table's first paragraph. This preserves document order, including adjacent tables, without including cell paragraphs twice.

[`Range.getHtml`](https://learn.microsoft.com/javascript/api/word/word.range#word-word-range-gethtml-member(1)) supplies inline formatting to the Turndown library; Word.js supplies the heading, table, and list structure rather than relying on platform-dependent HTML wrappers. [`Document.url`](https://learn.microsoft.com/javascript/api/office/office.document?view=common-js#office-office-document-url-member) identifies same-document bookmark links. The serializer escapes table pipes and chooses code fences long enough to contain literal backticks.

Export reads nonempty body paragraphs as whole paragraph ranges and table cells as content-only ranges, excluding cell boundary markers. Cell paragraphs aren't separately read as HTML because their content is already exported through the table.

The asynchronous operations use `Word.run`, `load`, and `context.sync` to batch reads before accessing their results. To learn more about this programming model, see [Application-specific API model](https://learn.microsoft.com/office/dev/add-ins/develop/application-specific-api-model).

## Solution

Solution | Author(s)
---------|----------
Convert between Word and Markdown | Microsoft

## Version history

Version | Date | Comments
--------|------|---------
1.0 | November 30, 2026 | Initial version in this repository.

## Additional resources

- [Word add-ins overview](https://learn.microsoft.com/office/dev/add-ins/word/word-add-ins-programming-overview)
- [WordApi 1.3 requirement set](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-1-3-requirement-set)
- [Unified manifest for Microsoft 365](https://learn.microsoft.com/office/dev/add-ins/develop/unified-manifest-overview)

## Questions and feedback

- Did you experience any problems with the sample? [Create an issue](https://github.com/OfficeDev/Office-Add-in-samples/issues/new/choose) and we'll help you out.
- For general questions about developing Office Add-ins, go to [Microsoft Q&A](https://learn.microsoft.com/answers/topics/office-js-dev.html) using the office-js-dev tag.

## Copyright

Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the [MIT license](../../LICENSE).

This sample's scenario is based on Microsoft's MIT-licensed [Word-Add-in-MarkdownConversion sample](https://github.com/OfficeDev/Word-Add-in-MarkdownConversion). Its runtime is reimplemented in TypeScript.

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information, see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/word-markdown-conversion" />
