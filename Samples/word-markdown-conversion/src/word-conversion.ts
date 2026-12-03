// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT License.

import {
  inlineMarkdown,
  parseMarkdown,
  serializeMarkdown,
  type ExportBlock,
  type TextRun,
} from "./markdown.ts";

const headingStyles = [
  "Normal",
  "Heading1",
  "Heading2",
  "Heading3",
  "Heading4",
  "Heading5",
  "Heading6",
] as const;
const codeStyle = "NoSpacing";

function writeRuns(paragraph: Word.Paragraph, runs: TextRun[]): void {
  for (const run of runs) {
    const range = paragraph.getRange("Content").insertText(run.text, "End");
    range.font.bold = run.bold ?? false;
    range.font.italic = run.italic ?? false;
    range.font.name = run.code ? "Consolas" : "Calibri";
    range.hyperlink = run.hyperlink ?? "";
  }
}

async function detachFromListIfNeeded(
  paragraph: Word.Paragraph,
  context: Word.RequestContext,
): Promise<void> {
  paragraph.load("isListItem");
  await context.sync();
  if (paragraph.isListItem) {
    paragraph.detachFromList();
    await context.sync();
  }
}

export async function importMarkdown(markdown: string): Promise<void> {
  const blocks = parseMarkdown(markdown);
  await Word.run(async (context) => {
    const body = context.document.body;
    body.clear();
    for (const block of blocks) {
      if (block.kind === "table") {
        const table = body.insertTable(
          block.rows.length,
          block.rows[0].length,
          "End",
        );
        table.styleBuiltIn = "PlainTable1";
        table.headerRowCount = 1;
        table.styleBandedRows = false;
        table.styleFirstColumn = false;
        block.rows.forEach((row, rowIndex) => {
          row.forEach((runs, columnIndex) => {
            const paragraph = table
              .getCell(rowIndex, columnIndex)
              .body.paragraphs.getFirst();
            paragraph.styleBuiltIn = "Normal";
            writeRuns(paragraph, runs);
          });
        });
      } else if (block.kind === "list") {
        const first = body.insertParagraph("", "End");
        await detachFromListIfNeeded(first, context);
        first.styleBuiltIn = "Normal";
        const list = first.startNewList();
        const configured = new Set<number>();
        block.items.forEach((item, index) => {
          const paragraph =
            index === 0 ? first : list.insertParagraph("", "End");
          paragraph.listItem.level = item.level;
          if (!configured.has(item.level)) {
            if (item.ordered) {
              list.setLevelNumbering(item.level, "Arabic", [item.level, "."]);
              list.setLevelStartingNumber(item.level, item.start);
            } else {
              list.setLevelBullet(item.level, "Solid");
            }
            configured.add(item.level);
          }
          writeRuns(paragraph, item.runs);
        });
      } else {
        const lines = block.kind === "code" ? block.text.split("\n") : [""];
        for (const line of lines) {
          const paragraph = body.insertParagraph(line, "End");
          await detachFromListIfNeeded(paragraph, context);
          paragraph.styleBuiltIn =
            block.kind === "code" ? codeStyle : headingStyles[block.heading];
          if (block.kind === "code") {
            paragraph.font.name = "Consolas";
            paragraph.font.bold = false;
            paragraph.font.italic = false;
          }
          if (block.kind === "paragraph") writeRuns(paragraph, block.runs);
        }
      }
    }
    await context.sync();
  });
}

/** Read the body without inserting Markdown markers into the user's document. */
export async function exportMarkdown(): Promise<string> {
  const documentUrl = Office.context.document.url ?? "";
  return Word.run(async (context) => {
    const body = context.document.body;
    const paragraphs = body.paragraphs.load(
      "text,styleBuiltIn,tableNestingLevel,isListItem,font/name",
    );
    const tables = body.tables.load("values,isUniform,nestingLevel");
    await context.sync();

    if (
      tables.items.some(
        (table) => !table.isUniform || table.nestingLevel > 1,
      ) ||
      paragraphs.items.some((paragraph) => paragraph.tableNestingLevel > 1)
    ) {
      throw new Error(
        "Export supports rectangular tables without merged cells or nested tables.",
      );
    }

    const paragraphData = paragraphs.items.map((paragraph) => ({
      paragraph,
      html:
        paragraph.tableNestingLevel === 0 && paragraph.text.length > 0
          ? paragraph.getRange().getHtml()
          : undefined,
      list:
        paragraph.tableNestingLevel === 0 && paragraph.isListItem
          ? paragraph.list.load("id,levelTypes")
          : undefined,
      item:
        paragraph.tableNestingLevel === 0 && paragraph.isListItem
          ? paragraph.listItem.load("level,listString")
          : undefined,
    }));
    const tableData = tables.items.map((table) => ({
      // Comparing first-paragraph ranges also distinguishes adjacent tables.
      starts: paragraphData.map(({ paragraph }) =>
        paragraph.tableNestingLevel === 1
          ? table
              .getRange()
              .paragraphs.getFirst()
              .getRange()
              .compareLocationWith(paragraph.getRange())
          : undefined,
      ),
      cells: table.values.map((row, rowIndex) =>
        row.map((_, columnIndex) =>
          table
            .getCell(rowIndex, columnIndex)
            .body.getRange("Content")
            .getHtml(),
        ),
      ),
    }));
    await context.sync();

    const blocks: ExportBlock[] = [];
    const exportedTables = new Set<(typeof tableData)[number]>();
    for (let index = 0; index < paragraphData.length; index++) {
      const { paragraph, html, list, item } = paragraphData[index];
      if (paragraph.tableNestingLevel > 0) {
        const table = tableData.find(
          (candidate) => candidate.starts[index]?.value === "Equal",
        );
        if (table) {
          exportedTables.add(table);
          blocks.push({
            kind: "table",
            rows: table.cells.map((row) =>
              row.map((cell) => inlineMarkdown(cell.value, documentUrl)),
            ),
          });
        }
      } else {
        const levelType =
          list && item ? list.levelTypes[item.level] : undefined;
        let marker = "-";
        if (levelType === "Number") {
          const match = /^\d+/.exec(item!.listString);
          if (!match)
            throw new Error("Use Arabic numbering for lists before exporting.");
          marker = `${match[0]}.`;
        } else if (levelType && levelType !== "Bullet") {
          throw new Error(
            "Export supports bulleted and Arabic-numbered lists.",
          );
        }
        blocks.push({
          kind: "paragraph",
          text: paragraph.text,
          markdown: html ? inlineMarkdown(html.value, documentUrl) : "",
          heading: Math.max(
            0,
            headingStyles.findIndex(
              (style) => style === paragraph.styleBuiltIn,
            ),
          ),
          code:
            paragraph.styleBuiltIn === codeStyle &&
            paragraph.font.name === "Consolas",
          ...(list && item
            ? { list: { id: list.id, level: item.level, marker } }
            : {}),
        });
      }
    }
    if (exportedTables.size !== tableData.length) {
      throw new Error(
        "Unable to locate every table in document order. The export was not completed.",
      );
    }
    return serializeMarkdown(blocks);
  });
}
