// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT License.

import { Lexer, type Token, type Tokens } from "marked";
import { decodeHTML } from "entities";
import TurndownService from "turndown";

export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  code?: boolean;
  hyperlink?: string;
}

export interface ListEntry {
  level: number;
  ordered: boolean;
  start: number;
  runs: TextRun[];
}

export type MarkdownBlock =
  | { kind: "paragraph"; runs: TextRun[]; heading: number }
  | { kind: "code"; text: string }
  | { kind: "list"; items: ListEntry[] }
  | { kind: "table"; rows: TextRun[][][] };

export function validateLink(href: string): string {
  if (/^#[^\s]+$/.test(href)) return href;
  const url = new URL(href);
  if (!["https:", "http:", "mailto:"].includes(url.protocol)) {
    throw new Error(
      "Links must use https, http, mailto, or an existing Word bookmark.",
    );
  }
  return href;
}

function inlineRuns(
  tokens: Token[],
  format: Omit<TextRun, "text"> = {},
): TextRun[] {
  return tokens.flatMap((token): TextRun[] => {
    switch (token.type) {
      case "text":
      case "escape":
        return [
          { ...format, text: decodeHTML(token.text).replace(/\r?\n/g, " ") },
        ];
      case "strong":
        return inlineRuns(token.tokens ?? Lexer.lexInline(token.text), {
          ...format,
          bold: true,
        });
      case "em":
        return inlineRuns(token.tokens ?? Lexer.lexInline(token.text), {
          ...format,
          italic: true,
        });
      case "codespan":
        return [{ ...format, text: token.text, code: true }];
      case "link":
        return inlineRuns(token.tokens ?? Lexer.lexInline(token.text), {
          ...format,
          hyperlink: validateLink(decodeHTML(token.href)),
        });
      case "br":
        return [{ ...format, text: "\v" }];
      default:
        throw new Error(
          `Unsupported inline Markdown: ${token.type}. Remove it before converting.`,
        );
    }
  });
}

function isList(token: Token): token is Tokens.List {
  return token.type === "list";
}

function listEntries(token: Token, level = 0): ListEntry[] {
  if (!isList(token)) throw new Error("Expected a Markdown list.");
  if (level > 8) throw new Error("Word supports at most nine list levels.");
  return token.items.flatMap((item) => {
    if (item.task || item.loose) {
      throw new Error(
        "Use simple list items, without task checkboxes or multiple paragraphs.",
      );
    }
    const text = item.tokens.filter(
      (child): child is Tokens.Text => child.type === "text",
    );
    if (
      text.length !== 1 ||
      item.tokens.some(
        (child) => !["text", "list", "space"].includes(child.type),
      )
    ) {
      throw new Error(
        "Each list item must contain one text paragraph and optional nested lists.",
      );
    }
    return [
      {
        level,
        ordered: token.ordered,
        start: typeof token.start === "number" ? token.start : 1,
        runs: inlineRuns(text[0].tokens ?? Lexer.lexInline(text[0].text)),
      },
      ...item.tokens.flatMap((child) =>
        child.type === "list" ? listEntries(child, level + 1) : [],
      ),
    ];
  });
}

/** Validate the entire input before any document content is replaced. */
export function parseMarkdown(markdown: string): MarkdownBlock[] {
  if (!markdown.trim()) throw new Error("Enter Markdown before converting.");
  return Lexer.lex(markdown, { gfm: true }).flatMap(
    (token): MarkdownBlock[] => {
      switch (token.type) {
        case "space":
          return [];
        case "heading":
          return [
            {
              kind: "paragraph",
              heading: token.depth,
              runs: inlineRuns(token.tokens ?? Lexer.lexInline(token.text)),
            },
          ];
        case "paragraph":
          return [
            {
              kind: "paragraph",
              heading: 0,
              runs: inlineRuns(token.tokens ?? Lexer.lexInline(token.text)),
            },
          ];
        case "code":
          return [{ kind: "code", text: token.text }];
        case "table":
          return [
            {
              kind: "table",
              rows: [token.header, ...token.rows].map(
                (row: Tokens.TableCell[]) =>
                  row.map((cell) => inlineRuns(cell.tokens)),
              ),
            },
          ];
        case "list": {
          const items = listEntries(token);
          const levels = new Map<number, ListEntry>();
          for (const item of items) {
            const previous = levels.get(item.level);
            if (
              previous &&
              (previous.ordered !== item.ordered ||
                (item.ordered && previous.start !== item.start))
            ) {
              throw new Error(
                "Use one bullet or numbering type and starting number at each level within a Word list.",
              );
            }
            levels.set(item.level, item);
          }
          return [{ kind: "list", items }];
        }
        default:
          throw new Error(
            `Unsupported Markdown block: ${token.type}. Remove it before converting.`,
          );
      }
    },
  );
}

export function inlineMarkdown(html: string, documentUrl = ""): string {
  const turndown = new TurndownService({
    headingStyle: "atx",
    bulletListMarker: "-",
    codeBlockStyle: "fenced",
    emDelimiter: "*",
  });
  turndown.remove(["head", "style", "script", "title"]);
  const escape = turndown.escape;
  turndown.escape = (text) =>
    escape(text).replace(/&/g, "&amp;").replace(/</g, "&lt;");

  // Structure comes from Word.js, not platform-dependent HTML heading/list wrappers.
  turndown.addRule("wordStructure", {
    filter: ["p", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li"],
    replacement: (content, node) => {
      const first = node.firstChild;
      const padding = node.firstElementChild;
      // Some Windows list numbers are bare text followed by a padding span.
      if (
        node.nodeName === "P" &&
        /\bMsoListParagraph\w*\b/.test(node.getAttribute("class") ?? "") &&
        first?.nodeType === 3 &&
        /^\d+[.)]\s*$/.test(first.textContent ?? "") &&
        first.nextSibling === padding &&
        padding?.nodeName === "SPAN" &&
        /^\s+$/.test(padding.textContent ?? "") &&
        /\b7(?:\.0)?pt\b/i.test(padding.getAttribute("style") ?? "") &&
        /Times New Roman/i.test(padding.getAttribute("style") ?? "")
      ) {
        return content.replace(/^\d+\\?[.)]\s+/, "");
      }
      return content;
    },
  });
  turndown.addRule("wordFont", {
    filter: "span",
    replacement: (content, node) => {
      const style = (node as HTMLElement).style;
      if (/consolas|courier|monospace/i.test(style.fontFamily)) {
        return codeSpan(node.textContent ?? "");
      }
      const whitespace = /^(\s*)([\s\S]*?)(\s*)$/.exec(content);
      if (!whitespace || !whitespace[2]) return content;
      let text = whitespace[2];
      if (style.fontStyle === "italic") text = `*${text}*`;
      if (style.fontWeight === "bold" || Number(style.fontWeight) >= 600)
        text = `**${text}**`;
      return whitespace[1] + text + whitespace[3];
    },
  });
  turndown.addRule("safeLink", {
    filter: "a",
    replacement: (content, node) => {
      let href = node.getAttribute("href");
      if (href && documentUrl && href.startsWith(`${documentUrl}#`)) {
        href = href.slice(documentUrl.length);
      }
      return href
        ? `[${content}](<${validateLink(href).replace(/>/g, "%3E")}>)`
        : content;
    },
  });
  turndown.addRule("wordListMarker", {
    filter: (node) => {
      if (
        /(?:^|;)\s*mso-list:\s*ignore\b/i.test(node.getAttribute("style") ?? "")
      )
        return true;
      // Windows filtered HTML can omit mso-list:ignore on the list-marker wrapper.
      const parent = node.parentElement;
      return (
        node.nodeName === "SPAN" &&
        /\bMsoListParagraph\w*\b/.test(parent?.getAttribute("class") ?? "") &&
        parent?.firstElementChild === node &&
        ((/symbol|wingdings/i.test(node.style.fontFamily) &&
          /^[^\s]\s*$/.test(node.textContent ?? "")) ||
          /^(?:-|\d+[.)])\s*$/.test(node.textContent ?? "")) &&
        Array.from(node.children).some(
          (child) =>
            child.nodeName === "SPAN" && /^\s+$/.test(child.textContent ?? ""),
        )
      );
    },
    replacement: () => "",
  });
  return turndown.turndown(html).trim();
}

function codeSpan(text: string): string {
  const fence = "`".repeat(
    Math.max(0, ...(text.match(/`+/g) ?? []).map((run) => run.length)) + 1,
  );
  const padding = text.startsWith("`") || text.endsWith("`") ? " " : "";
  return `${fence}${padding}${text}${padding}${fence}`;
}

export interface ExportParagraph {
  kind: "paragraph";
  text: string;
  markdown: string;
  heading: number;
  code: boolean;
  list?: { id: number; level: number; marker: string };
}

export type ExportBlock = ExportParagraph | { kind: "table"; rows: string[][] };

export function serializeMarkdown(blocks: ExportBlock[]): string {
  const output: string[] = [];
  for (let index = 0; index < blocks.length; index++) {
    const block = blocks[index];
    if (block.kind === "table") {
      const rows = block.rows.map(
        (row) =>
          `| ${row.map((cell) => cell.replace(/\|/g, "\\|").replace(/\r?\n/g, " ")).join(" | ")} |`,
      );
      output.push(
        [
          rows[0],
          `| ${block.rows[0].map(() => "---").join(" | ")} |`,
          ...rows.slice(1),
        ].join("\n"),
      );
    } else if (block.code) {
      const lines = [block.text];
      while (index + 1 < blocks.length) {
        const next = blocks[index + 1];
        if (next.kind !== "paragraph" || !next.code) break;
        lines.push(next.text);
        index++;
      }
      const text = lines.join("\n");
      const fence = "`".repeat(
        Math.max(2, ...(text.match(/`+/g) ?? []).map((run) => run.length)) + 1,
      );
      output.push(`${fence}\n${text}\n${fence}`);
    } else if (block.list) {
      const lines = [
        `${"    ".repeat(block.list.level)}${block.list.marker} ${block.markdown}`,
      ];
      while (index + 1 < blocks.length) {
        const next = blocks[index + 1];
        if (next.kind !== "paragraph" || next.list?.id !== block.list.id) break;
        lines.push(
          `${"    ".repeat(next.list.level)}${next.list.marker} ${next.markdown}`,
        );
        index++;
      }
      output.push(lines.join("\n"));
    } else if (block.markdown) {
      output.push(
        `${"#".repeat(block.heading)}${block.heading ? " " : ""}${block.markdown}`,
      );
    }
  }
  return output.join("\n\n") + (output.length ? "\n" : "");
}
