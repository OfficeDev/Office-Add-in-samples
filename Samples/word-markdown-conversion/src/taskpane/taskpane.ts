// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT License.

import { exportMarkdown, importMarkdown } from "../word-conversion.ts";
import { exampleMarkdown } from "./example.ts";

function requiredElement<T extends HTMLElement>(
  id: string,
  type: new () => T,
): T {
  const element = document.getElementById(id);
  if (!(element instanceof type))
    throw new Error(`Missing task-pane control: ${id}.`);
  return element;
}

const controls = requiredElement("controls", HTMLFieldSetElement);
const markdown = requiredElement("markdown", HTMLTextAreaElement);
const confirmation = requiredElement("confirm-replace", HTMLInputElement);
const status = requiredElement("status", HTMLParagraphElement);

function notify(message: string, error = false): void {
  status.textContent = message;
  status.dataset.error = String(error);
}

async function perform(action: () => Promise<void>): Promise<void> {
  controls.disabled = true;
  controls.setAttribute("aria-busy", "true");
  notify("Working...");
  try {
    await action();
  } catch (error) {
    console.error(error);
    if (error instanceof OfficeExtension.Error) {
      const { errorLocation, statement } = error.debugInfo;
      notify(
        [
          `${error.code}: ${error.message}`,
          errorLocation && `Location: ${errorLocation}`,
          statement && `Statement: ${statement}`,
        ]
          .filter(Boolean)
          .join("\n"),
        true,
      );
    } else {
      notify(error instanceof Error ? error.message : String(error), true);
    }
  } finally {
    controls.disabled = false;
    controls.removeAttribute("aria-busy");
  }
}

Office.onReady(({ host }) => {
  if (
    host !== Office.HostType.Word ||
    !Office.context.requirements.isSetSupported("WordApi", "1.3")
  ) {
    notify("This sample requires Word with WordApi 1.3.", true);
    return;
  }

  controls.disabled = false;
  notify("Load the example, or paste your Markdown.");

  requiredElement("load-example", HTMLButtonElement).addEventListener(
    "click",
    () => {
      markdown.value = exampleMarkdown;
      confirmation.checked = false;
      notify("Example loaded. Confirm replacement before converting to Word.");
    },
  );
  requiredElement("to-word", HTMLButtonElement).addEventListener("click", () =>
    perform(async () => {
      if (!confirmation.checked)
        throw new Error("Confirm replacement of the document body first.");
      await importMarkdown(markdown.value);
      confirmation.checked = false;
      notify(
        "Converted to Word. Edit the document, then export it to Markdown.",
      );
    }),
  );
  requiredElement("to-markdown", HTMLButtonElement).addEventListener(
    "click",
    () =>
      perform(async () => {
        markdown.value = await exportMarkdown();
        confirmation.checked = false;
        notify("Exported to the text box. The Word document is unchanged.");
      }),
  );
  requiredElement("download", HTMLButtonElement).addEventListener("click", () =>
    perform(async () => {
      if (!markdown.value.trim())
        throw new Error("There is no Markdown to download.");
      const url = URL.createObjectURL(
        new Blob([markdown.value], { type: "text/markdown;charset=utf-8" }),
      );
      const link = document.createElement("a");
      link.href = url;
      link.download = "document.md";
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      notify("Markdown download requested. You can also copy the text box.");
    }),
  );
}).catch((error: unknown) => {
  console.error(error);
  notify(
    `Unable to initialize Office: ${error instanceof Error ? error.message : String(error)}`,
    true,
  );
});
