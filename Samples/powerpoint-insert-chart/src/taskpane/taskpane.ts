// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
/* global document, console, HTMLElement, HTMLButtonElement, HTMLFieldSetElement, HTMLSelectElement, HTMLImageElement, Option */

import { getAccessToken, initializeAuth } from "../auth.ts";
import { GraphClient, type Chart } from "../graph.ts";
import { insertChartImage } from "../insert-chart.ts";

function element<T extends HTMLElement>(id: string, type: { new (): T }): T {
  const value = document.getElementById(id);
  if (!(value instanceof type)) {
    throw new Error(`Missing task pane element: ${id}`);
  }
  return value;
}

const findButton = element("find-workbooks", HTMLButtonElement);
const insertButton = element("insert-chart", HTMLButtonElement);
const picker = element("picker", HTMLFieldSetElement);
const workbooks = element("workbooks", HTMLSelectElement);
const charts = element("charts", HTMLSelectElement);
const preview = element("preview", HTMLElement);
const image = element("chart-image", HTMLImageElement);
const caption = element("chart-caption", HTMLElement);
const status = element("status", HTMLElement);
const errorMessage = element("error", HTMLElement);
const graph = new GraphClient(getAccessToken);

let availableCharts: Chart[] = [];
let previewImage = "";
let busy = false;

function clearPreview(): void {
  previewImage = "";
  preview.hidden = true;
  image.removeAttribute("src");
  insertButton.disabled = true;
}

function resetCharts(): void {
  availableCharts = [];
  charts.replaceChildren(new Option("Select a chart", ""));
  clearPreview();
}

function showError(error: unknown): void {
  console.error(error);
  errorMessage.textContent = error instanceof Error ? error.message : String(error);
  errorMessage.hidden = false;
  status.textContent = "The action wasn't completed. Resolve the error and try again.";
}

async function perform(message: string, action: () => Promise<void>): Promise<void> {
  if (busy) {
    throw new Error("Wait for the current action to finish.");
  }
  busy = true;
  findButton.disabled = true;
  picker.disabled = true;
  insertButton.disabled = true;
  errorMessage.hidden = true;
  status.textContent = message;
  try {
    await action();
  } catch (error) {
    showError(error);
  } finally {
    busy = false;
    findButton.disabled = false;
    picker.disabled = workbooks.options.length <= 1;
    insertButton.disabled = !previewImage;
  }
}

async function findWorkbooks(): Promise<void> {
  await perform("Finding workbooks in OneDrive...", async () => {
    workbooks.replaceChildren(new Option("Select a workbook", ""));
    resetCharts();
    const items = await graph.findWorkbooks();
    items.forEach((item) => workbooks.add(new Option(item.name, item.id)));
    status.textContent = items.length
      ? `Found ${items.length} workbook(s). Select a workbook.`
      : "No .xlsx workbooks found. Upload the demo workbook to your OneDrive and try again after search indexing.";
  });
}

async function selectWorkbook(): Promise<void> {
  resetCharts();
  if (!workbooks.value) {
    status.textContent = "Select a workbook.";
    return;
  }
  await perform("Finding charts in the workbook...", async () => {
    availableCharts = await graph.listCharts(workbooks.value);
    availableCharts.forEach((chart, index) =>
      charts.add(new Option(`${chart.worksheetName}: ${chart.name}`, String(index)))
    );
    status.textContent = availableCharts.length
      ? `Found ${availableCharts.length} chart(s). Select a chart to preview.`
      : "This workbook has no charts. Select another workbook.";
  });
}

async function selectChart(): Promise<void> {
  clearPreview();
  if (!charts.value) {
    status.textContent = "Select a chart.";
    return;
  }
  await perform("Loading the chart preview...", async () => {
    const chart = availableCharts[Number(charts.value)];
    if (!chart) {
      throw new Error("The selected chart is no longer available. Select the workbook again.");
    }
    const base64 = await graph.getChartImage(workbooks.value, chart);
    image.alt = `${chart.name} on worksheet ${chart.worksheetName}`;
    image.src = `data:image/png;base64,${base64}`;
    try {
      await image.decode();
    } catch (error) {
      throw new Error(`The chart preview could not be decoded: ${String(error)}`);
    }
    previewImage = base64;
    caption.textContent = image.alt;
    preview.hidden = false;
    status.textContent =
      "Select the destination slide in PowerPoint, then select Insert chart image.";
  });
}

void Office.onReady()
  .then(async (info) => {
    if (info.host !== Office.HostType.PowerPoint) {
      throw new Error("Open this sample in PowerPoint.");
    }
    if (!Office.context.requirements.isSetSupported("ImageCoercion", "1.1")) {
      throw new Error("This PowerPoint client doesn't support image insertion.");
    }
    await initializeAuth();
    findButton.addEventListener("click", () => void findWorkbooks());
    workbooks.addEventListener("change", () => void selectWorkbook());
    charts.addEventListener("change", () => void selectChart());
    insertButton.addEventListener("click", () => {
      void perform("Inserting the chart image...", async () => {
        await insertChartImage(previewImage);
        status.textContent =
          "Chart image inserted. It won't refresh when the source workbook changes.";
      });
    });
    findButton.disabled = false;
    status.textContent = "Select Find workbooks to connect to your OneDrive for Business.";
  })
  .catch(showError);
