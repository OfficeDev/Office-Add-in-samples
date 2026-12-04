// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
/* global fetch, globalThis, setTimeout, URL */

export interface Workbook {
  id: string;
  name: string;
}

export interface Chart {
  id: string;
  name: string;
  worksheetId: string;
  worksheetName: string;
}

interface NamedItem {
  id: string;
  name: string;
  [key: string]: unknown;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function isNamedItem(value: unknown): value is NamedItem {
  return isRecord(value) && typeof value.id === "string" && typeof value.name === "string";
}

// encodeURIComponent leaves apostrophes unescaped, but they have meaning in OData paths.
function segment(value: string): string {
  return encodeURIComponent(value).replace(/'/g, "%27");
}

export class GraphClient {
  private readonly baseUrl = "https://graph.microsoft.com/v1.0";
  private readonly acquireToken: () => Promise<string>;
  private readonly send: typeof fetch;
  private readonly pause: (milliseconds: number) => Promise<void>;

  constructor(
    acquireToken: () => Promise<string>,
    send: typeof fetch = fetch.bind(globalThis),
    pause: (milliseconds: number) => Promise<void> = (milliseconds) =>
      new Promise((resolve) => setTimeout(resolve, milliseconds))
  ) {
    this.acquireToken = acquireToken;
    this.send = send;
    this.pause = pause;
  }

  async findWorkbooks(): Promise<Workbook[]> {
    const items = await this.list(
      "/me/drive/root/search(q='.xlsx')?$select=id,name,file,remoteItem"
    );
    const workbooks = items.filter(
      (item) => isRecord(item.file) && !item.remoteItem && item.name.toLowerCase().endsWith(".xlsx")
    );
    return [...new Map(workbooks.map(({ id, name }) => [id, { id, name }])).values()].sort((a, b) =>
      a.name.localeCompare(b.name)
    );
  }

  async listCharts(workbookId: string): Promise<Chart[]> {
    const path = `/me/drive/items/${segment(workbookId)}/workbook/worksheets`;
    const worksheets = await this.list(`${path}?$select=id,name`);
    const charts: Chart[] = [];
    for (const worksheet of worksheets) {
      const items = await this.list(`${path}/${segment(worksheet.id)}/charts?$select=id,name`);
      charts.push(
        ...items.map(({ id, name }) => ({
          id,
          name,
          worksheetId: worksheet.id,
          worksheetName: worksheet.name,
        }))
      );
    }
    return charts;
  }

  async getChartImage(workbookId: string, chart: Chart): Promise<string> {
    const data = await this.get(
      `/me/drive/items/${segment(workbookId)}/workbook/worksheets/${segment(chart.worksheetId)}` +
        `/charts/${segment(chart.id)}/image(width=1200,height=0,fittingMode='fit')`
    );
    if (!isRecord(data) || typeof data.value !== "string" || !data.value) {
      throw new Error("Microsoft Graph returned an empty or invalid chart image.");
    }
    return data.value;
  }

  private async list(path: string): Promise<NamedItem[]> {
    const items: NamedItem[] = [];
    const visited = new Set<string>();
    let next: string | undefined = path;
    while (next) {
      if (visited.has(next)) {
        throw new Error("Microsoft Graph returned a repeated pagination link.");
      }
      visited.add(next);
      const data = await this.get(next);
      if (!isRecord(data) || !Array.isArray(data.value) || !data.value.every(isNamedItem)) {
        throw new Error("Microsoft Graph returned an invalid item collection.");
      }
      items.push(...data.value);
      const link = data["@odata.nextLink"];
      if (link !== undefined && (typeof link !== "string" || !link)) {
        throw new Error("Microsoft Graph returned an invalid pagination link.");
      }
      next = link;
    }
    return items;
  }

  private async get(path: string): Promise<unknown> {
    const url = new URL(path.startsWith("/") ? `${this.baseUrl}${path}` : path);
    if (url.origin !== "https://graph.microsoft.com" || !url.pathname.startsWith("/v1.0/")) {
      throw new Error("Refusing to send a token to a URL outside Microsoft Graph v1.0.");
    }
    for (let attempt = 0; ; attempt++) {
      const token = await this.acquireToken();
      const response = await this.send(url.href, {
        headers: { Authorization: `Bearer ${token}` },
        credentials: "omit",
        redirect: "error",
      });
      if (response.ok) {
        return response.json();
      }
      if (response.status === 429 || response.status === 503) {
        const retryAfter = response.headers.get("Retry-After");
        const seconds = retryAfter === null ? 1 : Number(retryAfter);
        const delay = Number.isFinite(seconds)
          ? seconds * 1000
          : Date.parse(retryAfter || "") - Date.now();
        if (attempt < 2 && Number.isFinite(delay) && delay >= 0 && delay <= 30000) {
          await this.pause(delay);
          continue;
        }
        throw new Error(
          "Microsoft Graph is busy. Wait before trying again, following the service's Retry-After guidance."
        );
      }
      if (response.status === 401) {
        throw new Error(
          "Microsoft Graph rejected the sign-in token. Select Find workbooks to sign in again."
        );
      }
      if (response.status === 403) {
        throw new Error(
          "Access denied. Confirm Files.ReadWrite consent and your access to this workbook."
        );
      }
      const details: unknown = response.headers.get("Content-Type")?.includes("application/json")
        ? await response.json()
        : undefined;
      const message =
        isRecord(details) && isRecord(details.error) && typeof details.error.message === "string"
          ? details.error.message
          : response.statusText;
      throw new Error(`Microsoft Graph request failed (${response.status}): ${message}`);
    }
  }
}
