// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.

export function insertChartImage(image: string): Promise<void> {
  if (!image) {
    return Promise.reject(new Error("Select and preview a chart before inserting it."));
  }
  return new Promise((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(
      image,
      {
        coercionType: Office.CoercionType.Image,
        imageLeft: 50,
        imageTop: 50,
        imageWidth: 600,
      },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(`PowerPoint could not insert the chart: ${result.error.message}`));
        } else {
          resolve();
        }
      }
    );
  });
}
