# Project Zomboid survival planner in an Excel task pane

This sample shows how to build a multi module Excel task pane add in for planning a Project Zomboid Build 42 run. It demonstrates table insertion, conditional formatting, data validation, custom functions, file import, local storage persistence, and a small localization pattern, all from one task pane.

- Replay a sample GPS track log from a CSV file, scrub through positions, and insert the track as a table. The replay uses a labelled sample log and does not connect to the game.
- Search a sample loot dataset of popular items and insert a loot checklist table with spawn contexts.
- Compare two sample items side by side in a table.
- Insert a town zombie risk matrix with a conditional formatting color scale. Density bands are labelled sample values.
- Build a floor by floor clearing plan, including a basement level, with a status drop down from data validation.
- Save personal markers in local storage and insert them as a table.
- Build and parse map share link hashes from tile coordinates.
- Insert a town to town route distance matrix and estimate walk, run, and drive times from tile distance.
- Switch the task pane language between English, Spanish, German, and Japanese sample strings.

The full game world behind the sample data covers 12 towns and 5,000+ items, and the companion map interface is available in 11 languages. The coordinates and town data in this sample come from the free Build 42 interactive map at [Project Zomboid Map](https://projectzomboidmap.net/), where you can inspect every floor and basement, search loot by item, and plan the same route visually before you travel.

## Applies to

- Excel on Windows
- Excel on Mac
- Excel on the web

## Prerequisites

- Microsoft 365 account with Excel
- Node.js and npm, for local development tooling
- A local HTTPS development server on port 3000, for example the Office Add in debugging tools

## Configure the sample

The manifest points at `https://localhost:3000`. Serve the sample folder over HTTPS on that port, or update every URL in `manifest.xml` to your own HTTPS host before sideloading. No API keys or backend services are required. Sample datasets live in the `data` folder and are also embedded in the task pane script so the sample runs without a data service.

## Run the sample

1. Start an HTTPS server for this folder on port 3000.
2. Generate the add-in icons: `node scripts/generate-icons.js`
3. Sideload `manifest.xml` in Excel, or run `npm start` with the Office Add in debugging tools installed.
3. Open the Survival Planner task pane from the Home tab.
4. Load `data/sample-gps-log.csv` in the GPS track replay section and move the scrubber.
5. Try each module button to insert its table into the active worksheet.
6. In a cell, try the custom functions `=PZ.BEARING(8446,11556,13450,1450)`, `=PZ.SHARELINK(13450,1450)`, `=PZ.PARSECOORD("#13450x1450x4")`, `=PZ.CALPERKG(300,0.4)`, and `=PZ.ETA(5576,"drive")`.

## Key parts of the sample

- `src/taskpane/taskpane.html` and `src/taskpane/taskpane.js` contain the task pane UI and all nine modules. Table insertion uses the Excel JavaScript API `tables.add` with `getRangeByIndexes`, the risk matrix adds a color scale through `conditionalFormats`, and the floor plan adds a list rule through `dataValidation`.
- `src/functions/functions.js` and `src/functions/functions.json` define the `PZ` custom functions namespace declared in the manifest.
- `data/sample-data.json` holds the labelled sample town and item dataset. Town coordinates were verified on December 24, 2026. Density bands, item weights, and spawn contexts are sample values for demonstration, clearly labelled in the UI and data file.
- `data/sample-gps-log.csv` is a synthetic position log for the replay module. It is not captured from a live game session.
- Markers and the selected language persist in the task pane local storage.
- Route times are straight line tile estimates using sample speed constants of 120 tiles per minute walking, 200 running, and 800 driving. Road distance will be longer.

## Solution

Solution | Author(s)
---------|----------
excel-project-zomboid-survival-planner | Community contributor

## Version history

Version  | Date | Comments
---------| -----| --------
1.0  | December 24, 2026 | Initial release.

## Additional resources

- Office Add ins documentation on Microsoft Learn
- Excel JavaScript API reference on Microsoft Learn
- Custom functions in Excel on Microsoft Learn

## Questions and feedback

- Did you experience any problems with the sample? Create an issue in the Office Add in samples repository and we will help you out.
- For general questions about developing Office Add ins, use Microsoft Q and A with the office js dev tag.

## Copyright

Copyright (c) 2026 Microsoft Corporation. All rights reserved.

This project has adopted the Microsoft Open Source Code of Conduct.

<img src="https://pnptelemetry.azurewebsites.net/pnp-officeaddins/samples/excel-project-zomboid-survival-planner" />
