# SAP Excel → JS Converter (Windows)

A Windows tray application for converting local SAP Excel exports to JavaScript assets used by [Built-app](https://github.com/bnt1993/Built-app). It **never uploads SAP data**. All outputs remain on the paths you configure.

## Start

Install Python 3.11+ on Windows, then run:

```bat
py -m pip install -r requirements.txt
py main.py
```

To build a portable Windows EXE, run `build_windows.bat` **on Windows**. Your executable is created in `dist\SAP-Excel-JS-Converter.exe`. This archive includes source code, **not** a precompiled EXE (Windows compilation is required).

## Features

* Configure multiple Excel folders, filename patterns, JS output locations, sheets and heading row.
* Polls every 5 seconds without opening Excel until conversion is needed; detects all matching newly created or changed files. Changes are debounced and require two stable polls; files beginning with `~$` are ignored.
* Windows tray (double-click/"Mở ứng dụng", check now, full exit), closing the window hides it to the tray; Windows autostart via current-user Run registry.
* Notification when new/changed Excel source is found. Manual conversion by default. Optional automatic conversion.
* Validates source headers and profiles before replacing target JS; saves a `.bak` of last JS when overwriting; writes via atomic replace. Full activity log `%LOCALAPPDATA%\SAPExcelJSConverter\activity.log`; settings in `settings.json`.
* Profiles: `History.js`, `PO.js`, `GR.js`, `Request.js`, `Database`, `LX02.js`, `Amount.js`, custom JS, and `data.js` as **custom configurable profile**.

## Important format details

* PO, GR, History, Request preserve the **original JS global** and exact headers, and default to **text cells**, matching old VBA output more closely. Leave strict validation enabled unless the exported columns have changed. File timestamps are generated on export.
* `Database` exports `const DATABASE_HEADERS=[...]` and `const DATABASE_DATA=[...]`; duplicate headers remain intact because data is a list of lists (not a dictionary). Repo currently has a truncated `Database` file, so replace that only after validating your real workbook.
* `LX02.js` exports `globalThis.LX02` array of objects with its five expected field names.
* `Amount.js` expects a VND value from a chosen numeric column and generates `[date, number, "formatted VND"]`.
* `data.js` was not present on the repository's inspected main branch; its exact `window.*` name and row shape must be verified from your deployed copy before enabling it. The custom profile **does not claim** automatic compatibility.
* Only `.xlsx` or `.xlsm` supported. `.xls` needs an Excel save-as `.xlsx`; formulas use cached values (`data_only=True`).
* `Request.js`: exported workbook must have a `File Name` column. If your VBA used to add this field, populate it first or adjust the workbook.

## Safety and operations

* Set a different destination for each profile; don't point two rules at the same output.
* Store the output path in a local Built-app working copy or a shared deployment folder. The app **does not push to GitHub**, which avoids accidentally publishing confidential SAP exports.
* Existing files at app startup are treated as baseline, so it does not repeatedly notify for old files. Click **Kiểm tra ngay** to perform a new scan of changes; use **Chuyển tất cả** for an initial conversion.
* Monitor selects the **most recently modified** matching workbook in each folder. Use distinct patterns per profile to avoid converting the wrong SAP report.

## Known constraints

This initial version is testable source for Windows; tray toasts, startup and actual live-folder watching need validation on your Windows PC. Patterns and data schemas need adjustment against your original VBA macros and real SAP exports if those differ from repository fixtures. On network drives, polling is intentional to avoid unstable filesystem notifications.
