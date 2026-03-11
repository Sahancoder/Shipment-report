# Shipment Report Updater

Desktop app to update `DAILY SHIPMENT REPORT.xlsx` without opening Excel and editing cells manually.

## What it does

- Searches both `MCO` and `GAC`
- Finds the row by `HBL` in column `B`
- Updates:
  - `P` = `CB Received Date`
  - `Q` = `MDO`
  - `R` = `Agent Payment`
  - `S` = `Invoice Generated`
- Stops with an error if the shipment is not found
- Stops with an error if the same HBL exists in more than one row

## Files

- App source: `shipment_update.py`
- Ready-to-run executable: `dist\\ShipmentReportUpdater.exe`
- Rebuild script: `build_exe.bat`

## How to use the EXE

1. Keep `ShipmentReportUpdater.exe` in a writable folder such as Desktop.
2. Double-click the EXE.
3. Click `Browse` and select `DAILY SHIPMENT REPORT.xlsx` if the default path is not correct.
4. Enter the `HBL` number.
5. Pick the date and dropdown values.
6. Click `Search Shipment`.
7. Click `Update Workbook`.

## Important

- Close the Excel workbook before saving from the app.
- If an unexpected error happens, the app now writes details to `shipment_updater.log` under `%LOCALAPPDATA%\ShipmentReportUpdater` when possible.
- Common failures are: workbook open in Excel, invalid/non-`.xlsx` file selected, shipment not found, or the same HBL appearing more than once.

## Rebuild

Run:

```bat
build_exe.bat
```
