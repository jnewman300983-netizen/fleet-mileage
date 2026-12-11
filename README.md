# Fleet Mileage

A private, offline, phone-first odometer log for a vehicle fleet. It keeps the layout and formulas of a "Fleet Mileage Analysis" Excel workbook (Dashboard, Settings and Log sheets).

- **Log km:** pick a vehicle, enter the odometer reading and date, and flip the Service switch if it was serviced.
- **Dashboard:** current km, total driven, trips, average per trip, days tracked, average daily and projected annual km, last and next service, km until service, status, EOL target, km until EOL, years left and projected EOL date.
- **History:** search, filter, edit and delete readings.
- **Fleet:** add, edit and remove vehicles; import and export .xlsx, CSV and JSON backups.

All data stays in your browser (localStorage). Nothing is uploaded, and the app makes no network requests. The repo holds no fleet data.

The app bundles SheetJS Community Edition (Apache-2.0), with its licence in `vendor/xlsx-LICENSE.txt`.

