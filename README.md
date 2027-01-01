# GoogleSheetsCalendar

Script for automatic creation of Google Sheet with calendar.

## Prerequisites

- Install the .NET 11 SDK (11.0.100 or a later stable 11.0 SDK, as specified in [global.json](./global.json)).
- Enable the Google Sheets API in the Google Cloud project for your service account. Save the service account's JSON key as `credential.json` next to [GoogleSheetsCalendar.fsproj](./src/GoogleSheetsCalendar/GoogleSheetsCalendar.fsproj). Keep the key out of version control.
- Share the target Google spreadsheet with the service account's email address (`client_email` in the key file) and grant it **Editor** access.

## Configuration

Set these keys in [appsettings.json](./src/GoogleSheetsCalendar/appsettings.json) or in .NET User Secrets:

- `SpreadsheetId`: the value between `/d/` and `/edit` in the spreadsheet URL.
- `SheetId`: the non-negative numeric `gid` in the URL when the target tab is selected. `0` is a valid tab ID.
- `Year`: the calendar year (1 through 9999), for example `2027`. At either end of the range, the chosen `FirstDayOfWeek` must keep all calendar weeks within that range.
- `FirstDayOfWeek`: an English day name, for example `Monday` or `Sunday`.

To set a value in User Secrets, run this from the repository root, replacing the placeholder with your spreadsheet ID. Use the same command with the other keys as needed. User Secrets override values in `appsettings.json`.

```powershell
dotnet user-secrets set SpreadsheetId "YOUR_SPREADSHEET_ID" --project .\src\GoogleSheetsCalendar\GoogleSheetsCalendar.fsproj
```
