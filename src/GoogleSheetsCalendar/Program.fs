open System
open System.IO
open System.Reflection
open Microsoft.Extensions.Configuration
open Calendar
open GoogleSheets

[<CLIMutable>]
type Configuration =
    {
        SpreadsheetId: string
        SheetId: int
        Year: int
        FirstDayOfWeek: DayOfWeek
    }

[<Literal>]
let CredentialFileName = "credential.json"

[<RequireQualifiedAccess>]
module NullCoalesce =
    let coalesce (b: 'a Lazy) (a: 'a) =
        if obj.ReferenceEquals(a, null) then
            b.Value
        else
            a

let getRootDirectoryPath () =
    AppContext.BaseDirectory

let createConfiguration rootDirectoryPath =
    let nativeConfiguration =
        (new ConfigurationBuilder())
            .SetBasePath(rootDirectoryPath)
            .AddJsonFile("appsettings.json", true, true)
            .AddEnvironmentVariables()
            .AddUserSecrets<Configuration>()
            .Build()

    let configuration =
        nativeConfiguration.Get<Configuration>()
        |> NullCoalesce.coalesce (lazy raise (InvalidOperationException("Configuration is missing")))

    if
        String.IsNullOrWhiteSpace(configuration.SpreadsheetId)
        || configuration.SpreadsheetId.Trim() = "<Configure via User Secrets or environment variable>"
    then
        raise (InvalidOperationException("SpreadsheetId must be set to the ID of the target spreadsheet."))

    if configuration.SheetId < 0 then
        raise (InvalidOperationException("SheetId must be a non-negative tab ID."))

    if configuration.Year < DateOnly.MinValue.Year || configuration.Year > DateOnly.MaxValue.Year then
        raise (InvalidOperationException("Year must be between 1 and 9999."))

    if not (Enum.IsDefined(configuration.FirstDayOfWeek)) then
        raise (InvalidOperationException("FirstDayOfWeek must be a day name from Sunday through Saturday."))

    let lastDayOfWeek = DayOfWeek.addDays 6 configuration.FirstDayOfWeek
    if
        (configuration.Year = DateOnly.MinValue.Year && configuration.FirstDayOfWeek <> DateOnly.MinValue.DayOfWeek)
        || (configuration.Year = DateOnly.MaxValue.Year && lastDayOfWeek <> DateOnly.MaxValue.DayOfWeek)
    then
        raise (InvalidOperationException("Year and FirstDayOfWeek must not produce weeks outside the supported date range."))

    configuration

[<EntryPoint>]
let main _ =
    printfn "Loading configuration..."
    let configuration = createConfiguration (getRootDirectoryPath ())

    printfn "Connecting to Google Sheets..."
    use spreadsheet =
        let credentialFileName = Path.Combine(getRootDirectoryPath (), CredentialFileName)
        Spreadsheet.createFromCredentialFileName credentialFileName configuration.SpreadsheetId

    printfn $"Calculating calendar for year {configuration.Year}..."
    let calendar = Calendar.calculate configuration.FirstDayOfWeek configuration.Year

    printfn "Updating spreadsheet..."
    CalendarRenderer.renderCalendar spreadsheet configuration.SheetId calendar

    printfn "Done."
    0
