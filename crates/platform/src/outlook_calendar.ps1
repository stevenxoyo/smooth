# Only access an existing Classic Outlook session; never start Outlook or log on.
# This script is embedded in Smooth and has no external input or network calls.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
try {
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
    $ns = $app.GetNamespace('MAPI')
    $calendar = $ns.GetDefaultFolder(9) # olFolderCalendar
    $items = $calendar.Items
    $items.Sort('[Start]')
    $items.IncludeRecurrences = $true
    # Outlook Jet restrictions use the current Windows locale and local time.
    $from = [DateTime]::Today.AddDays(-60)
    $to = [DateTime]::Today.AddDays(370)
    $culture = [Globalization.CultureInfo]::CurrentCulture
    $filter = "[Start] < '" + $to.ToString('g', $culture).Replace("'", "''") + "' AND [End] > '" + $from.ToString('g', $culture).Replace("'", "''") + "'"
    $filtered = $items.Restrict($filter)
    $result = New-Object 'System.Collections.Generic.List[Object]'
    $epoch = [DateTime]::new(1970, 1, 1)
    $item = $filtered.GetFirst()
    $count = 0
    while ($null -ne $item) {
        # Count is undefined for an unbounded recurring series; never use it.
        $count++
        if ($count -gt 10000) { throw 'Too many appointments' }
        # olAppointment = 26, olMeetingCanceled = 5, olMeetingReceivedAndCanceled = 7.
        if ([int]$item.Class -eq 26 -and [int]$item.MeetingStatus -notin @(5, 7)) {
            $start = [DateTime]$item.Start
            $end = [DateTime]$item.End
            $private = [int]$item.Sensitivity -ne 0
            $title = ''
            # Never read the subject of an item marked personal, private or confidential.
            if (-not $private) {
                $title = [string]$item.Subject
                if ($title.Length -gt 300) { $title = $title.Substring(0, 300) }
            }
            $result.Add(@{
                title = $title
                start = [long]($start - $epoch).TotalSeconds
                end = [long]($end - $epoch).TotalSeconds
                all_day = [bool]$item.AllDayEvent
                private = [bool]$private
            })
        }
        $item = $filtered.GetNext()
    }
    [Console]::Write((ConvertTo-Json -InputObject ($result.ToArray()) -Depth 3 -Compress))
    exit 0
} catch {
    # Do not emit item data, account identifiers, or COM exception details.
    exit 1
}
