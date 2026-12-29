# Puts all the generated denials back in the queue, to measure the agent again after it changes.
# They have to be in the queue already. Run the dispatcher with load_test_lines set to yes to add them.
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$config = Get-Content "$root\config.json" -Raw | ConvertFrom-Json
$folder = Split-Path $config.facts_file -Parent
$onPdf = @{}
Import-Csv "$folder\answer_key_lines.csv" | ForEach-Object { $onPdf["$($_.file)|$($_.line)"] = $true }
$names = Import-Csv $config.facts_file | ForEach-Object { "$($_.file)|$($_.line)" } | Where-Object { -not $onPdf[$_] }

$queue = New-Object -ComObject ADODB.Connection
$queue.Open("Provider=Microsoft.ACE.OLEDB.16.0;Data Source=$root\data\queue.accdb")
$reset = 0
foreach ($name in $names) {
    $sql = $name.Replace("'", "''")
    if ($queue.Execute("SELECT COUNT(*) FROM QueueLines WHERE LineRef = '$sql'").Fields.Item(0).Value -gt 0) {
        $queue.Execute("UPDATE QueueLines SET LineStatus = 'New', Tries = 0, Reason = NULL, FinishedAt = NULL, ReportedAt = NULL, ReviewAction = NULL, ReviewNote = NULL, ReviewedAt = NULL WHERE LineRef = '$sql'") | Out-Null
        $reset++
    }
}
$waiting = $queue.Execute("SELECT COUNT(*) FROM QueueLines WHERE LineStatus = 'New'").Fields.Item(0).Value
$queue.Close()
"$reset of $(@($names).Count) generated denials are New again. $waiting lines are waiting in all."
if ($config.lines_per_run -gt 0) { "NOTE: lines_per_run is $($config.lines_per_run), so the performer will stop early. Set it to 0 for the whole queue." }
