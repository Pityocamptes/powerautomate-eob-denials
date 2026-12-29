# Puts one line back in the queue, like Retry Item in Orchestrator. It is reported again once it finishes.
# Example:  retry_line.ps1 "EOB_08_Summit.pdf|1"
param([Parameter(Mandatory)][string]$Line)
$root = Split-Path $PSScriptRoot -Parent
$name = $Line.Replace("'", "''")
$queue = New-Object -ComObject ADODB.Connection
$queue.Open("Provider=Microsoft.ACE.OLEDB.16.0;Data Source=$root\data\queue.accdb")
$found = $queue.Execute("SELECT COUNT(*) FROM QueueLines WHERE LineRef = '$name'").Fields.Item(0).Value
if ($found -eq 0) { "No line named $Line in the queue" }
else {
    $queue.Execute("UPDATE QueueLines SET LineStatus = 'New', Tries = 0, Reason = NULL, FinishedAt = NULL, ReportedAt = NULL, ReviewAction = NULL, ReviewNote = NULL, ReviewedAt = NULL WHERE LineRef = '$name'") | Out-Null
    "$Line is New again. Run the performer to work it."
}
$queue.Close()
