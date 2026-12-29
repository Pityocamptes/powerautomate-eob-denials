# Creates the folders and the Access queue. Safe to run again: it only adds what is missing.
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
foreach ($folder in "logs", "run", "results", "reports", "reviewed") { New-Item "$root\data\$folder" -ItemType Directory -Force | Out-Null }

$db = "$root\data\queue.accdb"
$connect = "Provider=Microsoft.ACE.OLEDB.16.0;Data Source=$db"
if (-not (Test-Path $db)) {
    $catalog = New-Object -ComObject ADOX.Catalog
    $catalog.Create($connect) | Out-Null
    $catalog.ActiveConnection.Close()
}

$tables = [ordered]@{
    QueueLines = "CREATE TABLE QueueLines (Id AUTOINCREMENT PRIMARY KEY, LineRef TEXT(100) NOT NULL, LineStatus TEXT(30) NOT NULL, Tries LONG, Reason LONGTEXT, LineJson LONGTEXT, AddedAt DATETIME, StartedAt DATETIME, FinishedAt DATETIME, ReportedAt DATETIME, ReviewAction TEXT(30), ReviewNote LONGTEXT, ReviewedAt DATETIME)",
                 "CREATE UNIQUE INDEX OneRowPerLine ON QueueLines (LineRef)"
    Pdfs       = "CREATE TABLE Pdfs (FileName TEXT(200) PRIMARY KEY, Fingerprint TEXT(100), PdfStatus TEXT(30) NOT NULL, Reason LONGTEXT, LinesFound LONG, CheckedAt DATETIME, ReportedAt DATETIME)"
}
$queue = New-Object -ComObject ADODB.Connection
$queue.Open($connect)
foreach ($name in $tables.Keys) {
    $exists = $true
    try { $queue.Execute("SELECT TOP 1 * FROM $name").Close() } catch { $exists = $false }
    if ($exists) { "$name is already there" }
    else { foreach ($sql in $tables[$name]) { $queue.Execute($sql) | Out-Null }; "$name created" }
}
$queue.Close(); $queue.Open($connect)
# Columns added after the first version, for a queue that is already in use
$added = @(
    @("Pdfs", "ReportedAt", "DATETIME"),
    @("QueueLines", "ReviewAction", "TEXT(30)"),
    @("QueueLines", "ReviewNote", "LONGTEXT"),
    @("QueueLines", "ReviewedAt", "DATETIME")
)
foreach ($item in $added) {
    $table, $column, $type = $item
    try { $queue.Execute("SELECT TOP 1 $column FROM $table").Close() }
    catch { $queue.Execute("ALTER TABLE $table ADD COLUMN $column $type") | Out-Null; "${table}: added $column" }
}
$queue.Close()
"Queue ready: $db"
