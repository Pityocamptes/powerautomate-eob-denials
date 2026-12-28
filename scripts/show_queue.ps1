# Prints what is in the queue: how many lines have each status, and every PDF that needs a person.
$root = Split-Path $PSScriptRoot -Parent
$queue = New-Object -ComObject ADODB.Connection
$queue.Open("Provider=Microsoft.ACE.OLEDB.16.0;Data Source=$root\data\queue.accdb")
function Show($sql) {
    $rows = $queue.Execute($sql)
    while (-not $rows.EOF) {
        $line = [ordered]@{}
        foreach ($field in $rows.Fields) { $line[$field.Name] = $field.Value }
        [pscustomobject]$line
        $rows.MoveNext()
    }
}
Show "SELECT LineStatus, COUNT(*) AS HowMany FROM QueueLines GROUP BY LineStatus" | Format-Table -AutoSize
Show "SELECT FileName, Reason FROM Pdfs WHERE PdfStatus = 'needs_person'" | Format-Table -AutoSize -Wrap
$queue.Close()
