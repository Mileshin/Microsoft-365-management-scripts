$logDirectory = "C:\taskscheduller\logs"
$daysToKeep = 30

$cutoffDate = (Get-Date).AddDays(-$daysToKeep)

$logFiles = Get-ChildItem -Path $logDirectory -File

foreach ($logFile in $logFiles) {
    if ($logFile.LastWriteTime -lt $cutoffDate) {
        Remove-Item $logFile.FullName -Force
    }
}