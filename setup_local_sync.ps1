# このPCで、ドライバー情報の同期を45分ごとに自動実行する設定
$ErrorActionPreference = 'Stop'
$repo = $PSScriptRoot
$taskName = 'ドライバー情報反映'

# 携帯番号の保護に使うパスワードファイル（このPC内でコピーするだけ。GitHubには送らない）
if (-not (Test-Path "$repo\sheet_password.txt")) {
    Copy-Item -LiteralPath "$env:USERPROFILE\Desktop\AI関連－仮保存フォルダ\sheet_password.txt" -Destination "$repo\sheet_password.txt"
}

$python = "$env:LOCALAPPDATA\Programs\Python\Python314\python.exe"
$bat = "@echo off`r`ncd /d `"%~dp0`"`r`n`"$python`" run_all.py`r`n"  # 処理はrun_all.pyに置く（batは1行・ASCIIのみ）
[IO.File]::WriteAllText("$repo\run_driver_sync.bat", $bat, [Text.Encoding]::ASCII)

$action = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless cmd.exe /c `"$repo\run_driver_sync.bat`"" -WorkingDirectory $repo
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(45) -RepetitionInterval (New-TimeSpan -Minutes 45)
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries

Set-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings | Out-Null
Enable-ScheduledTask -TaskName $taskName | Out-Null
# 月次バックアップは同期batに統合したので、単独タスク（ブラウザを開いて固まり強制終了していた）は止める
if (Get-ScheduledTask -TaskName 'DriverInfoMonthlyBackup' -ErrorAction SilentlyContinue) {
    Disable-ScheduledTask -TaskName 'DriverInfoMonthlyBackup' | Out-Null
}
Start-ScheduledTask -TaskName $taskName

Write-Host '設定できました。いま1回目の同期を実行中です（10分ほどで反映されます）。以後45分ごとに自動で更新します。'
