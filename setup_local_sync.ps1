# このPCで、ドライバー情報の同期を45分ごとに自動実行する設定
$ErrorActionPreference = 'Stop'
$repo = $PSScriptRoot
$taskName = 'ドライバー情報反映'

# 携帯番号の保護に使うパスワードファイル（このPC内でコピーするだけ。GitHubには送らない）
if (-not (Test-Path "$repo\sheet_password.txt")) {
    Copy-Item -LiteralPath "$env:USERPROFILE\Desktop\AI関連－仮保存フォルダ\sheet_password.txt" -Destination "$repo\sheet_password.txt"
}

$python = "$env:LOCALAPPDATA\Programs\Python\Python314\python.exe"
$bat = @"
@echo off
cd /d "%~dp0"
set DRIVER_SYNC_UNATTENDED=1
set PYTHONIOENCODING=utf-8
set ALERT=%USERPROFILE%\Desktop\★ドライバー情報_同期エラー.txt
rem ログが5MBを超えたら1世代だけ残して切り替え（Python側では開いたままのため名前変更できない）
for %%A in (driver_sync_task.log) do if %%~zA GTR 5000000 move /y driver_sync_task.log driver_sync_task.log.old >nul
set FAILED=
echo ==== %date% %time% start >> driver_sync_task.log
"$python" driver_sync.py >> driver_sync_task.log 2>&1 || set FAILED=%FAILED% ドライバー情報
"$python" shipping_summary.py >> driver_sync_task.log 2>&1 || set FAILED=%FAILED% 出荷日サマリー
"$python" normalize_paste.py >> driver_sync_task.log 2>&1 || set FAILED=%FAILED% 貼り付け補正
"$python" monthly_backup.py >> driver_sync_task.log 2>&1 || set FAILED=%FAILED% 月次バックアップ
echo ==== %date% %time% end [%FAILED%] >> driver_sync_task.log
rem 失敗したらデスクトップに知らせのファイルを置き、成功したら消す（止まっても気付けるように）
if defined FAILED (
  echo %date% %time% 失敗:%FAILED% > "%ALERT%"
  echo 詳細は driver-sync-repo\driver_sync_task.log を確認。ログイン切れなら driver_sync.py --login を実行。>> "%ALERT%"
) else (
  if exist "%ALERT%" del "%ALERT%"
)
"@ -replace "`n", "`r`n"
[IO.File]::WriteAllText("$repo\run_driver_sync.bat", $bat, [Text.Encoding]::Default)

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
