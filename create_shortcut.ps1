# 在桌面创建 shot2ppt 快捷方式（可重复运行）
$Root = $PSScriptRoot
$ws = New-Object -ComObject WScript.Shell
$desktop = [Environment]::GetFolderPath("Desktop")
$lnkPath = Join-Path $desktop "连续截图 PPT.lnk"

$lnk = $ws.CreateShortcut($lnkPath)
$lnk.TargetPath = Join-Path $Root "panel.vbs"
$lnk.WorkingDirectory = $Root
$lnk.IconLocation = (Join-Path $Root "shot2ppt.ico") + ",0"
$lnk.Description = "shot2ppt - 截图存进文件夹，自动合成 PPT"
$lnk.Save()

Write-Host "已创建桌面快捷方式: $lnkPath"
