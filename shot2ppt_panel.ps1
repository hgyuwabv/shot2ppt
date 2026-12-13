# shot2ppt 控制面板（PowerShell + WinForms，系统自带组件）
# 由桌面快捷方式/panel.vbs 以隐藏方式启动；关闭窗口会缩到托盘，退出请用托盘右键。
# 功能：状态监控 / 一键截图（Ctrl+Alt+A）/ 打开 PPT / 打开文件夹 / 启停监控
$ErrorActionPreference = "SilentlyContinue"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem
if (-not $env:SHOT2PPT_NO_DPI) {
    Add-Type -Name U -Namespace W -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
    [W.U]::SetProcessDPIAware() | Out-Null
}

# ---------- 全局热键宿主（Ctrl+Alt+A） ----------
if (-not ("Shot2Ppt.HotkeyWindow" -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
namespace Shot2Ppt {
    public class HotkeyWindow : NativeWindow {
        [DllImport("user32.dll")] public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
        [DllImport("user32.dll")] public static extern bool UnregisterHotKey(IntPtr hWnd, int id);
        public event EventHandler HotkeyPressed;
        protected override void WndProc(ref Message m) {
            if (m.Msg == 0x0312 && HotkeyPressed != null) { HotkeyPressed(this, EventArgs.Empty); }
            base.WndProc(ref m);
        }
    }
}
"@ -ReferencedAssemblies @("System.dll", "System.Core.dll", "System.Drawing.dll", "System.Windows.Forms.dll")
}

$Root = $PSScriptRoot

# ---------- 定位 python ----------
$py = Join-Path $Root ".venv\Scripts\python.exe"
if (-not (Test-Path $py)) { $py = "python" }
$mainScript = Join-Path $Root "shot2ppt.py"
$pidFile    = Join-Path $Root ".shot2ppt.pid"
$logFile    = Join-Path $Root "shot2ppt.log"

# ---------- 读取配置 ----------
$cfg = Get-Content (Join-Path $Root "config.json") -Raw -Encoding UTF8 | ConvertFrom-Json
$folder = [string]$cfg.folder
if (-not [IO.Path]::IsPathRooted($folder)) { $folder = Join-Path $Root $folder }
$output = [string]$cfg.output
if (-not [IO.Path]::IsPathRooted($output)) { $output = Join-Path $folder $output }
$exts = ".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff", ".jfif"

$script:Running = $false
$script:ReallyExit = $false
$script:Capturing = $false

# ---------- 状态采集 ----------
function Get-StatusInfo {
    $r = $false; $procId = 0
    if (Test-Path $pidFile) {
        try {
            $info = Get-Content $pidFile -Raw -Encoding UTF8 | ConvertFrom-Json
            $proc = Get-Process -Id $info.pid -ErrorAction SilentlyContinue
            if ($proc -and $proc.ProcessName -like "*python*") { $r = $true; $procId = $info.pid }
        } catch {}
    }
    $pages = 0; $sizeTxt = ""; $ago = "还没生成"
    if (Test-Path $output) {
        $f = Get-Item $output
        if ($f.Length -ge 1MB) { $sizeTxt = "{0:N1} MB" -f ($f.Length / 1MB) }
        else { $sizeTxt = "{0:N0} KB" -f ($f.Length / 1KB) }
        $sec = [int]((Get-Date) - $f.LastWriteTime).TotalSeconds
        if ($sec -lt 5) { $ago = "刚刚更新" }
        elseif ($sec -lt 60) { $ago = "$sec 秒前更新" }
        elseif ($sec -lt 3600) { $ago = "{0} 分钟前更新" -f [int]($sec / 60) }
        else { $ago = "{0:N1} 小时前更新" -f ($sec / 3600) }
        try {
            $zip = [IO.Compression.ZipFile]::OpenRead($output)
            $pages = @($zip.Entries | Where-Object { $_.FullName -match "^ppt/slides/slide\d+\.xml$" }).Count
            $zip.Dispose()
        } catch {}
    }
    $n = 0
    if (Test-Path $folder) {
        $n = @(Get-ChildItem -LiteralPath $folder -File -ErrorAction SilentlyContinue | Where-Object {
            $exts -contains $_.Extension.ToLower() -and $_.Name -notlike "~*" -and $_.Name -ne (Split-Path $output -Leaf)
        }).Count
    }
    @{ Running = $r; ProcId = $procId; Pages = $pages; Size = $sizeTxt; Ago = $ago; Images = $n }
}

function Get-LastLog {
    if (Test-Path $logFile) {
        $l = Get-Content $logFile -Tail 1 -Encoding UTF8 -ErrorAction SilentlyContinue
        if ($l) { return $l }
    }
    return ""
}

function Start-Monitor {
    if ($script:Running) { return }
    Start-Process -FilePath $py -ArgumentList @("`"$mainScript`"", "watch") `
        -WindowStyle Hidden -WorkingDirectory $Root | Out-Null
}

function Stop-Monitor {
    Start-Process -FilePath $py -ArgumentList @("`"$mainScript`"", "stop") `
        -WindowStyle Hidden -WorkingDirectory $Root -Wait | Out-Null
}

# ---------- 截图（微信/QQ 式框选） ----------
function Get-SelRect($a, $b) {
    $x = [Math]::Min($a.X, $b.X); $y = [Math]::Min($a.Y, $b.Y)
    $w = [Math]::Abs($a.X - $b.X); $h = [Math]::Abs($a.Y - $b.Y)
    New-Object Drawing.Rectangle($x, $y, $w, $h)
}

function Do-Screenshot {
    if ($script:Capturing) { return }
    $script:Capturing = $true
    $wasVisible = $form.Visible
    try {
        $form.Hide()
        Start-Sleep -Milliseconds 300        # 等面板完全消失再抓屏

        $vs = [System.Windows.Forms.SystemInformation]::VirtualScreen
        # 注意：事件回调里读不到本函数的局部变量，快照必须挂到 $script:
        $script:snap = New-Object Drawing.Bitmap $vs.Width, $vs.Height
        $g = [Drawing.Graphics]::FromImage($script:snap)
        $g.CopyFromScreen($vs.X, $vs.Y, 0, 0, (New-Object Drawing.Size($vs.Width, $vs.Height)))
        $g.Dispose()

        $cap = New-Object Windows.Forms.Form
        $cap.FormBorderStyle = "None"
        $cap.StartPosition = "Manual"
        $cap.Bounds = New-Object Drawing.Rectangle($vs.X, $vs.Y, $vs.Width, $vs.Height)
        $cap.BackgroundImage = $script:snap
        $cap.BackgroundImageLayout = "None"
        $cap.Cursor = [Windows.Forms.Cursors]::Cross
        $cap.KeyPreview = $true
        $cap.TopMost = $true
        $cap.ShowInTaskbar = $false
        # DoubleBuffered 是 protected 属性，只能用反射设置（直接赋值会抛异常导致截图闪退）
        try {
            $p = $cap.GetType().GetProperty("DoubleBuffered", [System.Reflection.BindingFlags]"Instance,NonPublic")
            if ($p) { $p.SetValue($cap, $true) }
        } catch {}

        # 画笔只建一次，不在每次重画时反复分配
        $script:darkBrush = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(80, 0, 0, 0))
        $script:selPen = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(128, 0, 255)), 2

        $script:down = $false
        $script:pt1 = [Drawing.Point]::Empty
        $script:pt2 = [Drawing.Point]::Empty
        $script:ptPrev = [Drawing.Point]::Empty

        $cap.Add_MouseDown({
            param($s, $e)
            if ($e.Button -eq [Windows.Forms.MouseButtons]::Right) { $s.Close(); return }
            if ($e.Button -eq [Windows.Forms.MouseButtons]::Left) {
                $script:down = $true
                $script:pt1 = $e.Location
                $script:pt2 = $e.Location
                $script:ptPrev = $e.Location
            }
        })
        # 关键：只重绘新旧选区的一圈边缘，而不是整个 2560x1600
        $cap.Add_MouseMove({
            param($s, $e)
            if (-not $script:down) { return }
            $script:pt2 = $e.Location
            $rOld = Get-SelRect $script:pt1 $script:ptPrev
            $rNew = Get-SelRect $script:pt1 $script:pt2
            $script:ptPrev = $e.Location
            $u = [Drawing.Rectangle]::Union($rOld, $rNew)
            $u.Inflate(8, 8)
            $u.Intersect((New-Object Drawing.Rectangle(0, 0, $s.ClientSize.Width, $s.ClientSize.Height)))
            if ($u.Width -ge 1 -and $u.Height -ge 1) { $s.Invalidate($u) }
        })
        $cap.Add_Paint({
            param($s, $e)
            if (-not $script:down -or -not $script:snap) { return }
            $r = Get-SelRect $script:pt1 $script:pt2
            if ($r.Width -lt 1 -or $r.Height -lt 1) { return }
            $e.Graphics.FillRectangle($script:darkBrush, 0, 0, $s.Width, $s.Height)
            $e.Graphics.DrawImage($script:snap, $r, $r, [Drawing.GraphicsUnit]::Pixel)
            $e.Graphics.DrawRectangle($script:selPen, $r)
        })
        $cap.Add_MouseUp({
            param($s, $e)
            if (-not $script:down) { return }
            $script:down = $false
            $r = Get-SelRect $script:pt1 $script:pt2
            if ($r.Width -ge 5 -and $r.Height -ge 5) {
                try {
                    $crop = $script:snap.Clone($r, $script:snap.PixelFormat)
                    $name = "截图_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".png"
                    $crop.Save((Join-Path $script:folder $name), [Drawing.Imaging.ImageFormat]::Png)
                    $crop.Dispose()
                    if (-not $script:Running) { Start-Monitor }
                } catch {
                    ("[Panel] 截图保存失败: " + $_.Exception.Message) | Add-Content -Path $script:logFile -Encoding UTF8
                }
            }
            $s.Close()
        })
        $cap.Add_KeyDown({
            param($s, $e)
            if ($e.KeyCode -eq [Windows.Forms.Keys]::Escape) { $s.Close() }
        })

        $timer.Stop()          # 框选期间别再每秒读 PPTX/扫文件夹抢 CPU
        [void]$cap.ShowDialog()
        $script:snap.Dispose()
        $script:snap = $null
        $script:selPen.Dispose(); $script:darkBrush.Dispose()
    } catch {
        ("[Panel] 截图失败: " + $_.Exception.Message) | Add-Content -Path $script:logFile -Encoding UTF8
    } finally {
        $script:Capturing = $false
        if ($timer -and -not $timer.Enabled) { $timer.Start() }   # 截图期间暂停了秒级刷新，恢复它
        if ($wasVisible -and -not $form.IsDisposed) {
            $form.Show(); $form.WindowState = "Normal"; $form.Activate()
        }
        Update-Ui
    }
}

# ---------- 界面 ----------
$FontT   = New-Object Drawing.Font("Microsoft YaHei UI", 15, [Drawing.FontStyle]::Bold)
$FontS   = New-Object Drawing.Font("Microsoft YaHei UI", 9)
$FontM   = New-Object Drawing.Font("Microsoft YaHei UI", 11, [Drawing.FontStyle]::Bold)
$FontD   = New-Object Drawing.Font("Microsoft YaHei UI", 9)
$FontSml = New-Object Drawing.Font("Microsoft YaHei UI", 8)
$FontDot = New-Object Drawing.Font("Segoe UI", 13, [Drawing.FontStyle]::Bold)

$form = New-Object Windows.Forms.Form
$form.Text = "shot2ppt"
$form.ClientSize = New-Object Drawing.Size(540, 362)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedSingle"
$form.MaximizeBox = $false
$form.BackColor = [Drawing.Color]::White
$form.Icon = New-Object Drawing.Icon((Join-Path $Root "shot2ppt.ico"))
$form.Font = $FontS

$pic = New-Object Windows.Forms.PictureBox
$pic.Image = [Drawing.Image]::FromFile((Join-Path $Root "shot2ppt.png"))
$pic.SetBounds(24, 24, 52, 52)
$pic.SizeMode = "Zoom"
$form.Controls.Add($pic)

$lblTitle = New-Object Windows.Forms.Label
$lblTitle.Text = "连续截图 · 自动成片"
$lblTitle.Font = $FontT
$lblTitle.ForeColor = [Drawing.Color]::FromArgb(26, 26, 26)
$lblTitle.SetBounds(88, 28, 420, 30)
$form.Controls.Add($lblTitle)

$lblSub = New-Object Windows.Forms.Label
$lblSub.Text = "截图 / 存图进文件夹，按时间顺序自动合成 PPT"
$lblSub.Font = $FontS
$lblSub.ForeColor = [Drawing.Color]::FromArgb(150, 150, 155)
$lblSub.SetBounds(90, 60, 430, 18)
$form.Controls.Add($lblSub)

# 状态卡
$card = New-Object Windows.Forms.Panel
$card.BackColor = [Drawing.Color]::FromArgb(245, 245, 247)
$card.SetBounds(24, 98, 492, 104)
$form.Controls.Add($card)

$lblDot = New-Object Windows.Forms.Label
$lblDot.Text = [char]0x25CF
$lblDot.Font = $FontDot
$lblDot.ForeColor = [Drawing.Color]::FromArgb(200, 200, 204)
$lblDot.SetBounds(16, 12, 26, 26)
$card.Controls.Add($lblDot)

$lblState = New-Object Windows.Forms.Label
$lblState.Text = "未运行"
$lblState.Font = $FontM
$lblState.ForeColor = [Drawing.Color]::FromArgb(26, 26, 26)
$lblState.SetBounds(44, 14, 240, 24)
$card.Controls.Add($lblState)

$lblDetail = New-Object Windows.Forms.Label
$lblDetail.Font = $FontD
$lblDetail.ForeColor = [Drawing.Color]::FromArgb(120, 120, 125)
$lblDetail.SetBounds(46, 40, 430, 18)
$card.Controls.Add($lblDetail)

$lblFolder = New-Object Windows.Forms.Label
$lblFolder.Font = $FontSml
$lblFolder.ForeColor = [Drawing.Color]::FromArgb(160, 160, 165)
$lblFolder.SetBounds(18, 68, 460, 16)
$card.Controls.Add($lblFolder)

# 按钮：截图（主）| 开始/停止 | 打开PPT | 文件夹
function New-Button($x, $w, $text, $style) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text
    $b.SetBounds($x, 218, $w, 40)
    $b.FlatStyle = "Flat"
    $b.Font = New-Object Drawing.Font("Microsoft YaHei UI", 9.5)
    $b.Cursor = "Hand"
    if ($style -eq "accent") {
        $b.BackColor = [Drawing.Color]::FromArgb(128, 0, 255)
        $b.ForeColor = [Drawing.Color]::White
        $b.FlatAppearance.BorderSize = 0
        $b.FlatAppearance.MouseOverBackColor = [Drawing.Color]::FromArgb(116, 65, 251)
    } elseif ($style -eq "dark") {
        $b.BackColor = [Drawing.Color]::FromArgb(28, 28, 30)
        $b.ForeColor = [Drawing.Color]::White
        $b.FlatAppearance.BorderSize = 0
    } else {
        $b.BackColor = [Drawing.Color]::White
        $b.ForeColor = [Drawing.Color]::FromArgb(26, 26, 26)
        $b.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(216, 216, 220)
        $b.FlatAppearance.BorderSize = 1
        $b.FlatAppearance.MouseOverBackColor = [Drawing.Color]::FromArgb(246, 246, 248)
    }
    $form.Controls.Add($b)
    return $b
}
$btnShot = New-Button 24 132 "截图" "accent"
$btnMain = New-Button 168 108 "开始监控" "dark"
$btnOpen = New-Button 288 108 "打开 PPT" "light"
$btnDir  = New-Button 408 108 "打开文件夹" "light"

$lblLog = New-Object Windows.Forms.Label
$lblLog.Font = $FontSml
$lblLog.ForeColor = [Drawing.Color]::FromArgb(150, 150, 155)
$lblLog.SetBounds(24, 274, 492, 16)
$form.Controls.Add($lblLog)

$lblHint = New-Object Windows.Forms.Label
$lblHint.Text = "Ctrl+Alt+A 随时框选截图；关窗口缩到托盘继续监控；彻底退出用托盘右键。"
$lblHint.Font = $FontSml
$lblHint.ForeColor = [Drawing.Color]::FromArgb(190, 190, 195)
$lblHint.SetBounds(24, 300, 492, 16)
$form.Controls.Add($lblHint)

$lblPid = New-Object Windows.Forms.Label
$lblPid.Font = $FontSml
$lblPid.ForeColor = [Drawing.Color]::FromArgb(190, 190, 195)
$lblPid.SetBounds(24, 326, 492, 16)
$form.Controls.Add($lblPid)

# ---------- 刷新 ----------
function Update-Ui {
    $s = Get-StatusInfo
    $script:Running = [bool]$s.Running
    if ($s.Running) {
        $lblDot.ForeColor = [Drawing.Color]::FromArgb(46, 158, 91)
        $lblState.Text = "运行中"
        $lblDetail.Text = "{0} 页 · {1} · {2}" -f $s.Pages, $s.Size, $s.Ago
        $btnMain.Text = "停止监控"
        $btnMain.BackColor = [Drawing.Color]::FromArgb(179, 55, 46)
    } else {
        $lblDot.ForeColor = [Drawing.Color]::FromArgb(200, 200, 204)
        $lblState.Text = "未运行"
        if ($s.Pages -gt 0) { $lblDetail.Text = "{0} 页 · {1} · {2}" -f $s.Pages, $s.Size, $s.Ago }
        else { $lblDetail.Text = "还没有生成过 PPT" }
        $btnMain.Text = "开始监控"
        $btnMain.BackColor = [Drawing.Color]::FromArgb(28, 28, 30)
    }
    if ($s.Images -gt 0) {
        $lblFolder.Text = "{0}    （已识别 {1} 张）" -f $folder, $s.Images
    } else {
        $lblFolder.Text = $folder
    }
    $lblLog.Text = Get-LastLog
    if ($s.Running) { $lblPid.Text = "后台进程 PID $($s.ProcId)" } else { $lblPid.Text = "" }
}

# ---------- 事件 ----------
$btnShot.Add_Click({ Do-Screenshot })
$btnMain.Add_Click({
    if ($script:Running) { Stop-Monitor } else { Start-Monitor }
    Start-Sleep -Milliseconds 600
    Update-Ui
})
$btnOpen.Add_Click({
    if (Test-Path $output) { Start-Process $output }
    else { [Windows.Forms.MessageBox]::Show($form, "还没有生成 PPT。先截图或把图片放进文件夹。", "shot2ppt") | Out-Null }
})
$btnDir.Add_Click({
    if (Test-Path $folder) { Start-Process explorer.exe $folder }
    else { New-Item -ItemType Directory -Force -Path $folder | Out-Null; Start-Process explorer.exe $folder }
})

$notify = New-Object Windows.Forms.NotifyIcon
$notify.Icon = $form.Icon
$notify.Text = "shot2ppt"
$notify.Visible = $false
$notify.Add_DoubleClick({
    $form.Show(); $form.WindowState = "Normal"; $form.Activate(); $notify.Visible = $false
})
$menu = New-Object Windows.Forms.ContextMenuStrip
$menu.Items.Add("截图  (Ctrl+Alt+A)") | Out-Null
$menu.Items[$menu.Items.Count - 1].Add_Click({ Do-Screenshot })
$menu.Items.Add("显示面板") | Out-Null
$menu.Items[$menu.Items.Count - 1].Add_Click({
    $form.Show(); $form.WindowState = "Normal"; $form.Activate(); $notify.Visible = $false
})
$menu.Items.Add("打开 PPT") | Out-Null
$menu.Items[$menu.Items.Count - 1].Add_Click({
    if (Test-Path $output) { Start-Process $output }
})
$menu.Items.Add("退出（停止监控）") | Out-Null
$menu.Items[$menu.Items.Count - 1].Add_Click({
    $script:ReallyExit = $true
    Stop-Monitor
    $notify.Visible = $false
    $form.Close()
})
$notify.ContextMenuStrip = $menu

$form.Add_FormClosing({
    param($s, $e)
    if ($script:Running -and -not $script:ReallyExit) {
        $e.Cancel = $true
        $s.Hide()
        $notify.Visible = $true
        $notify.ShowBalloonTip(2000, "shot2ppt", "监控仍在后台运行，双击托盘图标回到面板", [Windows.Forms.ToolTipIcon]::Info)
    }
})

# ---------- 全局热键 Ctrl+Alt+A ----------
$hk = New-Object Shot2Ppt.HotkeyWindow
$hk.AssignHandle($form.Handle)   # 绑定消息循环，否则热键收不到 WM_HOTKEY
[void][Shot2Ppt.HotkeyWindow]::RegisterHotKey($form.Handle, 9001, 3, 0x41)   # MOD_CONTROL|MOD_ALT + A
$hk.Add_HotkeyPressed({ Do-Screenshot })

$timer = New-Object Windows.Forms.Timer
$timer.Interval = 1000
$timer.Add_Tick({ Update-Ui })

Update-Ui
# 双击图标 = 打开即用：没有在跑就自动开始
if (-not $script:Running) {
    Start-Monitor
    Start-Sleep -Milliseconds 800
    Update-Ui
}
$timer.Start()
$form.Add_Shown({ $form.Activate() })
[Windows.Forms.Application]::Run($form)
