# SUNANQUALITY-LAUNCHER（GitHub版）
# 起動ランチャー（各PCの %LOCALAPPDATA%\SunanQuality\launch.ps1。GitHub の launch.ps1 が新しければ自動で入れ替わる）
# 更新情報は GitHub Pages の desktop/version.json（version・url）、本体は GitHub の Releases の ZIP。
# インターネットにつながらないときは今の本体で起動する。
#  通常の起動:
#   1) もう起動していれば、その画面を前に出すだけ（2つ目は起動しない）
#   2) 「起動中」の小窓を出す（アプリの画面が出たら閉じる）
#   3) 前回までに裏で準備しておいた新しい版があれば、フォルダを入れ替える（一瞬）
#   4) アプリを起動（Google ドライブを待たない）
#   5) 画面が出たあと、GitHub に新しい版があれば別プロセス（-Stage）で裏でダウンロード・展開しておく → 次回の起動で 3)
#  -Stage: 5) だけを行う（アプリも30分ごとに頼む）。
#  初回（本体が無い）だけは、その場でダウンロード・展開してから起動する（進み具合を表示）。
# 展開は「エントリー毎」に行う（\→/ を正規化・ロック時は再試行）。
#   Windows PowerShell(.NET Framework)の ZipFile.CreateFromDirectory は区切りに \ を使うため、
#   ZipFile.ExtractToDirectory では本体(exe)が展開されないバグがある。その回避。
param([switch]$Stage)

$root = Join-Path $env:LOCALAPPDATA 'SunanQuality'
New-Item -ItemType Directory -Force -Path $root | Out-Null
$log = Join-Path $root 'launch.log'
$app = Join-Path $root 'app'
$next = Join-Path $root 'app_next'
$localExe = Join-Path $app 'SunanQuality.exe'
$instFile = Join-Path $root 'installed.txt'
$stagedFile = Join-Path $root 'staged.txt'
$errFile = Join-Path $root 'stage_error.txt'
$pipeName = 'SunanQuality-' + $env:USERNAME
$self = $MyInvocation.MyCommand.Path
$site = 'https://kquestjyouka-dotcom.github.io/sunanquality/desktop/'

function Log($m) {
    $tag = if ($Stage) { '[裏] ' } else { '' }
    $line = ((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $tag + $m)
    Write-Host $line
    try { Add-Content -LiteralPath $log -Value $line -Encoding UTF8 } catch {}
}
function Popup($m, $icon) { try { (New-Object -ComObject WScript.Shell).Popup($m, 120, '水質分析入力', $icon) | Out-Null } catch {} }
function Fail($m) { Log ('ERROR: ' + $m); Close-Progress; Popup $m 16; exit 1 }
function ReadText($p) {
    try { if (Test-Path -LiteralPath $p) { $t = Get-Content -LiteralPath $p -Raw -Encoding UTF8; if ($t) { return $t.Trim() } } } catch {}
    return ''
}
function New-Web {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers['Cache-Control'] = 'no-cache'
    $wc.Headers['User-Agent'] = 'SunanQuality-launcher'
    return $wc
}
function Fresh($url) { return $url + '?t=' + [DateTime]::UtcNow.Ticks }    # 古い控え（キャッシュ）を読まない
# 更新情報（GitHub Pages の version.json）。読めなければ $null
function Get-Latest {
    try {
        $info = (New-Web).DownloadString((Fresh ($site + 'version.json'))) | ConvertFrom-Json
        if ($info.version -and $info.url) { return @{ version = [string]$info.version; url = [string]$info.url } }
        Log 'version.json に version・url がありません'
    } catch { Log ('更新情報を読めません: ' + $_.Exception.Message) }
    return $null
}
function Take-Mutex($name) {
    $m = New-Object System.Threading.Mutex($false, $name)
    try { if ($m.WaitOne(0)) { return $m } } catch [System.Threading.AbandonedMutexException] { return $m }
    $m.Dispose()
    return $null
}

# ---- 「起動中」の小窓（アプリの起動中表示と同じ大きさ・位置） ----
$script:form = $null
function Show-Progress($text) {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        Add-Type -AssemblyName System.Drawing
        [System.Windows.Forms.Application]::EnableVisualStyles()
        $f = New-Object System.Windows.Forms.Form
        $f.Text = '水質分析入力（起動中）'
        $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'; $f.ShowInTaskbar = $true; $f.TopMost = $true
        $f.Size = New-Object System.Drawing.Size(500, 150)
        $f.BackColor = [System.Drawing.Color]::FromArgb(21, 101, 192); $f.Padding = New-Object System.Windows.Forms.Padding(2)
        $pn = New-Object System.Windows.Forms.Panel; $pn.Dock = 'Fill'; $pn.BackColor = [System.Drawing.Color]::White
        $f.Controls.Add($pn)
        $font = 'Yu Gothic UI'
        $t = New-Object System.Windows.Forms.Label; $t.Text = '水質分析入力'; $t.AutoSize = $true
        $t.Font = New-Object System.Drawing.Font($font, 15, [System.Drawing.FontStyle]::Bold)
        $t.ForeColor = [System.Drawing.Color]::FromArgb(13, 71, 161); $t.Location = New-Object System.Drawing.Point(20, 12)
        $msg = New-Object System.Windows.Forms.Label; $msg.Text = $text; $msg.AutoSize = $false
        $msg.Font = New-Object System.Drawing.Font($font, 11); $msg.Location = New-Object System.Drawing.Point(20, 52)
        $msg.Size = New-Object System.Drawing.Size(456, 24)
        $bar = New-Object System.Windows.Forms.ProgressBar; $bar.Style = 'Marquee'; $bar.MarqueeAnimationSpeed = 30
        $bar.Location = New-Object System.Drawing.Point(20, 80); $bar.Size = New-Object System.Drawing.Size(456, 16)
        $n = New-Object System.Windows.Forms.Label; $n.Text = 'このままお待ちください（アイコンをもう一度押す必要はありません）'
        $n.AutoSize = $true; $n.Font = New-Object System.Drawing.Font($font, 9)
        $n.ForeColor = [System.Drawing.Color]::DimGray; $n.Location = New-Object System.Drawing.Point(20, 106)
        $pn.Controls.AddRange(@($t, $msg, $bar, $n))
        $f.Tag = @{ msg = $msg; bar = $bar }
        $f.Show()
        [System.Windows.Forms.Application]::DoEvents()
        $script:form = $f
    } catch { Log ('小窓を出せませんでした: ' + $_.Exception.Message) }
}
function Set-Progress($text, $pct) {
    if (-not $script:form) { return }
    try {
        if ($text) { $script:form.Tag.msg.Text = $text }
        $bar = $script:form.Tag.bar
        if ($pct -ge 0) {
            if ($bar.Style -ne 'Continuous') { $bar.Style = 'Continuous' }
            $bar.Value = [Math]::Max(0, [Math]::Min(100, [int]$pct))
        } elseif ($bar.Style -ne 'Marquee') { $bar.Style = 'Marquee' }
        [System.Windows.Forms.Application]::DoEvents()
    } catch {}
}
function Pump { if ($script:form) { try { [System.Windows.Forms.Application]::DoEvents() } catch {} } }
function Close-Progress {
    if (-not $script:form) { return }
    try { $script:form.Close(); $script:form.Dispose() } catch {}
    $script:form = $null
}

# ---- 起動中のアプリ ----
function Get-AppProcess {
    Get-Process -Name SunanQuality -ErrorAction SilentlyContinue |
        Where-Object { try { $_.Path -and $_.Path.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) } catch { $false } } |
        Select-Object -First 1
}
function Activate-App($p) {
    # アプリに「前に出て」と頼み（最小化も戻す）、こちらからも前面に出す
    try {
        $c = New-Object System.IO.Pipes.NamedPipeClientStream('.', $pipeName, [System.IO.Pipes.PipeDirection]::InOut)
        $c.Connect(1000)
        $b = [Text.Encoding]::ASCII.GetBytes("show`n"); $c.Write($b, 0, $b.Length); $c.Flush(); $c.Dispose()
    } catch {}
    Start-Sleep -Milliseconds 300
    try { (New-Object -ComObject WScript.Shell).AppActivate($p.Id) | Out-Null } catch {}
}

# ---- ダウンロード・展開 ----
function Download-WithProgress($url, $dst, $from, $to) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.UserAgent = 'SunanQuality-launcher'; $req.Timeout = 60000; $req.ReadWriteTimeout = 120000
    $res = $req.GetResponse()
    try {
        $in = $res.GetResponseStream()
        $out = [System.IO.File]::Create($dst)
        try {
            $buf = New-Object byte[] (1MB); $total = [double]$res.ContentLength; $done = 0
            while (($n = $in.Read($buf, 0, $buf.Length)) -gt 0) {
                $out.Write($buf, 0, $n); $done += $n
                if ($script:form -and $total -gt 0) { Set-Progress $null ($from + ($to - $from) * $done / $total) }
            }
        } finally { $out.Dispose(); $in.Dispose() }
    } finally { $res.Close() }
}

function Expand-ZipRobust($zipPath, $destDir, $from, $to) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path -LiteralPath $destDir) { Remove-Item -LiteralPath $destDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $destDir | Out-Null
    $bs = [char]92; $fs = [char]47
    $za = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $cnt = [double]$za.Entries.Count; $i = 0
        foreach ($e in $za.Entries) {
            $i++
            if ($script:form -and ($i % 5 -eq 0)) { Set-Progress $null ($from + ($to - $from) * $i / $cnt) }
            $rel = $e.FullName.Replace($bs, $fs)
            if ($rel.EndsWith($fs)) { continue }            # ディレクトリエントリ
            $target = Join-Path $destDir $rel
            $dir = Split-Path $target -Parent
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
            $done = $false
            for ($t = 0; $t -lt 4 -and -not $done; $t++) {
                try { [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $target, $true); $done = $true }
                catch { Start-Sleep -Milliseconds 400 }
            }
            if (-not $done) { throw ('展開失敗(ロック): ' + $e.FullName) }
        }
    } finally { $za.Dispose() }
}

# 本体が起動できるか確かめる（ウイルス対策に止められると「アクセスが拒否されました」で起動できない）
function Test-Exe($exe) {
    try {
        $t = Start-Process -FilePath $exe -ArgumentList '--selftest' -WorkingDirectory (Split-Path $exe) -PassThru -ErrorAction Stop
        if (-not $t.WaitForExit(30000)) { try { $t.Kill() } catch {}; return $true }   # 動いている＝止められてはいない
        return ($t.ExitCode -eq 0)
    } catch { Log ('起動の確認に失敗: ' + $_.Exception.Message); return $false }
}

$AV_MSG = ("本体(SunanQuality.exe)がウイルス対策ソフトに削除またはブロックされた可能性があります。`n`n" +
           "ウイルス対策ソフトの例外（除外）に次のフォルダを追加してください:`n" + $root + "`n`n" +
           "その後もう一度起動してください。")

# GitHub の版を app_next に用意する（終わったら staged.txt に版を書く＝準備完了の印）
function Stage-Update($latest, $url) {
    Remove-Item -LiteralPath $stagedFile -Force -ErrorAction SilentlyContinue
    $tmp = Join-Path $root '_dl.zip'
    try {
        Log ('新しい版 ' + $latest + ' をダウンロード中... ' + $url)
        Set-Progress ('新しいバージョン（v' + $latest + '）をダウンロードしています') 0
        Download-WithProgress $url $tmp 0 45
        if ((Get-Item -LiteralPath $tmp).Length -lt 10MB) { throw ('ダウンロードしたZIPが小さすぎます: ' + $url) }
        Log '展開中...'
        Set-Progress ('新しいバージョン（v' + $latest + '）を展開しています') 45
        Expand-ZipRobust $tmp $next 45 100
    } catch {
        Log ('準備に失敗: ' + $_.Exception.Message)
        return $false
    } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    for ($k = 0; $k -lt 20; $k++) { Pump; Start-Sleep -Milliseconds 100 }   # ウイルス対策が消さないか少し待って確かめる
    if (-not (Test-Path -LiteralPath (Join-Path $next 'SunanQuality.exe'))) {
        Log '展開後に本体が消えました（ウイルス対策の可能性）'
        Set-Content -LiteralPath $errFile -Value ('removed:' + $latest) -Encoding ASCII
        return $false
    }
    if (-not (Test-Exe (Join-Path $next 'SunanQuality.exe'))) {
        Log '新しい版を起動できません（ウイルス対策の可能性）。今の版のまま使います'
        Set-Content -LiteralPath $errFile -Value ('blocked:' + $latest) -Encoding ASCII
        return $false
    }
    Set-Content -LiteralPath $stagedFile -Value $latest -Encoding ASCII
    Remove-Item -LiteralPath $errFile -Force -ErrorAction SilentlyContinue
    Log ('準備完了: ' + $latest + '（次回の起動で入れ替え）')
    return $true
}

# 準備済みの版へ入れ替える（アプリが動いていないときだけ呼ぶ）
function Apply-Staged {
    $sv = ReadText $stagedFile
    $cur = ReadText $instFile
    if (-not $sv -or -not (Test-Path -LiteralPath (Join-Path $next 'SunanQuality.exe'))) { return $false }
    if ($sv -eq $cur -and (Test-Path -LiteralPath $localExe)) {
        Remove-Item -LiteralPath $stagedFile -Force -ErrorAction SilentlyContinue
        return $false
    }
    $m = Take-Mutex 'Local\SunanQuality-stage'
    if (-not $m) { return $false }                   # 準備の途中
    try {
        $old = $null
        if (Test-Path -LiteralPath $app) {
            $old = 'app_old_' + (Get-Date -Format 'yyyyMMddHHmmss')
            Rename-Item -LiteralPath $app -NewName $old -ErrorAction Stop
        }
        try { Rename-Item -LiteralPath $next -NewName 'app' -ErrorAction Stop }
        catch { if ($old) { Rename-Item -LiteralPath (Join-Path $root $old) -NewName 'app' -ErrorAction SilentlyContinue }; throw }
        Set-Content -LiteralPath $instFile -Value $sv -Encoding ASCII
        Set-Content -LiteralPath (Join-Path $root 'prev_version.txt') -Value $cur -Encoding ASCII
        Remove-Item -LiteralPath $stagedFile -Force -ErrorAction SilentlyContinue
        Log ('更新しました: ' + $cur + ' -> ' + $sv)
        return $true
    } catch {
        Log ('入れ替えできませんでした（今回は今の版で起動）: ' + $_.Exception.Message)
        return $false
    } finally { $m.ReleaseMutex(); $m.Dispose() }
}

# 入れ替えた版が起動できないとき、前の版へ戻す
function Restore-Previous {
    $o = Get-ChildItem -LiteralPath $root -Directory -Filter 'app_old_*' -ErrorAction SilentlyContinue |
        Sort-Object Name -Descending | Select-Object -First 1
    if (-not $o -or -not (Test-Path -LiteralPath (Join-Path $o.FullName 'SunanQuality.exe'))) { return $false }
    try {
        $bad = ReadText $instFile
        Rename-Item -LiteralPath $app -NewName ('app_old_bad_' + (Get-Date -Format 'yyyyMMddHHmmss')) -ErrorAction Stop
        Rename-Item -LiteralPath $o.FullName -NewName 'app' -ErrorAction Stop
        Set-Content -LiteralPath $instFile -Value (ReadText (Join-Path $root 'prev_version.txt')) -Encoding ASCII
        Set-Content -LiteralPath $errFile -Value ('blocked:' + $bad) -Encoding ASCII
        Log ('起動できないので前の版へ戻しました: ' + $bad + ' -> ' + (ReadText $instFile))
        return $true
    } catch { Log ('前の版へ戻せません: ' + $_.Exception.Message); return $false }
}

# GitHub の launch.ps1 が今のものと違えば取り込む（次回の起動から使う）
function Update-Self {
    if (-not $self) { return }
    $tmpL = Join-Path $root '_launch_new.ps1'
    try {
        (New-Web).DownloadFile((Fresh ($site + 'launch.ps1')), $tmpL)
        $txt = [System.IO.File]::ReadAllText($tmpL, [System.Text.Encoding]::UTF8)
        if ($txt.Contains('SUNANQUALITY-LAUNCHER') -and $txt.Contains('Stage-Update')) {
            $h1 = (Get-FileHash -LiteralPath $tmpL -Algorithm MD5).Hash
            $h2 = (Get-FileHash -LiteralPath $self -Algorithm MD5).Hash
            if ($h1 -ne $h2) { Copy-Item -LiteralPath $tmpL -Destination $self -Force; Log 'ランチャーを更新しました（次回から）' }
        }
    } catch { Log ('ランチャー更新スキップ: ' + $_.Exception.Message) }
    finally { Remove-Item -LiteralPath $tmpL -Force -ErrorAction SilentlyContinue }
}

# デスクトップのショートカットを「黒い画面を出さない」設定にする（このランチャーを指すものだけ）
function Fix-Shortcut {
    try {
        $lnk = Join-Path ([Environment]::GetFolderPath('Desktop')) '水質分析入力.lnk'
        if (-not (Test-Path -LiteralPath $lnk)) { return }
        $sh = New-Object -ComObject WScript.Shell
        $s = $sh.CreateShortcut($lnk)
        $me = Join-Path $root 'launch.ps1'
        if ($s.TargetPath -notlike '*powershell.exe' -or -not $s.Arguments.Contains($me)) { return }
        if ($s.Arguments.Contains('-WindowStyle Hidden') -and $s.WindowStyle -eq 7) { return }
        $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $me + '"'
        $s.WindowStyle = 7
        $s.Save()
        Log 'ショートカットを更新しました（黒い画面を出さない）'
    } catch { Log ('ショートカット更新スキップ: ' + $_.Exception.Message) }
}

function Need-Stage($latest) {
    if (-not $latest) { return $false }
    if ($latest -eq (ReadText $instFile) -and (Test-Path -LiteralPath $localExe)) { return $false }
    if ($latest -eq (ReadText $stagedFile) -and (Test-Path -LiteralPath (Join-Path $next 'SunanQuality.exe'))) { return $false }
    return $true
}

# =================== -Stage: 裏で次の版を準備 ===================
if ($Stage) {
    try { (Get-Process -Id $PID).PriorityClass = 'BelowNormal' } catch {}
    $m = Take-Mutex 'Local\SunanQuality-stage'
    if (-not $m) { exit 0 }                          # 既に準備中
    try {
        Get-ChildItem -LiteralPath $root -Directory -Filter 'app_old_*' -ErrorAction SilentlyContinue |
            ForEach-Object { Remove-Item -LiteralPath $_.FullName -Recurse -Force -ErrorAction SilentlyContinue }
        $li = Get-Latest
        if ($li -and (Need-Stage $li.version)) { Stage-Update $li.version $li.url | Out-Null }
    } catch { Log ('例外: ' + $_.Exception.Message) }
    finally { $m.ReleaseMutex(); $m.Dispose() }
    exit 0
}

# =================== 通常の起動 ===================
try {
    if ((Test-Path -LiteralPath $log) -and (Get-Item -LiteralPath $log).Length -gt 300KB) {
        $keep = Get-Content -LiteralPath $log -Tail 2000 -Encoding UTF8
        Set-Content -LiteralPath $log -Value $keep -Encoding UTF8
    }
} catch {}

$launchMutex = Take-Mutex 'Local\SunanQuality-launch'
if (-not $launchMutex) {
    # 別のランチャーが起動処理中（その小窓が出ている）。前に出して終わる
    try { (New-Object -ComObject WScript.Shell).AppActivate('水質分析入力') | Out-Null } catch {}
    exit 0
}

try {
    $running = Get-AppProcess
    if ($running) {
        Log ('起動中のため画面を前に出します pid=' + $running.Id)
        Activate-App $running
        exit 0
    }

    Show-Progress '起動しています…'
    Apply-Staged | Out-Null

    if (-not (Test-Path -LiteralPath $localExe)) {
        # 初回（または本体が消えた）: その場で取得して展開
        $li = Get-Latest
        Log ('初回の取得 latest=' + $(if ($li) { $li.version } else { '' }))
        if (-not $li) { Fail ("更新情報を読めませんでした（インターネットにつながっているか確かめてください）:`n" + $site + "version.json") }
        if (-not (Stage-Update $li.version $li.url)) {
            if ((ReadText $errFile) -match '^(removed|blocked):') { Fail $AV_MSG }
            Fail '本体の取得に失敗しました。launch.log を確認してください。'
        }
        Apply-Staged | Out-Null
        if (-not (Test-Path -LiteralPath $localExe)) { Fail $AV_MSG }
        Set-Progress '起動しています…' -1
    }

    Log ('起動 v' + (ReadText $instFile))
    $p = $null
    try { $p = Start-Process -FilePath $localExe -WorkingDirectory $app -PassThru -ErrorAction Stop }
    catch {
        Log ('起動できません: ' + $_.Exception.Message)
        if (Restore-Previous) {
            try { $p = Start-Process -FilePath $localExe -WorkingDirectory $app -PassThru -ErrorAction Stop } catch {}
        }
        if (-not $p) { Fail $AV_MSG }
    }
    $sw = [Diagnostics.Stopwatch]::StartNew(); $state = 'timeout'; $slow = $false
    while ($sw.Elapsed.TotalSeconds -lt 180) {
        Pump
        Start-Sleep -Milliseconds 100
        if ($p.HasExited) { $state = 'exited'; break }
        $p.Refresh()
        if ($p.MainWindowHandle -ne [IntPtr]::Zero) { $state = 'shown'; break }
        if (-not $slow -and $sw.Elapsed.TotalSeconds -gt 20) {
            $slow = $true
            Set-Progress 'まだ起動中です。もうしばらくお待ちください' -1
        }
    }
    Log ('画面表示: ' + $state + (' {0:N1}秒' -f $sw.Elapsed.TotalSeconds))
    Close-Progress
    try { $launchMutex.ReleaseMutex() } catch {}
    if ($state -eq 'exited' -and $p.ExitCode -ne 0) {
        Popup ("アプリが起動できませんでした（終了コード " + $p.ExitCode + "）。`nもう一度起動してください。") 48
    }

    # ---- ここから先は画面が出たあと（起動を待たせない） ----
    Update-Self
    Fix-Shortcut
    $err = ReadText $errFile
    if ($err -match '^(removed|blocked):') {
        $mark = Join-Path $root ('av_notified_' + $err.Substring(8) + '.txt')
        if (-not (Test-Path -LiteralPath $mark)) {
            Set-Content -LiteralPath $mark -Value 'ok' -Encoding ASCII
            Popup ("新しいバージョンを準備できませんでした。`n`n" + $AV_MSG) 48
        }
    }
    $li = Get-Latest
    $latest = if ($li) { $li.version } else { '' }
    $haveOld = @(Get-ChildItem -LiteralPath $root -Directory -Filter 'app_old_*' -ErrorAction SilentlyContinue).Count -gt 0
    if ((Need-Stage $latest) -or $haveOld) {
        Log ('裏で準備を開始 latest=' + $latest + ' installed=' + (ReadText $instFile))
        Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList @(
            '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + (Join-Path $root 'launch.ps1') + '"'), '-Stage')
    }
    exit 0
} catch { Fail ('例外: ' + $_.Exception.Message) }
